import { writableHint, type Behavior, type ConnectionConfig } from "../config/env.js";
import { logger } from "../logger.js";
import { InputError } from "../errors.js";
import { isRightsRefusal, ODataError, fromHttpStatus } from "./errors.js";
import { SchemaCache } from "./schema-cache.js";
import { allowedOnly, allowedOnlyEnv, withAllowedOnly } from "./allowed-only.js";
import type { ODataCollection, ODataEntity } from "../types/odata.js";
import { currentWriteOperationId, currentWriteRequestHash } from "./write-operation-context.js";
import {
  WriteOperationJournal,
  inProgressError,
  isRetryableCreate,
  type JournalEntry,
  type OperationCheck,
  isDefinitiveRejection,
} from "./write-journal.js";
import { versionCheck } from "./version-context.js";
import { loadMetadata } from "./metadata.js";
import { resourceUrl } from "./query.js";
import type { MetadataMap } from "../types/odata.js";
import { uuidV1 } from "./uuid-v1.js";
import { RequestLimiter } from "./limiter.js";
import { PasswordSource, type PasswordTools } from "../secrets/password.js";
import { basicAuth } from "../secrets/verify.js";
import { callAbortError, callSignal, detachedFromCall, untilCallAborted } from "./call-context.js";

/** Как часто перечитывать схему у долгоживущего процесса: после обновления 1С старая давала бы ложные отказы. */
export const METADATA_TTL_MS = 60 * 60_000;
/** Пауза до новой попытки, если обновить схему не удалось. */
const METADATA_RETRY_MS = 5 * 60_000;

/**
 * Тело $metadata ждём, пока оно идёт. На КА 2.6 описание — 18–24 МБ без сжатия: 1С начинает отвечать через 2–3 с, а
 * передача занимает от полуминуты до семи минут (VPN с потерями, 01.01.2027). Обрыв — если данных нет столько:
 */
const BODY_STALL_MS = 60_000;
/** …или если загрузка идёт дольше этого. */
const BODY_TOTAL_MS = 15 * 60_000;

/** HTTP-методы только для чтения; остальные (POST/PATCH) считаются записью и гейтуются. */
const READ_METHODS = new Set(["GET", "HEAD"]);

export interface ClientTools extends PasswordTools {
  /** 1С ответила успехом (вызывается один раз). */
  onConnected?: (conn: ConnectionConfig) => void;
}

export class ODataClient {
  /** Пароль из настроек известен сразу; иначе его находит passwords при первом запросе. */
  private readonly authHeader: string | undefined;
  private readonly passwords: PasswordSource | undefined;
  private connected = false;
  /** Прекращает загрузку схемы, когда приложение закрылось. */
  private readonly closing = new AbortController();
  private recheck: Promise<boolean> | undefined;
  /** Когда этот логин перечитывал схему перед отказом: сбой одного не запрещает повтор другому. */
  private recheckedAt = 0;
  private staleRetryAt = 0;
  private journal: WriteOperationJournal | undefined;
  /** Необязательный предел одновременных HTTP этого подключения (#57); 0 — без предела. */
  readonly limiter: RequestLimiter;

  constructor(
    private readonly conn: ConnectionConfig,
    private readonly behavior: Behavior,
    private readonly tools: ClientTools = {},
    /** Общая у подключений к одному адресу (ServerContext). */
    private readonly schema: SchemaCache = new SchemaCache(),
  ) {
    if (conn.password) this.authHeader = basicAuth(conn.username, conn.password);
    else this.passwords = new PasswordSource(conn, tools);
    this.limiter = new RequestLimiter(behavior.maxConcurrentRequests ?? 0, behavior.queueTimeoutMs ?? 30_000);
  }

  private async authorization(): Promise<string> {
    return this.authHeader ?? untilCallAborted(this.passwords!.header());
  }

  /** Ответ 1С говорит, подошёл ли пароль: 2xx и «нет прав» — да, прочие 401 — нет. 403 к паролю не относится. */
  private answered(status: number, authorization: string, body?: string): void {
    const denied = isRightsRefusal(status, body);
    if (status === 401 && !denied) this.passwords?.reject(authorization);
    if (!denied && (status < 200 || status > 299)) return;
    this.passwords?.accept();
    if (this.connected) return;
    this.connected = true;
    this.tools.onConnected?.(this.conn);
  }

  /** Список целиком закрыт RLS или прав нет совсем — ответ 1С одинаков, поэтому совет условный. */
  private restrictedHint(): string {
    return this.conn.allowedOnly
      ? " Проверка перед записью читает без режима «только разрешённые записи»: скрытый дубль хуже отказа."
      : ` Если доступ этого пользователя ограничен на уровне записей (RLS), включите ${allowedOnlyEnv(this.conn)}=true: 1С отдаст только разрешённое ему.`;
  }

  getMetadata(): Promise<MetadataMap> {
    const { meta } = this.schema;
    if (!meta) return this.refreshMetadata();
    // Устаревшая схема: ответ не ждёт обновления.
    const now = Date.now();
    if (now >= Math.max(this.schema.staleAt, this.staleRetryAt) && !this.schema.loading)
      // Сбой до загрузки (команда пароля) общую схему не трогает: повтор откладывается только у этого логина.
      this.loadSchema().catch(() => (this.staleRetryAt = Date.now() + METADATA_RETRY_MS));
    return untilCallAborted(Promise.resolve(meta));
  }

  /** Явно перечитывает схему; если загрузка уже идёт, ждёт её, а не начинает вторую. */
  refreshMetadata(): Promise<MetadataMap> {
    return untilCallAborted(this.loadSchema());
  }

  /** Перечитывает схему и убеждается, что 1С пускает именно этот логин: описание мог скачать другой. */
  async checkAccess(): Promise<MetadataMap> {
    const meta = await this.refreshMetadata();
    if (this.schema.loadedBy !== this) await this.getText("?$format=json");
    return meta;
  }

  /**
   * Схему ждут и другие вызовы: отмена начавшего загрузку прерывает только его ожидание. При сбое остаётся прежняя
   * схема и предупреждение в журнале. Загрузку под другим логином ждём, а если она сорвалась (его пароль не подошёл) —
   * загружаем под своим. Пароль находим до загрузки: окно или команду одного логина остальные ждать не должны.
   */
  private loadSchema(): Promise<MetadataMap> {
    if (this.authHeader || this.schema.loading?.owner === this) return this.sharedSchema();
    return detachedFromCall(() => this.authorization()).then(() => this.sharedSchema());
  }

  private sharedSchema(): Promise<MetadataMap> {
    const { schema } = this;
    if (schema.loading)
      return schema.loading.owner === this
        ? schema.loading.promise
        : schema.loading.promise.catch((e: unknown) => {
            // 1С не отвечает или сломалась — ответ будет тот же, а ждать его по очереди каждому логину незачем.
            if (e instanceof ODataError && ["timeout", "network", "server"].includes(e.kind)) throw e;
            return this.loadSchema();
          });
    const promise = detachedFromCall(() => loadMetadata(this))
      .then(
        (meta) => {
          schema.meta = meta;
          schema.loadedBy = this;
          schema.loadedAt = Date.now();
          schema.staleAt = Date.now() + METADATA_TTL_MS;
          return meta;
        },
        (error: unknown) => {
          schema.staleAt = Date.now() + METADATA_RETRY_MS;
          if (schema.meta && !this.closing.signal.aborted)
            logger.warn(
              { database: this.conn.name, err: error instanceof Error ? error.message : String(error) },
              "Схему 1С обновить не удалось, ответы строятся на прежней",
            );
          throw error;
        },
      )
      .finally(() => (schema.loading = undefined));
    schema.loading = { owner: this, promise };
    return promise;
  }

  /** Приложение закрылось: описание базы качать больше не для кого. Отправленную запись это не трогает. */
  stopLoading(): void {
    this.closing.abort();
  }

  /**
   * Перечитывает схему, если её читали давнее minAgeMs, — перед отказом «объект не опубликован»: его могли только
   * что добавить в «Состав OData». true — прочитана новая схема. Прежняя при сбое остаётся, а повтор — не раньше,
   * чем через minAgeMs: опечатка в имени объекта не должна тянуть $metadata на каждый вызов.
   */
  refreshIfOlderThan(minAgeMs: number): Promise<boolean> {
    if (this.recheck) return untilCallAborted(this.recheck);
    const { loadedAt } = this.schema;
    if (loadedAt === undefined || Date.now() - Math.max(loadedAt, this.recheckedAt) < minAgeMs)
      return Promise.resolve(false);
    this.recheckedAt = Date.now();
    this.recheck = this.loadSchema()
      .then(
        () => true,
        () => false,
      )
      .finally(() => (this.recheck = undefined));
    return untilCallAborted(this.recheck);
  }

  /** Журнал операций записи создаётся при первом обращении: чтению и read-only он не нужен. */
  private get writeJournal(): WriteOperationJournal {
    this.journal ??= new WriteOperationJournal(
      this.behavior.writeJournalDir,
      this.conn.name,
      this.conn.baseUrl,
    );
    return this.journal;
  }

  /**
   * Гард записи — два явных предохранителя должны быть сняты:
   *  1) глобально READ_ONLY=false (behavior.readOnly === false);
   *  2) на конкретной базе ODATA_WRITABLE=true (одна база) или ODATA_DB_<ИМЯ>_WRITABLE=true (conn.writable).
   */
  private assertWritable(method: string): void {
    if (READ_METHODS.has(method)) return;
    if (this.behavior.readOnly) {
      throw new ODataError({
        kind: "bad_request",
        message: `Операция ${method} запрещена: сервер в режиме только-чтение (снимите READ_ONLY=false в .env)`,
      });
    }
    if (!this.conn.writable) {
      throw new ODataError({
        kind: "bad_request",
        message: `Запись в базу "${this.conn.name}" запрещена: задайте ${writableHint(this.conn)} (в .env или в блоке env конфига MCP-клиента)`,
      });
    }
  }

  /** Абсолютный URL: базовый URL + относительный путь (path уже с query). */
  private url(path: string): string {
    return resourceUrl(this.conn.baseUrl, path);
  }

  /**
   * Низкоуровневый запрос с таймаутом и retry.
   * Возвращает распарсенный JSON указанного типа.
   */
  async request<T>(
    path: string,
    method = "GET",
    body?: unknown,
    headers: Record<string, string> = {},
  ): Promise<T> {
    this.assertWritable(method);
    const restricted = method === "GET" && allowedOnly(this.conn);
    const url = this.url(restricted ? withAllowedOnly(path) : path);
    // Любая запись, включая bodyless Post/Unpost, отправляется один раз; retry только чтению.
    const maxAttempts = READ_METHODS.has(method) ? this.behavior.retries + 1 : 1;
    const edit = READ_METHODS.has(method) ? undefined : versionCheck();
    const reached = edit?.reached ?? false;
    // Отмена и лимит вызова — только чтению: обрыв отправленной записи оставил бы неизвестный исход.
    const signal = READ_METHODS.has(method) ? callSignal() : undefined;

    let lastErr: ODataError | undefined;
    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      if (signal?.aborted) throw callAbortError();
      // Место под HTTP — до тайм-аута запроса: ожидание места в тайм-аут 1С не входит.
      const release = await this.acquire(signal);
      // Пароль — после ожидания места и на каждой попытке: отвергнутый, пока запрос стоял в очереди, не уйдёт.
      const authorization = await this.authorization().catch((e: unknown) => {
        release();
        throw e;
      });
      const controller = new AbortController();
      // Запись не повторяется, и долгое проведение не должно упираться в таймаут чтения (ODATA_WRITE_TIMEOUT_MS).
      const timeoutMs = READ_METHODS.has(method)
        ? this.behavior.timeoutMs
        : (this.behavior.writeTimeoutMs ?? this.behavior.timeoutMs);
      const timer = setTimeout(() => controller.abort(), timeoutMs);
      const started = performance.now();
      try {
        logger.debug({ url, method, attempt }, "odata request");
        if (edit) edit.reached = true;
        const res = await fetch(url, {
          method,
          headers: {
            Authorization: authorization,
            Accept: "application/json",
            ...(body === undefined ? {} : { "Content-Type": "application/json" }),
            ...headers,
          },
          ...(body === undefined ? {} : { body: JSON.stringify(body) }),
          signal: signal ? AbortSignal.any([controller.signal, signal]) : controller.signal,
        });

        const ms = Math.round(performance.now() - started);
        if (res.ok) this.answered(res.status, authorization);
        else {
          const body = await res.text().catch(() => undefined);
          this.answered(res.status, authorization, body);
          const list = method === "GET" && withAllowedOnly(path) !== path;
          const hint = list && !restricted ? this.restrictedHint() : undefined;
          const err = fromHttpStatus(res.status, url, body, { method, path, hint });
          logger.warn({ url: withoutQuery(url), status: res.status, ms, kind: err.kind }, "odata error");
          if (err.retryable && attempt < maxAttempts) {
            lastErr = err;
            release(); // пауза между повторами не держит место
            await backoff(attempt, res.headers.get("Retry-After"), signal);
            continue;
          }
          throw err;
        }

        logger.debug({ url, status: res.status, ms }, "odata ok");
        // Действия (Post/Unpost) могут вернуть пустое тело — это не ошибка.
        const text = await res.text();
        return parseBody<T>(text, res.headers.get("Content-Type"), url, method);
      } catch (e) {
        if (signal?.aborted) throw callAbortError();
        const err = normalize(e, url, this.conn.name);
        if (edit && isDefinitiveRejection(err)) edit.reached = reached;
        if (err.retryable && attempt < maxAttempts) {
          lastErr = err;
          logger.warn({ url: withoutQuery(url), kind: err.kind, attempt }, "retrying");
          release();
          await backoff(attempt, undefined, signal);
          continue;
        }
        throw err;
      } finally {
        clearTimeout(timer);
        release();
      }
    }
    throw lastErr ?? new ODataError({ kind: "unknown", message: "Запрос не выполнен", url });
  }

  /** Запрос коллекции (массив в поле value). */
  async getCollection<T extends ODataEntity = ODataEntity>(path: string): Promise<ODataCollection<T>> {
    const page = await this.request<ODataCollection<T> | null | undefined>(path);
    if (!Array.isArray(page?.value)) throw notOData(this.url(path), "нет списка строк (value)");
    return page;
  }

  /** Запрос одной сущности по полному пути с ключом. */
  async getEntity<T extends ODataEntity = ODataEntity>(path: string): Promise<T> {
    const entity = await this.request<T | null | undefined>(path);
    if (!entity || typeof entity !== "object" || Array.isArray(entity))
      throw notOData(this.url(path), "нет объекта");
    return entity;
  }

  /** Создаёт объект (POST). Возвращает созданную сущность с Ref_Key. */
  async create<T extends ODataEntity = ODataEntity>(entitySet: string, payload: object): Promise<T> {
    // Гард — до резервирования в журнале: в режиме только-чтение операция не должна оставлять следов.
    this.assertWritable("POST");
    const send = async (body: object, refKey?: string) => {
      const created = await this.request<T>(`${entitySet}?$format=json`, "POST", body);
      if (
        !created ||
        typeof created !== "object" ||
        Array.isArray(created) ||
        // Ссылку назначили мы: ответ без неё — не объект 1С, а чужой JSON, и «создано» он не доказывает.
        (refKey && !isObject(created, refKey))
      ) {
        throw new ODataError({
          kind: "unknown",
          message: "1С ответила на создание без объекта; результат записи нужно сверить вручную.",
        });
      }
      return created;
    };
    const operationId = currentWriteOperationId();
    if (operationId) {
      const requestHash = currentWriteRequestHash();
      if (!requestHash) throw new Error("Для подтверждённой записи отсутствует отпечаток предпросмотра.");
      // Ref_Key, назначенный при предпросмотре: повтор с ним 1С отвергнет (уникальный индекс),
      // а сверка после таймаута — простой GET. В отпечаток payload не входит.
      const refKey = await this.writeJournal.refKeyOf(operationId);
      const body = refKey ? { Ref_Key: refKey, ...payload } : payload;
      return this.writeJournal.execute(
        operationId,
        entitySet,
        payload as Record<string, unknown>,
        requestHash,
        () => send(body, refKey),
        undefined,
        refKey ? () => this.findCreated<T>(entitySet, refKey) : undefined,
      );
    }
    return send(payload);
  }

  /**
   * Объект по назначенной ссылке; undefined — 1С ответила «не найден». Ответ без этого объекта (пустой, чужой JSON) не
   * говорит ни «записан», ни «не записан». Прочие сбои чтения — ошибкой.
   */
  async findCreated<T extends ODataEntity = ODataEntity>(
    entitySet: string,
    ref: string,
  ): Promise<T | undefined> {
    const path = `${entitySet}(guid'${ref}')?$format=json`;
    try {
      const found = await this.getEntity<T>(path);
      if (isObject(found, ref)) return found;
      throw notOData(this.url(path), "нет объекта");
    } catch (error) {
      if (!(error instanceof ODataError)) throw error;
      if (error.kind === "not_found") return undefined;
      // Прав на чтение этой записи нет (RLS), а записать её 1С могла: новый предпросмотр дал бы дубль.
      if (error.kind !== "parse" && !error.denied) throw error;
      throw new ODataError({
        kind: error.kind,
        denied: error.denied,
        url: error.url,
        cause: error,
        message:
          `${error.message} Записан ли объект, неизвестно: повторите подтверждение с тем же operationId и теми же ` +
          "аргументами. Новый предпросмотр не делайте — он создал бы второй объект.",
      });
    }
  }

  /**
   * Предпросмотр операции записи: отпечаток в журнал. Для создания (withRefKey) назначается и
   * Ref_Key будущего объекта (UUIDv1) — подтверждение отправит именно его.
   */
  async prepareCreate(
    entitySet: string,
    payload: Record<string, unknown>,
    { withRefKey = true }: { withRefKey?: boolean } = {},
  ): Promise<string | undefined> {
    // Предпросмотр при выключенной записи ничего не пишет на диск (READ_ONLY по умолчанию).
    if (this.behavior.readOnly || !this.conn.writable) return undefined;
    const operationId = currentWriteOperationId();
    const requestHash = currentWriteRequestHash();
    if (!operationId || !requestHash)
      throw new Error("Для предпросмотра записи отсутствуют operationId и отпечаток запроса.");
    return this.writeJournal.prepare(
      operationId,
      entitySet,
      payload,
      requestHash,
      withRefKey ? uuidV1() : undefined,
    );
  }

  /** Можно ли писать в эту базу: иначе предпросмотр следов на диске не оставляет, а подтверждение откажет само. */
  get writesAllowed(): boolean {
    return !this.behavior.readOnly && this.conn.writable;
  }

  prepareEdit(operationId: string, target: string, requestHash: string): Promise<void> {
    return this.writeJournal.prepareEdit(operationId, target, requestHash);
  }

  editPreview(operationId: string, requestHash: string) {
    return this.writeJournal.editPreview(operationId, requestHash);
  }

  claimEdit(operationId: string): () => void {
    return this.writeJournal.claimEdit(operationId);
  }

  markEdit(entry: JournalEntry, done: boolean, attempted = true): Promise<void> {
    return this.writeJournal.markEdit(entry, done, attempted);
  }

  /** Запись журнала операции записи (для write.operation.status). */
  operationEntry(operationId: string) {
    return this.writeJournal.lookup(operationId);
  }

  /** Фиксирует найденный сверкой результат неизвестной операции. */
  reconcileOperation(operationId: string, result: ODataEntity): Promise<void> {
    return this.writeJournal.reconcile(operationId, result);
  }

  /**
   * PATCH, который нельзя слепо повторять (добавление/удаление строки документа): при
   * подтверждении с operationId идёт через журнал. key — стабильная часть операции
   * (одинаковая в предпросмотре и подтверждении), check — как сверить результат с 1С.
   */
  async patchOnce<T extends ODataEntity = ODataEntity>(
    path: string,
    payload: object,
    entitySet: string,
    key: Record<string, unknown>,
    check: OperationCheck,
  ): Promise<T> {
    this.assertWritable("PATCH");
    const send = () => this.request<T>(path, "PATCH", payload);
    const operationId = currentWriteOperationId();
    if (!operationId) return send();
    const requestHash = currentWriteRequestHash();
    if (!requestHash) throw new Error("Для подтверждённой записи отсутствует отпечаток предпросмотра.");
    return this.writeJournal.execute(operationId, entitySet, key, requestHash, send, check);
  }

  /** Journaled independent-register write; verification remains inside the durable operation. */
  async writeRecordOnce<T extends ODataEntity>(
    entitySet: string,
    operation: Record<string, unknown>,
    sendAndVerify: () => Promise<T>,
    check?: OperationCheck,
  ): Promise<T> {
    this.assertWritable("POST/PATCH");
    const operationId = currentWriteOperationId();
    const requestHash = currentWriteRequestHash();
    if (!operationId || !requestHash)
      throw new Error("Для записи настройки нужен operationId из предпросмотра.");
    return this.writeJournal.execute(operationId, entitySet, operation, requestHash, sendAndVerify, check);
  }

  /** Итог уже подтверждённой операции (для повтора до повторного чтения 1С); undefined — не подтверждалась. */
  async operationSettled(
    operationId: string,
    requestHash: string,
  ): Promise<
    | { entitySet: string; result: Record<string, string>; reconciled?: boolean; deletionMark?: boolean }
    | undefined
  > {
    if (this.behavior.readOnly || !this.conn.writable) return undefined;
    // Создание с назначенной ссылкой и неизвестным исходом (1.1): сначала чтение по ссылке — до того, как инструмент
    // заново проверит 1С (иначе, например, проверка дубля ИНН нашла бы уже созданного контрагента и отказала).
    const entry = await this.writeJournal.lookup(operationId);
    // Другие аргументы при неизвестном исходе создания: совет «новый предпросмотр» создал бы второй объект, если первая
    // запись дошла (ревью 1.1) — просим повторить с теми же аргументами.
    if (entry && isRetryableCreate(entry) && entry.requestHash !== requestHash)
      throw new InputError(
        `Аргументы не совпадают с предпросмотром operationId ${operationId}, а исход прошлой попытки создания неизвестен. ` +
          "Повторите подтверждение с теми же аргументами, что в предпросмотре: новый предпросмотр мог бы создать второй объект.",
      );
    if (entry && isRetryableCreate(entry) && entry.requestHash === requestHash) {
      if (this.writeJournal.isLive(operationId)) throw inProgressError(operationId);
      const found = await this.findCreated(entry.entitySet, entry.refKey);
      if (!found) return undefined; // объекта нет — инструмент соберёт запись, журнал повторит POST с той же ссылкой
      await this.writeJournal.reconcile(operationId, found);
      const result: Record<string, string> = {};
      for (const k of ["Ref_Key", "Code", "Number"])
        if (typeof found[k] === "string") result[k] = found[k] as string;
      return {
        entitySet: entry.entitySet,
        result,
        reconciled: true,
        ...(found["DeletionMark"] === true ? { deletionMark: true } : {}),
      };
    }
    return this.writeJournal.settled(operationId, requestHash);
  }

  /** Запрос записи по операции идёт в этом процессе прямо сейчас. */
  isOperationLive(operationId: string): boolean {
    return this.writeJournal.isLive(operationId);
  }

  /** Состояние журнала для health_check (только когда запись в базу включена). */
  async journalSummary() {
    if (this.behavior.readOnly || !this.conn.writable) return undefined;
    return this.writeJournal.summary();
  }

  /** Сверка показала, что операция до 1С не дошла. */
  markOperationNotApplied(operationId: string): Promise<void> {
    return this.writeJournal.markNotApplied(operationId);
  }

  /** Изменяет объект (PATCH) по полному пути с ключом. */
  async patch<T extends ODataEntity = ODataEntity>(path: string, payload: object): Promise<T> {
    return this.request<T>(path, "PATCH", payload);
  }

  /** Вызывает bound-действие (напр. .../Post). POST без тела. */
  async action<T = unknown>(path: string): Promise<T> {
    return this.request<T>(path, "POST");
  }

  /** Сырой текст (для $metadata — это XML, не JSON). */
  async getText(path: string): Promise<string> {
    this.assertWritable("GET");
    const url = this.url(path);
    const schema = path === "$metadata";
    const signal = schema ? anySignal(callSignal(), this.closing.signal) : callSignal();
    if (signal?.aborted) throw callAbortError() ?? closedError();
    const release = await this.acquire(signal);
    const authorization = await this.authorization().catch((e: unknown) => {
      release();
      throw e;
    });
    const controller = new AbortController();
    let timer = setTimeout(() => controller.abort(), this.behavior.timeoutMs);
    let totalTimer: ReturnType<typeof setTimeout> | undefined;
    let body: BodyProgress | undefined;
    let stalled = false;
    try {
      const res = await fetch(url, {
        method: "GET",
        // Без Accept 1С отвечает на отказ в XML.
        headers: { Authorization: authorization, ...(schema ? {} : { Accept: "application/json" }) },
        signal: signal ? AbortSignal.any([controller.signal, signal]) : controller.signal,
      });
      // 1С уже отвечает — дальше время уходит на передачу. Молчащая база по-прежнему отваливается по timeoutMs.
      clearTimeout(timer);
      const stallMs = Math.max(this.behavior.timeoutMs, BODY_STALL_MS);
      const stall = () =>
        setTimeout(() => {
          stalled = !controller.signal.aborted;
          controller.abort();
        }, stallMs);
      timer = stall();
      totalTimer = setTimeout(() => controller.abort(), Math.max(this.behavior.timeoutMs, BODY_TOTAL_MS));
      const onData = () => {
        clearTimeout(timer);
        timer = stall();
      };
      if (res.ok) this.answered(res.status, authorization);
      else {
        const body = await res.text().catch(() => undefined);
        this.answered(res.status, authorization, body);
        throw fromHttpStatus(res.status, url, body, { method: "GET", path });
      }
      body = { startedAt: Date.now(), lastAt: Date.now(), received: 0, total: plainLength(res) };
      const text = await readText(res, body, onData);
      if (isHtml(text, res.headers.get("Content-Type"))) throw htmlPageError(text, url, "GET");
      return text;
    } catch (e) {
      if (signal?.aborted) throw callAbortError() ?? closedError();
      if (body && schema && isAbort(e)) throw slowMetadata(body, stalled, url, e);
      const err = normalize(e, url, this.conn.name);
      throw body && schema && err.kind === "network" ? brokenMetadata(body, err) : err;
    } finally {
      clearTimeout(timer);
      clearTimeout(totalTimer);
      release();
    }
  }

  /** Место под запрос; прерванное ожидание — ошибка отмены или лимита вызова. */
  private async acquire(signal: AbortSignal | undefined): Promise<() => void> {
    try {
      return await this.limiter.acquire(signal);
    } catch (e) {
      if (signal?.aborted) throw callAbortError() ?? closedError();
      throw e;
    }
  }
}

/**
 * URL для журнала на обычных уровнях: в $filter бывают названия контрагентов и ИНН из запроса пользователя,
 * а журнал живёт долго. Полный URL остаётся только на LOG_LEVEL=debug, который включают для разбора сбоя.
 */
const withoutQuery = (url: string): string => url.split("?")[0]!;

/**
 * Тело успешного ответа. Публикация 1С (в том числе 1cfresh) на отказ доступа или исключение
 * сервера может ответить HTML-страницей с кодом 200 — это не OData и не сетевой сбой: повторять
 * такой запрос бесполезно, а при записи исход неизвестен (kind parse — не однозначный отказ).
 */
function parseBody<T>(text: string, contentType: string | null, url: string, method: string): T {
  if (!text) return undefined as T;
  if (isHtml(text, contentType)) throw htmlPageError(text, url, method);
  try {
    return JSON.parse(text) as T;
  } catch (e) {
    throw new ODataError({
      kind: "parse",
      url,
      cause: e,
      message: `1С ответила не в формате OData (JSON): ${pageText(text)}${writeNote(method)}`,
    });
  }
}

/** Ответ — объект именно с этой ссылкой. */
const isObject = (entity: object, ref: string): boolean =>
  String((entity as Record<string, unknown>)["Ref_Key"]).toLowerCase() === ref.toLowerCase();

/**
 * Чтение: 200 с пустым телом, null или чужим JSON (так отвечает сбойный промежуточный сервер). Это не «данных нет»:
 * отчёт по такому ответу показал бы ноль.
 */
function notOData(url: string, what: string): ODataError {
  return new ODataError({
    kind: "parse",
    url,
    message: `1С ответила не в формате OData: в ответе ${what}. Повторите запрос; если ошибка остаётся, проверьте публикацию OData и промежуточный сервер.`,
  });
}

function isHtml(text: string, contentType: string | null): boolean {
  return /text\/html/i.test(contentType ?? "") || /^\s*<(!doctype html|html)[\s>]/i.test(text);
}

function htmlPageError(text: string, url: string, method: string): ODataError {
  return new ODataError({
    kind: "parse",
    url,
    message:
      `1С вернула HTML-страницу вместо ответа OData: ${pageText(text)}. Обычно это страница входа, ` +
      "отказа в доступе или ошибки публикации; проверьте доступ к базе и публикацию OData." +
      writeNote(method),
  });
}

/** Короткий текст страницы для сообщения: заголовок или начало текста без разметки, до 200 символов. */
function pageText(text: string): string {
  const title = /<title[^>]*>([^<]*)<\/title>/i.exec(text)?.[1]?.trim();
  const plain = (title || text.replace(/<(script|style)[\s\S]*?<\/\1>/gi, " ").replace(/<[^>]+>/g, " "))
    .replace(/&nbsp;/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  return plain.length > 200 ? `${plain.slice(0, 200)}…` : plain || "пустая страница";
}

function writeNote(method: string): string {
  return READ_METHODS.has(method)
    ? ""
    : " Запрос на запись отправлен, исход неизвестен — сверьте результат в 1С, прежде чем повторять.";
}

/** Причина обрыва словами: fetch говорит только «fetch failed», настоящий код — в cause. */
function networkReason(e: unknown): string {
  const cause =
    e instanceof Error ? (e.cause as { code?: unknown; message?: unknown } | undefined) : undefined;
  const code = typeof cause?.code === "string" ? cause.code : "";
  const known: ReadonlyArray<readonly [RegExp, string]> = [
    [/ENOTFOUND|EAI_AGAIN/, "имя сервера не найдено"],
    [/ECONNREFUSED/, "соединение отклонено — по этому адресу и порту никто не отвечает"],
    [/ETIMEDOUT|EHOSTUNREACH|ENETUNREACH|UND_ERR_CONNECT_TIMEOUT/, "сервер недоступен из этой сети"],
    [/ECONNRESET|UND_ERR_SOCKET|EPIPE/, "соединение оборвалось"],
    [/CERT|SSL|TLS|SELF_SIGNED|UNABLE_TO/, "сертификат сервера не принят"],
  ];
  const text = known.find(([re]) => re.test(code))?.[1];
  if (text) return `${text} (${code})`;
  const message = typeof cause?.message === "string" ? cause.message : e instanceof Error ? e.message : "";
  return [message || "причина неизвестна", code && !message.includes(code) ? `(${code})` : ""]
    .filter(Boolean)
    .join(" ");
}

const isAbort = (e: unknown): boolean => e instanceof Error && e.name === "AbortError";

/** Сколько тела ответа уже пришло — чтобы при обрыве по времени назвать причину. */
interface BodyProgress {
  startedAt: number;
  /** Когда пришла последняя часть. */
  lastAt: number;
  received: number;
  /** Полный размер; у сжатого ответа неизвестен: Content-Length там — размер архива, а считаем распакованное. */
  total: number | undefined;
}

function plainLength(res: Response): number | undefined {
  if (res.headers.get("Content-Encoding")) return undefined;
  const length = Number(res.headers.get("Content-Length"));
  return Number.isFinite(length) && length > 0 ? length : undefined;
}

/** Как res.text(), но с учётом полученного. */
async function readText(res: Response, progress: BodyProgress, onData: () => void): Promise<string> {
  if (!res.body) return res.text();
  const decoder = new TextDecoder();
  const parts: string[] = [];
  const reader = res.body.getReader();
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    progress.received += value.byteLength;
    progress.lastAt = Date.now();
    onData();
    parts.push(decoder.decode(value, { stream: true }));
  }
  parts.push(decoder.decode());
  return parts.join("");
}

const megabytes = (bytes: number): string => (bytes / 1e6).toFixed(1).replace(".", ",");

const received = ({ received, total }: BodyProgress): string =>
  `получено ${megabytes(received)} МБ${total ? ` из ${megabytes(total)} МБ` : ""}`;

const anySignal = (call: AbortSignal | undefined, closing: AbortSignal): AbortSignal =>
  call ? AbortSignal.any([call, closing]) : closing;

const closedError = (): ODataError =>
  new ODataError({
    kind: "cancelled",
    message: "Приложение закрыло соединение, загрузка описания базы остановлена.",
  });

/** Соединение оборвалось посреди описания базы. */
function brokenMetadata(body: BodyProgress, err: ODataError): ODataError {
  return new ODataError({
    kind: err.kind,
    message: `${err.message}. Описание базы скачалось не полностью: ${received(body)}. Повторите вопрос.`,
    url: err.url,
    cause: err.cause,
  });
}

/** 1С ответила, но описание базы не скачалось: «Превышен таймаут запроса» наводил на мысль, что база молчит. */
function slowMetadata(body: BodyProgress, stalled: boolean, url: string, cause: unknown): ODataError {
  const since = (at: number) => Math.round((Date.now() - at) / 1_000);
  const reason = stalled
    ? `${received(body)}, и ${since(body.lastAt)} с данные не приходят. 1С ответила, но связь с сервером прервалась`
    : `за ${since(body.startedAt)} с ${received(body)}. 1С отвечает, но связь с сервером медленная`;
  return new ODataError({
    kind: "timeout",
    message:
      `Описание базы не успело загрузиться: ${reason}. Повторите, когда связь станет лучше. ` +
      "Описание станет меньше, если убрать из «Состава OData» ненужные объекты.",
    url,
    cause,
  });
}

/** Преобразует исключение fetch/AbortController в ODataError. */
function normalize(e: unknown, url: string, base: string): ODataError {
  if (e instanceof ODataError) return e;
  if (isAbort(e)) {
    return new ODataError({ kind: "timeout", message: "Превышен таймаут запроса", url, cause: e });
  }
  return new ODataError({
    kind: "network",
    message: `Нет связи с сервером 1С базы «${base}»: ${networkReason(e)}`,
    url,
    cause: e,
  });
}

/** Экспоненциальная пауза с учётом заголовка Retry-After (если есть). */
async function backoff(attempt: number, retryAfter?: string | null, signal?: AbortSignal): Promise<void> {
  let ms = Math.min(1_000 * 2 ** (attempt - 1), 10_000);
  if (retryAfter) {
    const sec = Number(retryAfter);
    if (Number.isFinite(sec)) ms = Math.max(ms, sec * 1_000);
  }
  await new Promise<void>((resolve) => {
    const done = () => {
      clearTimeout(timer);
      signal?.removeEventListener("abort", done);
      resolve();
    };
    const timer = setTimeout(done, ms);
    signal?.addEventListener("abort", done, { once: true });
    if (signal?.aborted) done();
  });
}
