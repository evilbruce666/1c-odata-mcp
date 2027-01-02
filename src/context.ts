import type { Behavior, ConnectionConfig, RuntimeConfig } from "./config/env.js";
import { ODataClient, type ClientTools } from "./odata/client.js";
import { ODataError } from "./odata/errors.js";
import { SchemaCache } from "./odata/schema-cache.js";
import type { MetadataMap } from "./types/odata.js";

/**
 * Одно подключение к конкретной базе 1С: клиент + лениво-кешируемая карта
 * метаданных этой базы. У каждой базы свой кеш $metadata.
 */
export class Connection {
  readonly cfg: ConnectionConfig;
  readonly behavior: Behavior;
  readonly client: ODataClient;
  readonly regulatedCurrencySource: "database" | "global" | "default";

  constructor(cfg: ConnectionConfig, behavior: Behavior, tools?: ClientTools, schema?: SchemaCache) {
    this.cfg = cfg;
    this.behavior = {
      ...behavior,
      regulatedCurrencyCode: cfg.regulatedCurrencyCode ?? behavior.regulatedCurrencyCode ?? "643",
    };
    this.regulatedCurrencySource = cfg.regulatedCurrencyCode
      ? "database"
      : (behavior.regulatedCurrencySource ?? (behavior.regulatedCurrencyCode ? "global" : "default"));
    this.client = new ODataClient(cfg, this.behavior, tools, schema);
  }

  getMetadata(): Promise<MetadataMap> {
    return this.client.getMetadata();
  }

  async available(): Promise<ReadonlySet<string>> {
    const meta = await this.getMetadata();
    return new Set(meta.entities.keys());
  }
}

/**
 * Реестр всех настроенных баз. Инструменты получают его и выбирают базу
 * методом db(name): без имени — база по умолчанию.
 */
export class ServerContext {
  readonly defaultName: string;
  readonly behavior: Behavior;
  /** Пароль открытым текстом в файле приложения — для health_check; только у локального сервера. */
  passwordNotice: (() => string | undefined) | undefined;
  /** Сомнительные настройки — для health_check. */
  readonly configWarnings: readonly string[];
  private readonly map = new Map<string, Connection>();

  constructor(
    private readonly rc: RuntimeConfig,
    private readonly tools?: ClientTools,
  ) {
    this.defaultName = rc.defaultName;
    this.behavior = rc.behavior;
    this.configWarnings = rc.warnings;
    const schemas = new Map<string, SchemaCache>();
    for (const c of rc.connections) {
      const schema = schemas.get(c.baseUrl) ?? new SchemaCache();
      schemas.set(c.baseUrl, schema);
      this.map.set(c.name, new Connection(c, rc.behavior, tools, schema));
    }
  }

  /**
   * Тот же сервер, в котором есть только одна база: для токена этого логина (ODATA_DB_<ИМЯ>_HTTP_TOKEN). Остальные не
   * «запрещены», а неизвестны — ни одному инструменту не нужно об этом помнить. Подключение и его кэши общие.
   */
  only(name: string): ServerContext {
    const conn = this.db(name);
    const scoped = new ServerContext(
      { ...this.rc, connections: [], defaultName: conn.cfg.name, warnings: [] },
      this.tools,
    );
    scoped.map.set(conn.cfg.name, conn);
    return scoped;
  }

  /** Подключение по имени; без имени — база по умолчанию. Бросает понятную ошибку. */
  db(name?: string): Connection {
    const key = (name ?? this.defaultName).toLowerCase();
    const conn = this.map.get(key);
    if (!conn) {
      const known = [...this.map.keys()].join(", ");
      throw new ODataError({
        kind: "bad_request",
        message: `База "${name}" не настроена. Доступные базы: ${known}. См. list_databases.`,
      });
    }
    return conn;
  }

  /** Токены, выданные отдельным логинам (HTTP). */
  httpTokens(): Array<{ name: string; token: string }> {
    return [...this.map.values()].flatMap(({ cfg }) =>
      cfg.httpToken ? [{ name: cfg.name, token: cfg.httpToken }] : [],
    );
  }

  /** Приложение закрылось: остановить загрузку описаний баз, иначе процесс жил бы до её конца. */
  stopLoading(): void {
    for (const c of this.map.values()) c.client.stopLoading();
  }

  /** Список баз для list_databases. */
  databases(): Array<{ name: string; label?: string; isDefault: boolean }> {
    return [...this.map.values()].map((c) => ({
      name: c.cfg.name,
      ...(c.cfg.label ? { label: c.cfg.label } : {}),
      isDefault: c.cfg.name === this.defaultName,
    }));
  }
}
