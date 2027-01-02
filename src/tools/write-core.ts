import { type Connection } from "../context.js";
import { currentWriteOperationId } from "../odata/write-operation-context.js";
import { resolveOrgOrDefault } from "../odata/orgs.js";
import { type ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { and, cmp, odataGuid, odataString, contains, buildQuery, refGuid } from "../odata/query.js";
import { fetchAll } from "../odata/pagination.js";
import { resolveEntity, CATALOGS, WRITE_DOCUMENTS } from "../config/mapping.js";
import { requireEntity } from "../odata/publication.js";
import {
  type NomAccounts,
  nomenclatureAccountsMany,
  accountsByCode,
  resolveDefaultAccounts,
} from "../odata/accounting.js";
import { type AccountDefault } from "../config/accounting.js";
import { z } from "zod";
import { NO_SETTLEMENT_KINDS } from "../odata/corr-account.js";
import { ALIGN_HINT } from "../odata/existing-bank-settlement.js";
import { ODataError } from "../odata/errors.js";
import { currentResponsible, RESPONSIBLE_FIELDS } from "../odata/responsible-context.js";
import {
  erpBase,
  ERP_NOTE,
  familyOf,
  UNKNOWN_BASE_NOTE,
  tradeNomenclatureSchema,
} from "../odata/configuration.js";
import { ok, fail } from "./_shared.js";
import { tryPreviewView } from "./preview-view.js";
import { writableHint } from "../config/env.js";
import { versionCheck } from "../odata/version-context.js";

/**
 * Общее ядро записи: сборка, предпросмотр и отправка документа, резолверы шапки и счетов. Им пользуются инструменты всех
 * конфигураций, поэтому здесь нет импортов из их модулей — иначе вернётся цикл через write.ts.
 */

/**
 * Дата → формат 1С Edm.DateTime ('YYYY-MM-DDTHH:mm:ss', без зоны).
 * Берём ЛОКАЛЬНЫЕ компоненты (не toISOString/UTC): 1С хранит «настенную» дату без
 * зоны, а UTC-сдвиг в плюсовых поясах уводит полночь на предыдущий день.
 */
export function odataDate(d: Date): string {
  const p = (n: number): string => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
}

/**
 * Дата документа или договора: заданный день — на полночь; по умолчанию — момент предпросмотра этой операции (при
 * подтверждении — из журнала). Журнал сравнивает у дат только день, и «сейчас» при подтверждении после полуночи давало
 * другой день: подтверждение отказывало, а документ получил бы не ту дату, что в предпросмотре.
 */
export async function docDate(conn: Connection, date: string | undefined): Promise<string> {
  if (date) return odataDate(new Date(`${date}T00:00:00`));
  const operationId = currentWriteOperationId();
  const entry = operationId ? await conn.client.operationEntry(operationId) : undefined;
  return odataDate(entry?.createdAt ? new Date(entry.createdAt) : new Date());
}

/** Резолвит организацию: по названию, либо авто, если в базе ровно одна. */
export async function resolveOrg(
  conn: Connection,
  organization: string | undefined,
): Promise<{ key: string; name: string }> {
  const o = await resolveOrgOrDefault(conn, organization);
  return { key: o.ref, name: o.name };
}

/** Ref_Key организации (по названию или единственной в базе) — для сборщиков Управления торговлей. */
export async function resolveOrgRef(conn: Connection, organization: string | undefined): Promise<string> {
  return (await resolveOrg(conn, organization)).key;
}

/** Сколько совпадений по части названия читать, чтобы назвать варианты в отказе. */
const NAME_MATCH_LIMIT = 20;

/** Единственный объект; несколько — отказ с кодами и ссылками: первое дало бы документ с чужим складом или валютой. */
function singleMatch(rows: readonly ODataEntity[], query: string, label: string): ODataEntity {
  if (rows.length === 1) return rows[0] as ODataEntity;
  const variants = rows
    .slice(0, 10)
    .map((r) => {
      const code = r["Code"] ? `код ${String(r["Code"]).trim()}, ` : "";
      return `${String(r["Description"] ?? "")} (${code}${String(r["Ref_Key"])})`;
    })
    .join("; ");
  throw new InputError(
    `${label}: под «${query}» подходит несколько: ${variants}. Укажите Ref_Key, код или название точнее. Ничего не записано.`,
  );
}

const catalogProps = async (conn: Connection, set: string): Promise<Set<string>> =>
  new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));

/** Рабочие объекты: помеченные на удаление и папки документ не должен получать. */
const activeOnly = (props: ReadonlySet<string>): string =>
  and(
    props.has("DeletionMark") ? cmp("DeletionMark", "eq", "false") : undefined,
    props.has("IsFolder") ? cmp("IsFolder", "eq", "false") : undefined,
  );

/**
 * Объект справочника по Ref_Key, коду или названию. Помеченные на удаление и папки не выбираются. Точное название
 * ищется отдельным запросом: среди совпадений по части оно могло бы не попасть в выборку и потеряться.
 */
export async function findCatalogObject(
  conn: Connection,
  set: string,
  query: string,
  label: string,
  codeFirst: boolean,
  /** Поля, которые нужны вызывающему сверх ссылки и названия. */
  extra: readonly string[] = [],
): Promise<ODataEntity | undefined> {
  const props = await catalogProps(conn, set);
  const select = ["Ref_Key", "Description", ...["Code", ...extra].filter((f) => props.has(f))];
  const active = activeOnly(props);
  const read = async (condition: string) =>
    (
      await fetchAll<ODataEntity>(
        conn.client,
        set,
        { filter: and(condition, active || undefined), select },
        NAME_MATCH_LIMIT,
        NAME_MATCH_LIMIT,
      )
    ).rows;
  if (GUID_RE.test(query)) {
    const rows = await read(cmp("Ref_Key", "eq", odataGuid(query.replace(/[{}]/g, ""))));
    return rows[0];
  }
  // Пустой substringof в 1С находит всё, и единственный объект выбрался бы по строке из пробелов.
  if (!query) throw new InputError(`${label}: пустое значение. Ничего не записано.`);
  const byCode = () =>
    props.has("Code") ? read(cmp("Code", "eq", odataString(query))) : Promise.resolve([] as ODataEntity[]);
  const byName = () => read(cmp("Description", "eq", odataString(query)));
  for (const step of codeFirst ? [byCode, byName] : [byName, byCode]) {
    const rows = await step();
    if (rows.length) return singleMatch(rows, query, label);
    // Точное название у помеченного объекта: иначе молча выбрался бы другой, с таким кодом или похожим названием.
    if (step === byName) {
      const { rows: hidden } = await fetchAll<ODataEntity>(
        conn.client,
        set,
        { filter: cmp("Description", "eq", odataString(query)), select },
        1,
        1,
      );
      if (hidden.length) {
        throw new InputError(
          `${label}: «${query}» помечен на удаление или это папка. Укажите рабочий объект точным названием, кодом или Ref_Key. Ничего не записано.`,
        );
      }
    }
  }
  const partial = await read(contains("Description", query));
  if (!partial.length) return undefined;
  const wanted = query.toLowerCase();
  const exact = partial.filter(
    (r) =>
      String(r["Description"] ?? "")
        .trim()
        .toLowerCase() === wanted,
  );
  return singleMatch(exact.length ? exact : partial, query, label);
}

/** Резолвит склад по названию; если не задан и склад один — берёт его; иначе undefined. */
export async function resolveWarehouse(
  conn: Connection,
  rawName: string | undefined,
): Promise<string | undefined> {
  const name = rawName?.trim();
  if (rawName !== undefined && !name) throw new InputError("Склад: пустое значение. Ничего не записано.");
  const set = resolveEntity(CATALOGS.warehouses, await conn.available());
  if (!set) {
    if (name)
      throw new InputError(
        `Справочник складов не опубликован в OData: склад "${name}" выбрать нельзя. Ничего не записано.`,
      );
    return undefined;
  }
  if (name) {
    const found = await findCatalogObject(conn, set, name, "Склад", false);
    if (!found) throw new InputError(`Склад "${name}" не найден (см. list_entities / справочник складов).`);
    return String(found["Ref_Key"]);
  }
  const active = activeOnly(await catalogProps(conn, set));
  const { rows } = await fetchAll(
    conn.client,
    set,
    { filter: active || undefined, select: ["Ref_Key"] },
    2,
    2,
  );
  return rows.length === 1 ? String((rows[0] as ODataEntity)["Ref_Key"]) : undefined;
}

/**
 * Резолвит элемент справочника по точному коду или части наименования.
 * Публикацию проверяет (requireEntity). Бросает Error, если не найдено.
 */
export async function resolveCatalogItem(
  conn: Connection,
  candidates: readonly string[],
  label: string,
  query: string,
): Promise<{ ref: string; code?: string; name?: string }> {
  const set = await requireEntity(conn, candidates, label);
  const first = await findCatalogObject(conn, set, query.trim(), label, true);
  if (!first) throw new InputError(`${label}: «${query}» не найдено (по коду или наименованию).`);
  return {
    ref: String(first["Ref_Key"]),
    code: first["Code"] ? String(first["Code"]) : undefined,
    name: first["Description"] ? String(first["Description"]) : undefined,
  };
}

export const GUID_RE = /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/;

export interface GoodsLine {
  nomenclatureRef: string;
  quantity: number;
  price: number;
  vatRate: string;
  /** Содержание строки — печатается в счёте/УПД (для услуг обязательно по смыслу). */
  content?: string | undefined;
  /** Счёт доходов: код плана счетов («90.01.2») или готовый Ref_Key. */
  incomeAccount?: string | undefined;
  /** Счёт расходов/себестоимости: код («90.02.2») или Ref_Key. */
  expenseAccount?: string | undefined;
  /** Исходная строка документа (при правке существующего) — чтобы не терять её поля. */
  source?: Record<string, unknown> | undefined;
  /** Серия и характеристика — Управление торговлей; в Бухгалтерии — отказ. */
  seriesRef?: string | undefined;
  characteristicRef?: string | undefined;
}
export type LineAccountsFor = (line: GoodsLine) => Record<string, string>;

/**
 * Резолвит счета учёта по каждой номенклатуре: сперва из регистра «Счета учёта
 * номенклатуры», недостающее добивает дефолтами по кодам плана счетов.
 */
async function resolveLineAccounts(
  conn: Connection,
  orgKey: string,
  nomRefs: string[],
  defaults: NomAccounts,
  /** Склад документа: записи регистра по складу и типу склада подходят только ему. */
  warehouseKey?: string,
): Promise<Map<string, NomAccounts>> {
  const map = new Map<string, NomAccounts>();
  const regs = await nomenclatureAccountsMany(conn, orgKey, nomRefs, { warehouseKey });
  for (const ref of new Set(nomRefs)) {
    const reg = regs?.get(ref);
    map.set(ref, {
      goods: reg?.goods ?? defaults.goods,
      incomingVat: reg?.incomingVat ?? defaults.incomingVat,
      outgoingVat: reg?.outgoingVat ?? defaults.outgoingVat,
      income: reg?.income ?? defaults.income,
      expense: reg?.expense ?? defaults.expense,
    });
  }
  return map;
}

/**
 * Делит заданные пользователем счета на готовые ссылки (GUID — берём как есть,
 * нормализуя фигурные скобки) и коды плана счетов, которые надо найти в базе.
 * Ключ карты и элементы codes — исходное значение после trim.
 */
export function splitAccountRefs(values: Array<string | undefined>): {
  refs: Map<string, string>;
  codes: string[];
} {
  const refs = new Map<string, string>();
  const codes = new Set<string>();
  for (const v of values) {
    const t = v?.trim();
    if (!t) continue;
    if (GUID_RE.test(t)) refs.set(t, t.replace(/[{}]/g, ""));
    else codes.add(t);
  }
  return { refs, codes: [...codes] };
}

/**
 * Резолвит заданные пользователем счета: код плана счетов («90.01.2») → Ref_Key,
 * готовый GUID — как есть. Все коды одним запросом; ключ карты — исходная строка
 * после trim. Неизвестный код — ошибка, чтобы не записать документ «мимо» счёта.
 */
export async function resolveAccountOverrides(
  conn: Connection,
  values: Array<string | undefined>,
): Promise<Map<string, string>> {
  const { refs, codes } = splitAccountRefs(values);
  if (codes.length === 0) return refs;
  const found = await accountsByCode(conn, codes);
  for (const c of codes) {
    const ref = found.get(c);
    if (!ref)
      throw new InputError(
        `Счёт «${c}» не найден в плане счетов «Хозрасчётный». Укажите код точно как в 1С (напр. 90.01.2) или Ref_Key счёта.`,
      );
    refs.set(c, ref);
  }
  return refs;
}

/** Счета учёта, заданные на уровне документа (применяются ко всем строкам). */
interface DocAccounts {
  income?: string | undefined;
  expense?: string | undefined;
}

/**
 * Готовит счета учёта для товарного документа: счёт расчётов (шапка) и функцию
 * счетов строки по номенклатуре. kind различает поступление (Дт 41 Кт 60) и
 * реализацию (Дт 62 Кт 90, Дт 90 Кт 41). Приоритет счетов доходов/расходов:
 * строка → документ → регистр «Счета учёта номенклатуры» → коды по умолчанию.
 */
export async function goodsAccounts(
  conn: Connection,
  orgKey: string,
  lines: GoodsLine[],
  kind: "purchase" | "shipment" | "service",
  docAccounts?: DocAccounts,
  warehouseKey?: string,
): Promise<{ settlement?: string | undefined; lineAccountsFor: LineAccountsFor }> {
  const accMap = await resolveLineAccounts(
    conn,
    orgKey,
    lines.map((l) => l.nomenclatureRef),
    {},
    warehouseKey,
  );
  const overrides =
    kind === "purchase"
      ? new Map<string, string>()
      : await resolveAccountOverrides(conn, [
          docAccounts?.income,
          docAccounts?.expense,
          ...lines.flatMap((l) => [l.incomeAccount, l.expenseAccount]),
        ]);
  const ref = (v: string | undefined): string | undefined => overrides.get(v?.trim() ?? "");
  const needed = new Set<AccountDefault>(
    conn.cfg?.accounting?.strictDefaults ? [] : [kind === "purchase" ? "payable" : "receivable"],
  );
  for (const l of lines) {
    const a = accMap.get(l.nomenclatureRef);
    if (kind !== "service" && !a?.goods) needed.add("goods");
    if (kind === "purchase") {
      if (l.vatRate !== "БезНДС" && !a?.incomingVat) needed.add("incomingVat");
    } else {
      if (!(ref(l.incomeAccount) ?? ref(docAccounts?.income) ?? a?.income)) needed.add("income");
      if (!(ref(l.expenseAccount) ?? ref(docAccounts?.expense) ?? a?.expense)) needed.add("expense");
      if (l.vatRate !== "БезНДС" && !a?.outgoingVat) needed.add("outgoingVat");
    }
  }
  const defaults = await resolveDefaultAccounts(conn, [...needed]);
  return {
    settlement: defaults.get(kind === "purchase" ? "payable" : "receivable"),
    lineAccountsFor: (l) => {
      const a = accMap.get(l.nomenclatureRef);
      const goods = kind === "service" ? {} : { СчетУчета_Key: a?.goods ?? defaults.get("goods") };
      if (kind === "purchase")
        return clean({
          ...goods,
          ...(l.vatRate !== "БезНДС"
            ? { СчетУчетаНДС_Key: a?.incomingVat ?? defaults.get("incomingVat") }
            : {}),
        }) as Record<string, string>;
      return clean({
        ...goods,
        СчетДоходов_Key:
          ref(l.incomeAccount) ?? ref(docAccounts?.income) ?? a?.income ?? defaults.get("income"),
        СчетРасходов_Key:
          ref(l.expenseAccount) ?? ref(docAccounts?.expense) ?? a?.expense ?? defaults.get("expense"),
        ...(l.vatRate !== "БезНДС"
          ? { СчетУчетаНДСПоРеализации_Key: a?.outgoingVat ?? defaults.get("outgoingVat") }
          : {}),
      }) as Record<string, string>;
    },
  };
}

/**
 * Реквизиты шапки, которые в копию не переносим: они принадлежат исходному
 * документу. Number отсутствует намеренно — 1С автонумерует новый документ,
 * только если Number не передан вовсе.
 */
const NOT_COPIED_DOC_FIELDS = [
  "Ref_Key",
  "Number",
  "Posted",
  "DeletionMark",
  "DataVersion",
  "СсылочныйИдентификатор",
] as const;

/**
 * Поля строк ТЧ, которые не копируем: идентификаторы строк связывают строку с
 * исходным документом и его «потомками» — в копии они должны быть своими.
 */
const NOT_COPIED_ROW_FIELDS = ["Ref_Key", "ИдентификаторСтроки", "ИдентификаторРодительскойСтроки"] as const;

/**
 * Готовит прочитанный документ к записи как нового: убирает служебные поля 1С,
 * технические ключи OData (odata.metadata, *@navigationLinkUrl) и идентификаторы
 * строк табличных частей. Остальное переносится как есть — в этом и смысл копии.
 */
export function stripForCopy(entity: Record<string, unknown>): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(entity)) {
    if (key.startsWith("odata.") || key.includes("@")) continue;
    if ((NOT_COPIED_DOC_FIELDS as readonly string[]).includes(key)) continue;
    if (Array.isArray(value)) {
      out[key] = value.map((row) => {
        if (!row || typeof row !== "object") return row;
        const copy: Record<string, unknown> = { ...(row as Record<string, unknown>) };
        for (const f of NOT_COPIED_ROW_FIELDS) delete copy[f];
        return copy;
      });
      continue;
    }
    out[key] = value;
  }
  return out;
}

/** Валюта документа по умолчанию: код 643 (рубль), иначе — единственная в справочнике. */
export async function resolveDefaultCurrency(
  conn: Connection,
  /** true — сбой чтения бросается: иначе он выглядел бы как «рубля нет», и объект создался бы без валюты. */
  strict = false,
): Promise<string | undefined> {
  const set = resolveEntity(CATALOGS.currencies, await conn.available());
  if (!set) return undefined;
  try {
    const byCode = await fetchAll(
      conn.client,
      set,
      { filter: cmp("Code", "eq", odataString("643")), select: ["Ref_Key"] },
      2,
      2,
    );
    if (byCode.rows[0]) return String(byCode.rows[0]["Ref_Key"]);
    const all = await fetchAll(conn.client, set, { select: ["Ref_Key"] }, 2, 2);
    return all.rows.length === 1 ? String((all.rows[0] as ODataEntity)["Ref_Key"]) : undefined;
  } catch (e) {
    if (strict) throw e;
    return undefined;
  }
}
export const confirmField = z
  .boolean()
  .default(false)
  .describe(
    "false (по умолчанию) — только предпросмотр (dry-run), запись НЕ выполняется. " +
      "true — выполнить создание. Сначала всегда показывайте dry-run и получайте согласие пользователя; " +
      "при подтверждении передавайте operationId из результата предпросмотра и те же аргументы. После таймаута " +
      "повторяйте подтверждение с тем же id, не создавая новый предпросмотр.",
  );

/** Убирает undefined-поля, чтобы не слать их в 1С. */
export function clean(obj: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(obj).filter(([, v]) => v !== undefined && v !== ""));
}

const OPERATION_MARKER_RE = /\s*\[op:[0-9a-f-]{36}\]/gi;
const operationMarker = (operationId: string) => `[op:${operationId}]`;

/**
 * Дописывает в «Комментарий» метку операции — по ней write.operation.status находит
 * созданный объект после таймаута. Только для сущностей, у которых есть «Комментарий».
 * Метки чужих операций (напр. из копируемого документа) вырезаются.
 */
export async function withOperationMarker(
  conn: Connection,
  entitySet: string,
  payload: Record<string, unknown>,
): Promise<Record<string, unknown>> {
  const operationId = currentWriteOperationId();
  if (!operationId || !conn.behavior.writeOperationMarker) return payload;
  if (!(await entityHasComment(conn, entitySet))) return payload;
  const prev = typeof payload["Комментарий"] === "string" ? payload["Комментарий"] : "";
  const base = prev.replace(OPERATION_MARKER_RE, "").trim();
  return { ...payload, Комментарий: `${base}${base ? " " : ""}${operationMarker(operationId)}` };
}

export async function entityHasComment(conn: Connection, entitySet: string): Promise<boolean> {
  const meta = (await conn.getMetadata()).entities.get(entitySet);
  return !!meta?.properties.some((p) => p.name === "Комментарий");
}

export const EMPTY_REF = "00000000-0000-0000-0000-000000000000";

export const SETTLE_FIELD = "СчетУчетаРасчетовСКонтрагентом_Key";
export const PAYMENT_ROWS = "РасшифровкаПлатежа";

/** После записи: счёт расчётов пуст — 1С проведёт документ без проводок по расчётам, молча. */
export function emptySettlementWarning(
  created: ODataEntity,
  payload: Record<string, unknown>,
  /** Счёт шапки задан пользователем (corrAccount), а не настройкой договора или строгими умолчаниями. */
  corrAccountGiven = false,
): string | undefined {
  // Без договора расчётов с контрагентом нет (налог, зарплата, прочее списание) — пустой счёт законен.
  const contract = payload["ДоговорКонтрагента_Key"];
  if (typeof contract !== "string" || !contract || contract === EMPTY_REF) return undefined;
  // Операция без расчётов из белого списка со счётом в шапке (corrAccount): строка расчётов не ведёт — проверено
  // проведением прочего списания по договору на рабочей БП 3.0. Счёт шапки из настройки договора — не повод молчать.
  const header = payload[SETTLE_FIELD];
  if (
    corrAccountGiven &&
    NO_SETTLEMENT_KINDS.has(String(payload["ВидОперации"] ?? "")) &&
    typeof header === "string" &&
    header &&
    header !== EMPTY_REF
  )
    return undefined;
  const empty = (v: unknown) => v === EMPTY_REF || v === "";
  const rows = Array.isArray(created[PAYMENT_ROWS]) ? (created[PAYMENT_ROWS] as ODataEntity[]) : [];
  const headerEmpty =
    Object.hasOwn(created, SETTLE_FIELD) && empty(created[SETTLE_FIELD]) && rows.length === 0;
  const rowEmpty = rows.some((r) => Object.hasOwn(r, SETTLE_FIELD) && empty(r[SETTLE_FIELD]));
  const sumEmpty = rows.some(
    (r) =>
      r["ДоговорКонтрагента_Key"] === contract &&
      Object.hasOwn(r, "СуммаВзаиморасчетов") &&
      !r["СуммаВзаиморасчетов"],
  );
  if (!headerEmpty && !rowEmpty && !sumEmpty) return undefined;
  const what = [
    headerEmpty || rowEmpty ? "пуст счёт расчётов с контрагентом" : "",
    sumEmpty ? "не заполнена сумма взаиморасчётов в расшифровке платежа" : "",
  ]
    .filter(Boolean)
    .join(" и ");
  // Подсказка — только к инструменту, который это действительно исправляет (#61): update_entity
  // табличную часть не меняет.
  const how = [
    headerEmpty || rowEmpty ? "счёт расчётов — write.document.apply_bank_settlement_settings" : "",
    sumEmpty ? `сумму взаиморасчётов — ${ALIGN_HINT}` : "",
  ]
    .filter(Boolean)
    .join("; ");
  return (
    `ВНИМАНИЕ: в созданном документе ${what} — при проведении 1С не сформирует проводки по расчётам. ` +
    `Заполните до проведения: ${how}.`
  );
}

/**
 * 1С отвергла значение перечисления («Перечисление 'X' не содержит элемент 'Y'») — дописываем к
 * ошибке допустимые значения из $metadata, чтобы вызывающий мог выбрать верное, а не угадывать.
 */
export async function withEnumValues(conn: Connection, e: unknown): Promise<unknown> {
  if (!(e instanceof ODataError)) return e;
  const m = /Перечисление '([^']+)' не содержит элемент/.exec(e.message);
  if (!m) return e;
  try {
    const xml = await conn.client.getText("$metadata");
    const name = m[1]!.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const body = new RegExp(`<EnumType Name="${name}"[^>]*>([\\s\\S]*?)</EnumType>`).exec(xml)?.[1];
    const values = body ? [...body.matchAll(/Member Name="([^"]+)"/g)].map((x) => x[1]) : [];
    if (!values.length) return e;
    return new ODataError({
      kind: e.kind,
      message: `${e.message} Допустимые значения ${m[1]}: ${values.join(", ")}.`,
      cause: e,
    });
  } catch {
    return e;
  }
}

/**
 * Создание объекта без подстановок конфигурации: метка операции, предпросмотр или POST, ответ. Сборщики, которым
 * договор и счета расчётов Бухгалтерии не нужны (Управление торговлей), вызывают её напрямую.
 */
/** Ответ на повтор подтверждения создания: из журнала, найдено по ссылке после неизвестного исхода, повторный POST. */
export function replayNote(created: ODataEntity): Record<string, unknown> {
  if (created["_operation_replayed"] === true)
    return {
      replayed: true,
      note: "Эта запись уже была создана с данным operationId; повторный POST не выполнялся.",
    };
  if (created["_operation_reconciled"] === true)
    return {
      replayed: true,
      reconciled: true,
      note: "Исход прошлой попытки был неизвестен; объект с назначенной ссылкой найден в 1С — запись дошла. Второго объекта нет.",
      ...(created["DeletionMark"] === true
        ? {
            deletionMark: true,
            warning:
              "Объект в 1С помечен на удаление — его пометили после создания. Новую запись не делайте, пока не решите, нужен ли он.",
          }
        : {}),
    };
  if (created["_operation_retried"] === true)
    return {
      retried: true,
      note: "Исход прошлой попытки был неизвестен, объекта в 1С не было: запись отправлена повторно с той же ссылкой и создана.",
    };
  return {};
}

/** Типы ссылок в «Поле_Type» составного поля; перечисления и примитивы туда не входят. */
const REF_TYPE_RE = /^StandardODATA\.(Catalog|Document|ChartOf[A-Za-z]+|BusinessProcess|Task|ExchangePlan)_/;

/**
 * Название вместо Ref_Key («Ручка» в nomenclatureRef) — отказ уже в предпросмотре: иначе он показывал бы документ,
 * который не записать. Ссылочные поля — по типам схемы, у составного поля — по соседнему «Поле_Type».
 */
async function refuseNotRefs(
  conn: Connection,
  entitySet: string,
  payload: Record<string, unknown>,
): Promise<void> {
  const { entities } = await conn.getMetadata();
  const check = (set: string, row: Record<string, unknown>, where: string) => {
    const types = new Map(entities.get(set)?.properties.map((p) => [p.name, p.type]));
    for (const [field, value] of Object.entries(row)) {
      if (Array.isArray(value)) {
        value.forEach((r: unknown, i) => {
          if (r && typeof r === "object")
            check(`${set}_${field}`, r as Record<string, unknown>, `${field}, строка ${i + 1}: `);
        });
        continue;
      }
      if (typeof value !== "string" || !value || GUID_RE.test(value.trim())) continue;
      if (types.get(field) === "Edm.Guid" || REF_TYPE_RE.test(String(row[`${field}_Type`] ?? "")))
        throw new InputError(
          `${where}${field.replace(/_Key$/, "")} — «${value}», а нужен Ref_Key (GUID); найдите его инструментом ` +
            "чтения (find_counterparty, list_items…). Ничего не записано.",
        );
    }
  };
  check(entitySet, payload, "");
}

export async function createCore(
  conn: Connection,
  entitySet: string,
  payload: Record<string, unknown>,
  confirm: boolean,
  allNotes: string[] = [],
  /** Своя проверка созданного: предупреждение о пустых счетах расчётов — только для Бухгалтерии. */
  check: (
    created: ODataEntity,
    payload: Record<string, unknown>,
  ) => string | undefined = emptySettlementWarning,
) {
  // Ответственный из responsibleRef (обёртка сервера уже проверила пользователя): в поле документа по его схеме.
  const responsible = currentResponsible();
  if (responsible && entitySet.startsWith("Document_")) {
    const props = new Set(
      (await conn.getMetadata()).entities.get(entitySet)?.properties.map((p) => p.name) ?? [],
    );
    const field = RESPONSIBLE_FIELDS.find((f) => props.has(f));
    if (!field)
      throw new InputError(
        `У документа ${entitySet.replace("Document_", "")} нет реквизита «Ответственный» или «Менеджер» (есть только «Автор» — его ставит 1С): responsibleRef не применить. Уберите его. Ничего не записано.`,
      );
    payload = { ...payload, [field]: responsible };
  }
  payload = await withOperationMarker(conn, entitySet, payload);
  await refuseNotRefs(conn, entitySet, payload);
  if (await erpBase(conn)) allNotes.push(ERP_NOTE);
  else if (entitySet.startsWith("Document_") && (await familyOf(conn)) === "unknown")
    allNotes.push(UNKNOWN_BASE_NOTE);
  const extra = allNotes.length ? { notes: allNotes } : {};
  if (!confirm) {
    // Назначенная ссылка будущего объекта (1.1): интеграция сохраняет её до подтверждения и может сама найти объект.
    const ref = await conn.client.prepareCreate(entitySet, payload);
    return ok({
      dryRun: true,
      database: conn.cfg.name,
      writableBase: conn.cfg.writable,
      willCreate: entitySet,
      ...(ref ? { ref } : {}),
      ...(await tryPreviewView(conn, entitySet, payload)),
      payload,
      ...extra,
      note: conn.cfg.writable
        ? "Предпросмотр. Чтобы создать запись, повторите вызов с confirm=true."
        : `Предпросмотр. ВНИМАНИЕ: запись в базу "${conn.cfg.name}" сейчас запрещена — включите ${writableHint(conn.cfg)} (и READ_ONLY=false).`,
    });
  }
  let created: ODataEntity;
  try {
    created = await conn.client.create<ODataEntity>(entitySet, payload);
  } catch (e) {
    throw await withEnumValues(conn, e);
  }
  const warning = check(created, payload);
  if (warning) allNotes.push(warning);
  const createdExtra = allNotes.length ? { notes: allNotes } : {};
  return ok({
    created: true,
    ...replayNote(created),
    database: conn.cfg.name,
    entitySet,
    ref: created["Ref_Key"],
    code: created["Code"],
    description: created["Description"],
    ...createdExtra,
  });
}

export async function hasField(conn: Connection, set: string, field: string): Promise<boolean> {
  return !!(await conn.getMetadata()).entities.get(set)?.properties.some((p) => p.name === field);
}

/** Скалярные поля шапки из fields, опубликованные у объекта, с их типами из $metadata. */
async function scalarFields(
  conn: Connection,
  entitySet: string,
  fields: Record<string, unknown>,
): Promise<Map<string, string>> {
  const types = new Map(
    ((await conn.getMetadata()).entities.get(entitySet)?.properties ?? []).map((p) => [p.name, p.type]),
  );
  return new Map(
    Object.keys(fields)
      .filter((k) => !Array.isArray(fields[k]) && types.has(k))
      .map((k) => [k, types.get(k)!]),
  );
}

/** Читает из 1С текущие значения полей (и *_Type составных ссылок). Бросает при сбое чтения. */
async function readFields(
  conn: Connection,
  entitySet: string,
  guid: string,
  keys: string[],
): Promise<Record<string, unknown>> {
  const props = new Set(
    ((await conn.getMetadata()).entities.get(entitySet)?.properties ?? []).map((p) => p.name),
  );
  const select = [...keys, ...keys.map((k) => `${k.replace(/_Key$/, "")}_Type`).filter((k) => props.has(k))];
  return conn.client.getEntity(`${entitySet}(guid'${guid}')${buildQuery({ select })}`);
}

/**
 * Текущие значения изменяемых полей шапки — для «было → станет» в предпросмотре. Не прочитались —
 * предпросмотр без изменений, а не отказ.
 */
async function currentValues(
  conn: Connection,
  entitySet: string,
  guid: string,
  fields: Record<string, unknown>,
  /** Поля, которые нужны сверх меняемых. */
  also: string[] = [],
): Promise<Record<string, unknown> | undefined> {
  const keys = [...(await scalarFields(conn, entitySet, fields)).keys(), ...also];
  if (keys.length === 0) return undefined;
  return readFields(conn, entitySet, guid, keys).catch(() => undefined);
}

/**
 * Совпадает ли сохранённое значение с отправленным — с учётом того, как 1С возвращает типы:
 * GUID в любом регистре, дата без времени — как полночь, пустая ссылка и строка — как null.
 */
export function sameStoredValue(sent: unknown, stored: unknown, type: string): boolean {
  const empty = (v: unknown) => v === null || v === undefined || v === "" || v === EMPTY_REF;
  if (empty(sent) || empty(stored)) return empty(sent) && empty(stored);
  if (type === "Edm.Guid") return String(sent).toLowerCase() === String(stored).toLowerCase();
  if (type === "Edm.Boolean") return sent === stored;
  if (/^Edm\.(Double|Decimal|Int16|Int32|Int64|Single|Byte)$/.test(type))
    return Math.abs(Number(sent) - Number(stored)) < 1e-9;
  if (type === "Edm.DateTime") {
    // Одни и те же часы в разной записи: «2026-12-01», «…T00:00:00», «…T00:00:00.000», «…T00:00:00Z». Часы
    // сравниваются как есть: сдвиг пояса 1С дала бы другими часами, и сверка его не скроет.
    const d = (v: unknown) => {
      const t = String(v)
        .replace(/(?:\.0+)?(?:Z|[+-]00:00)$/, "")
        .replace(/\.0+$/, "");
      return /^\d{4}-\d{2}-\d{2}$/.test(t) ? `${t}T00:00:00` : t;
    };
    return d(sent) === d(stored);
  }
  return String(sent).trimEnd() === String(stored).trimEnd();
}

/**
 * Расчётные реквизиты банковского документа: договор и счета расчётов/авансов живут и в шапке, и в
 * строках «Расшифровки платежа», а 1С при записи берёт шапку из строк. Общий PATCH шапки даёт
 * частичную правку без согласования со строками и проводками (#60), поэтому он запрещён — и для
 * проведённого, и для непроведённого документа. Поддержанный путь — apply_bank_settlement_settings.
 */
const BANK_SETTLEMENT_FIELDS = /^(ДоговорКонтрагента_Key|СчетУчетаРасчетов[\wА-Яа-яЁё]*_Key)$/;
const BANK_DOCUMENTS = new Set<string>([...WRITE_DOCUMENTS.bankIn, ...WRITE_DOCUMENTS.bankOut]);

function bankSettlementPatchRefusal(entitySet: string, fields: Record<string, unknown>): string | undefined {
  if (!BANK_DOCUMENTS.has(entitySet)) return undefined;
  const blocked = Object.keys(fields).filter((k) => BANK_SETTLEMENT_FIELDS.test(k));
  if (!blocked.length) return undefined;
  return (
    `Изменение не отправлено: ${blocked.join(", ")} банковского документа общим инструментом не меняются — ` +
    "1С берёт их из строк «Расшифровки платежа», и правка шапки была бы частичной. Порядок: если документ " +
    "проведён — отмените проведение (write.document.post_document с post=false); затем договор и счета — " +
    "write.document.apply_bank_settlement_settings (шапка и строка согласованно, с проверкой результата); " +
    "затем проведите отдельным вызовом."
  );
}

/** Общий путь изменения (PATCH): dry-run при confirm=false, иначе применяет. */
/**
 * Управление торговлей 11.5 (копия рабочей базы, 20.11.2026): любое изменение существующей номенклатуры через OData —
 * правку, перемещение в папку, пометку удаления — 1С отвергает ответом 500 «Не удалось записать …» без причины, и у
 * позиции, созданной в 1С, и у созданной коннектором; создание проходит. Причину 1С показывает только в своём
 * интерфейсе. Отказ до записи не ставится: в другой базе изменение может работать.
 */
export async function nomenclatureChangeRefused(
  conn: Connection,
  e: unknown,
  entitySet: string,
): Promise<string | undefined> {
  // Только этот ответ и только в схеме УТ: 502/503/504 и другие 500 (блокировка, сбой) — исход неизвестен или
  // причина другая, их нельзя выдавать за особенность базы (ревью).
  if (
    entitySet !== "Catalog_Номенклатура" ||
    !(e instanceof ODataError) ||
    e.status !== 500 ||
    !e.message.includes("Не удалось записать") ||
    !(await tradeNomenclatureSchema(conn, entitySet))
  )
    return undefined;
  return (
    `1С не записала изменение номенклатуры (${e.message}). Ничего не изменено. В Управлении торговлей так ` +
    "отказывает изменение существующей номенклатуры через OData — любой позиции, не только созданной коннектором; " +
    "причину 1С показывает в своём интерфейсе. Измените позицию в 1С."
  );
}

const changedSince = (now: unknown): string =>
  `Объект изменили после предпросмотра: версия сейчас ${now === undefined ? "не прочиталась" : `«${String(now)}»`}. ` +
  "Сделайте новый предпросмотр и сверьте значения. Ничего не записано.";

export async function patchOrPreview(
  conn: Connection,
  entitySet: string,
  ref: string,
  fields: Record<string, unknown>,
  confirm: boolean,
  notes?: string[],
) {
  const guid = refGuid(ref);
  await refuseNotRefs(conn, entitySet, fields);
  const extra = notes?.length ? { notes } : {};
  // Проверка не зависит от состояния документа — одинаково в предпросмотре и при подтверждении.
  const refusal = bankSettlementPatchRefusal(entitySet, fields);
  if (refusal) return fail(refusal);
  const version = versionCheck();
  const versioned = version ? await hasField(conn, entitySet, "DataVersion") : false;
  if (version?.expected && !versioned)
    throw new InputError(`У ${entitySet} нет DataVersion: уберите expectedDataVersion. Ничего не записано.`);
  if (!confirm) {
    const before = await currentValues(conn, entitySet, guid, fields, versioned ? ["DataVersion"] : []);
    const { DataVersion: dataVersion, ...current } = before ?? {};
    if (version?.expected && dataVersion !== version.expected) return fail(changedSince(dataVersion));
    return ok({
      dryRun: true,
      database: conn.cfg.name,
      willPatch: `${entitySet}(${guid})`,
      ...(typeof dataVersion === "string" ? { dataVersion } : {}),
      ...(await tryPreviewView(conn, entitySet, fields, before ? current : undefined)),
      fields,
      ...extra,
      note: conn.cfg.writable
        ? "Предпросмотр изменения. Чтобы применить, повторите с confirm=true и operationId из этого ответа."
        : `Предпросмотр. ВНИМАНИЕ: запись в базу "${conn.cfg.name}" запрещена — включите ${writableHint(conn.cfg)} (и READ_ONLY=false).`,
    });
  }
  if (version?.expected) {
    const { DataVersion: now } = await readFields(conn, entitySet, guid, ["DataVersion"]);
    if (now !== version.expected) return fail(changedSince(now));
  }
  let updated: ODataEntity;
  try {
    updated = await conn.client.patch<ODataEntity>(`${entitySet}(guid'${guid}')?$format=json`, fields);
  } catch (e) {
    const refusal = await nomenclatureChangeRefused(conn, e, entitySet);
    if (refusal) return fail(refusal);
    throw e;
  }
  // Успех — только по фактически сохранённым значениям (#60): 1С может принять PATCH и при записи
  // объекта перезаполнить часть полей сама.
  const types = await scalarFields(conn, entitySet, fields);
  let stored: Record<string, unknown>;
  try {
    stored = types.size ? await readFields(conn, entitySet, guid, [...types.keys()]) : {};
  } catch (e) {
    return fail(
      `1С приняла изменение, но перечитать объект не удалось (${e instanceof Error ? e.message : String(e)}). ` +
        "Сверьте поля в 1С, прежде чем повторять.",
    );
  }
  const unconfirmed = [...types]
    .filter(([k, t]) => !sameStoredValue(fields[k], stored[k], t))
    .map(([k]) => k);
  if (unconfirmed.length) {
    return fail(
      `1С приняла изменение, но сохранила не всё: не совпали поля ${unconfirmed.join(", ")}` +
        `${unconfirmed.length < types.size ? " (остальные сохранены)" : ""}. ` +
        "Скорее всего, 1С перезаполнила их при записи объекта; повтор того же изменения даст тот же результат.",
    );
  }
  // verified — только когда сверено всё отправленное; табличные части этим путём не сверяются.
  const skipped = Object.keys(fields).filter((k) => !types.has(k));
  return ok({
    updated: true,
    verified: skipped.length === 0,
    database: conn.cfg.name,
    entitySet,
    ref: updated["Ref_Key"] ?? guid,
    description: updated["Description"],
    ...extra,
    ...(skipped.length ? { readbackNote: `Не сверялись (табличные части): ${skipped.join(", ")}.` } : {}),
  });
}

/**
 * Правка строк документа, которую нельзя слепо повторять (добавление/удаление строки:
 * инструмент заново читает документ, и повтор добавил бы ещё одну строку или удалил соседнюю).
 * Подтверждение идёт через журнал операций; для сверки после таймаута в журнал пишется число
 * строк до записи и ожидаемое после.
 */
export async function patchLinesOrPreview(
  conn: Connection,
  entitySet: string,
  ref: string,
  fields: Record<string, unknown>,
  confirm: boolean,
  check: { section: string; before: number; expected: number },
) {
  const guid = ref.replace(/[{}']/g, "");
  const key = { ref: guid };
  if (!confirm) {
    await conn.client.prepareCreate(entitySet, key, { withRefKey: false });
    return patchOrPreview(conn, entitySet, ref, fields, false);
  }
  const updated = await conn.client.patchOnce<ODataEntity>(
    `${entitySet}(guid'${guid}')?$format=json`,
    fields,
    entitySet,
    key,
    { kind: "lineCount", ref: guid, ...check },
  );
  return ok({
    updated: true,
    ...(updated["_operation_replayed"] === true
      ? {
          replayed: true,
          note: "Эта правка уже была применена с данным operationId; повторный PATCH не выполнялся.",
        }
      : {}),
    database: conn.cfg.name,
    entitySet,
    ref: updated["Ref_Key"] ?? guid,
    description: updated["Description"],
  });
}

/** Запрос ушёл, а ответа нет или он непонятен: 1С могла выполнить запись, «не записано» было бы догадкой. */
export const outcomeUnknown = (e: unknown): boolean =>
  !(e instanceof ODataError) || ["timeout", "network", "parse", "server", "unknown"].includes(e.kind);

/**
 * Второй шаг операции (основной счёт, штрихкод, регистрация) не удался, первый записан. Инструмент с таким шагом
 * помечен secondStep (traits.ts): повтор подтверждения идёт через него и доделывает недостающее. Без этого текста агент
 * сделал бы новый предпросмотр и второй объект.
 */
export function unfinished(done: string, left: string, cause: unknown): never {
  throw new ODataError({
    kind: cause instanceof ODataError ? cause.kind : "unknown",
    message:
      `Записано: ${done}. ${outcomeUnknown(cause) ? "Не подтверждено" : "Не записано"}: ${left} — ` +
      `${cause instanceof Error ? cause.message : String(cause)}. Повторите подтверждение с тем же operationId и ` +
      "аргументами: записанное не задвоится, остальное допишется. Новый предпросмотр не делайте.",
  });
}
