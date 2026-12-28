import type { Connection } from "../context.js";
import { InputError } from "../errors.js";
import type { EntityMeta, MetaProperty } from "../types/odata.js";
import { classify } from "./metadata.js";
import { fetchAll } from "./pagination.js";
import { requirePublished } from "./publication.js";
import { and, cmp, contains, odataGuid, odataString } from "./query.js";

/**
 * Строки любого опубликованного регистра 1С — для вопросов, которых не покрывают профильные инструменты. Только
 * чтение и только то, что названо: поля обязательны, а отбор, который к регистру неприменим, — отказ, а не пропуск
 * (молча пропущенный отбор по организации вернул бы строки всех организаций).
 */

export const FILTER_OPERATORS = ["eq", "ne", "gt", "ge", "lt", "le", "contains"] as const;
export type FilterOperator = (typeof FILTER_OPERATORS)[number];

export interface RegisterFilter {
  field: string;
  op: FilterOperator;
  value: string | number | boolean;
  /** Тип ссылки для составного поля: «Catalog_Контрагенты». */
  type?: string | undefined;
}

export interface RegisterRequest {
  register: string;
  select: string[];
  filters?: RegisterFilter[] | undefined;
  orgRef?: string | undefined;
  from?: string | undefined;
  to?: string | undefined;
  orderBy?: string | undefined;
  descending?: boolean | undefined;
}

export interface RegisterRows {
  /** Набор, который прочитан на самом деле: у регистра с регистратором это таблица записей «…_RecordType». */
  register: string;
  rows: Array<Record<string, unknown>>;
  /** Строк больше предела: прочитана часть. */
  capped: boolean;
  limit: number;
}

const REGISTER_CLASSES = new Set([
  "accumulationRegister",
  "accountingRegister",
  "informationRegister",
  "calculationRegister",
]);
const RECORDS = "_RecordType";
/**
 * Поля с паролями, токенами и ключами доступа (НСПК) не читаются: модели они не нужны, а ответ уходит в её контекст.
 * «Секретарь» — должность, а не секрет; «КлючСвязи» и «КлючСтроки» — обычные поля, поэтому слово «ключ» не запрещено.
 */
export const SECRET_FIELD = /парол|password|секрет(?!ар)|secret(?!ar)|токен|token|ключ.*нспк/i;
const DAY = /^\d{4}-\d{2}-\d{2}$/;
const DATE_TIME = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$/;
const GUID = /^\{?[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\}?$/i;

function notARegister(name: string): InputError {
  const instead = name.startsWith("Catalog_")
    ? "справочники читает read.schema.read_catalog, а контрагентов, товары и склады — свои инструменты (find_counterparty, list_items, list_warehouses)"
    : name.startsWith("Document_")
      ? "документы читают read.document.search_documents и read.document.get_document"
      : "список регистров — read.schema.list_entities с class=informationRegister, accumulationRegister или accountingRegister";
  return new InputError(`«${name}» — не регистр: этот инструмент читает только регистры. Здесь: ${instead}.`);
}

/** Плоская таблица регистра по схеме: «…_RecordType», если она есть, иначе сам независимый регистр. */
async function flatRegister(conn: Connection, requested: string): Promise<EntityMeta> {
  const base = requested.endsWith(RECORDS) ? requested.slice(0, -RECORDS.length) : requested;
  if (!REGISTER_CLASSES.has(classify(base).class) || /[/(?]/.test(requested)) throw notARegister(requested);
  const records = async () => {
    const found = (await conn.getMetadata()).entities.get(base + RECORDS);
    return found?.properties.length ? found : undefined;
  };
  const flat = await records();
  if (flat) return flat;
  // Имя задал пользователь: перед отказом схема перечитывается — регистр могли только что опубликовать.
  await requirePublished(conn, base, "Регистр");
  const added = await records();
  if (added) return added;
  const meta = await conn.getMetadata();
  const own = meta.entities.get(base)!;
  if (own.properties.some((p) => p.name === "RecordSet"))
    throw new InputError(
      `У регистра «${base}» нет таблицы записей «${base}${RECORDS}» в OData: строки вложены в набор записей, ` +
        "и отобрать по ним нельзя.",
    );
  return own;
}

const readable = (p: MetaProperty): boolean =>
  !p.type.startsWith("Collection(") && p.type !== "Edm.Binary" && p.type !== "Edm.Stream";

function field(entity: EntityMeta, name: string, where: string): MetaProperty {
  const found = entity.properties.find((p) => p.name === name);
  if (!found)
    throw new InputError(
      `${where}: у «${entity.entitySet}» нет поля «${name}». Поля — read.schema.describe_entity.`,
    );
  if (!readable(found) || name.endsWith("_Base64Data"))
    throw new InputError(`${where}: поле «${name}» — вложенные или двоичные данные, их здесь не читают.`);
  if (SECRET_FIELD.test(name))
    throw new InputError(`${where}: поле «${name}» похоже на пароль или токен, такие поля не читаются.`);
  return found;
}

function condition(entity: EntityMeta, f: RegisterFilter, published: ReadonlySet<string>): string {
  const meta = field(entity, f.field, "filters");
  const composite = entity.properties.some((p) => p.name === `${f.field}_Type`);
  const bad = (expected: string) =>
    new InputError(`filters: поле «${f.field}» (${meta.type}) — ${expected}.`);
  const onlyEquality = () => {
    if (f.op !== "eq" && f.op !== "ne") throw bad("для ссылки только eq и ne");
  };
  if (f.op === "contains") {
    if (meta.type !== "Edm.String" || composite || typeof f.value !== "string")
      throw bad("contains — только для обычной строки");
    return contains(f.field, f.value);
  }
  if (meta.type === "Edm.Guid") {
    onlyEquality();
    if (typeof f.value !== "string" || !GUID.test(f.value)) throw bad("значение — Ref_Key (GUID)");
    return cmp(f.field, f.op, odataGuid(f.value));
  }
  if (meta.type === "Edm.DateTime") {
    if (typeof f.value !== "string" || !(DAY.test(f.value) || DATE_TIME.test(f.value)))
      throw bad("значение — дата «2026-03-31» или «2026-03-31T00:00:00»");
    // Дата без времени — весь этот день: у записей регистратора есть время, и равенство полуночи их теряет.
    if (DAY.test(f.value) && (f.op === "eq" || f.op === "ne")) {
      const from = cmp(f.field, f.op === "eq" ? "ge" : "lt", `datetime'${f.value}T00:00:00'`);
      const to = cmp(f.field, f.op === "eq" ? "le" : "gt", `datetime'${f.value}T23:59:59'`);
      return `(${from} ${f.op === "eq" ? "and" : "or"} ${to})`;
    }
    const time = f.op === "le" || f.op === "gt" ? "T23:59:59" : "T00:00:00";
    return cmp(f.field, f.op, `datetime'${DAY.test(f.value) ? f.value + time : f.value}'`);
  }
  if (meta.type === "Edm.Boolean") {
    if (typeof f.value !== "boolean" || (f.op !== "eq" && f.op !== "ne"))
      throw bad("true или false, eq и ne");
    return cmp(f.field, f.op, String(f.value));
  }
  if (meta.type === "Edm.String") {
    if (typeof f.value !== "string") throw bad("значение — строка");
    if (composite && GUID.test(f.value)) {
      // Составное поле 1С сравнивает со ссылкой только через cast: с голым guid'…' отвечает ошибкой 500.
      onlyEquality();
      if (!f.type || !published.has(f.type) || !/^[A-Za-z]+_[А-Яа-яЁёA-Za-z0-9_]+$/.test(f.type))
        throw bad("составная ссылка: укажите в type опубликованный тип, напр. «Catalog_Контрагенты»");
      return cmp(f.field, f.op, `cast(${odataGuid(f.value)}, '${f.type}')`);
    }
    return cmp(f.field, f.op, odataString(f.value));
  }
  if (typeof f.value !== "number" || !Number.isFinite(f.value)) throw bad("значение — число");
  return cmp(f.field, f.op, String(f.value));
}

/** Целые 1С отдаёт строкой («12»): как текст «9» встало бы выше «12». */
const INTEGER = new Set(["Edm.Int64", "Edm.Int32", "Edm.Int16", "Edm.Byte", "Edm.SByte"]);

function compare(a: unknown, b: unknown, integer: boolean): number {
  if (typeof a === "number" && typeof b === "number") return a - b;
  if (integer) {
    const int = (v: unknown) =>
      typeof v === "number" || (typeof v === "string" && /^-?\d+$/.test(v)) ? BigInt(v) : undefined;
    const x = int(a);
    const y = int(b);
    if (x !== undefined && y !== undefined) return x < y ? -1 : x > y ? 1 : 0;
  }
  return String(a ?? "").localeCompare(String(b ?? ""), "ru");
}

export async function readRegisterRows(conn: Connection, request: RegisterRequest): Promise<RegisterRows> {
  const entity = await flatRegister(conn, request.register);
  const published = await conn.available();
  const has = (name: string) => entity.properties.some((p) => p.name === name);
  const select = [...new Set(request.select)];
  for (const name of select) field(entity, name, "select");
  if (request.orderBy) {
    field(entity, request.orderBy, "orderBy");
    if (!select.includes(request.orderBy)) select.push(request.orderBy);
  }

  const conditions = (request.filters ?? []).map((f) => condition(entity, f, published));
  if (request.orgRef !== undefined) {
    if (!has("Организация_Key"))
      throw new InputError(
        `organization: в «${entity.entitySet}» нет поля «Организация_Key». Уберите organization ` +
          "или отберите по другому полю в filters.",
      );
    conditions.push(cmp("Организация_Key", "eq", odataGuid(request.orgRef)));
  }
  if (request.from !== undefined || request.to !== undefined) {
    if (!has("Period"))
      throw new InputError(
        `from и to: в «${entity.entitySet}» нет поля «Period». Отберите по своему полю даты в filters.`,
      );
    if (request.from) conditions.push(cmp("Period", "ge", `datetime'${request.from}T00:00:00'`));
    if (request.to) conditions.push(cmp("Period", "le", `datetime'${request.to}T23:59:59'`));
  }

  const found = await readRows(conn, entity, select, conditions, request);
  return { register: entity.entitySet, ...found };
}

/** Строки объекта одним запросом, в постоянном порядке; поля и условия уже проверены. */
async function readRows(
  conn: Connection,
  entity: EntityMeta,
  select: readonly string[],
  conditions: readonly string[],
  request: { orderBy?: string | undefined; descending?: boolean | undefined },
): Promise<Omit<RegisterRows, "register">> {
  // Один запрос: $skip на регистрах теряет строки (pagination.ts), а предел — размер одного ответа 1С. Строка сверх
  // предела отличает «ровно столько» от «больше».
  const limit = conn.behavior.maxRows;
  const direction = request.descending ? "desc" : "asc";
  const { rows } = await fetchAll(
    conn.client,
    entity.entitySet,
    {
      select: [...select],
      filter: and(...conditions) || undefined,
      orderby: request.orderBy ? `${request.orderBy} ${direction}` : undefined,
    },
    limit + 1,
    limit + 1,
  );
  const capped = rows.length > limit;
  const own = rows.slice(0, limit).map((r) => Object.fromEntries(select.map((name) => [name, r[name]])));
  // Порядок, в котором 1С отдаёт равные строки, не обещан: задаём свой, чтобы страницы не перемешивались.
  const key = (r: Record<string, unknown>) => JSON.stringify(select.map((name) => r[name]));
  const sign = request.descending ? -1 : 1;
  const order = request.orderBy;
  const integer = INTEGER.has(entity.properties.find((p) => p.name === order)?.type ?? "");
  own.sort(
    (a, b) => (order ? sign * compare(a[order], b[order], integer) : 0) || key(a).localeCompare(key(b), "ru"),
  );
  return { rows: own, capped, limit };
}

export interface CatalogRequest {
  catalog: string;
  select: string[];
  filters?: RegisterFilter[] | undefined;
  /** true — вместе с помеченными на удаление. */
  includeDeleted?: boolean | undefined;
  orderBy?: string | undefined;
  descending?: boolean | undefined;
}

/**
 * Элементы любого опубликованного справочника — теми же правилами, что строки регистра: поля названы явно, двоичные
 * данные и поля с паролями не читаются. Помеченные на удаление не показываются, пока их не попросят.
 */
export async function readCatalogRows(
  conn: Connection,
  request: CatalogRequest,
): Promise<Omit<RegisterRows, "register"> & { catalog: string; deletedHidden: boolean }> {
  const name = request.catalog;
  if (classify(name).class !== "catalog" || /[/(?]/.test(name))
    throw new InputError(
      `«${name}» — не справочник: этот инструмент читает только справочники (Catalog_…). Регистры — ` +
        "read.schema.read_register, документы — read.document.search_documents и get_document, список объектов — " +
        "read.schema.list_entities.",
    );
  await requirePublished(conn, name, "Справочник");
  const entity = (await conn.getMetadata()).entities.get(name);
  if (
    !entity?.properties.some((p) => p.name === "Ref_Key") ||
    entity.properties.some((p) => p.name === "LineNumber")
  )
    throw new InputError(`«${name}» — табличная часть, а не справочник: её отдельно не читают.`);
  const published = await conn.available();
  const select = [...new Set(request.select)];
  for (const f of select) field(entity, f, "select");
  if (request.orderBy) {
    field(entity, request.orderBy, "orderBy");
    if (!select.includes(request.orderBy)) select.push(request.orderBy);
  }
  const filters = request.filters ?? [];
  const conditions = filters.map((f) => condition(entity, f, published));
  const deletedHidden =
    !request.includeDeleted &&
    entity.properties.some((p) => p.name === "DeletionMark") &&
    !filters.some((f) => f.field === "DeletionMark");
  if (deletedHidden) conditions.push("DeletionMark eq false");
  return { catalog: name, deletedHidden, ...(await readRows(conn, entity, select, conditions, request)) };
}
