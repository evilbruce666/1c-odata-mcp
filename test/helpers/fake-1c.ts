import { vi } from "vitest";
import { parseConfig } from "../../src/config/env.js";
import { ServerContext, type Connection } from "../../src/context.js";
import {
  BP30_METADATA_XML,
  bp30Enums,
  bp30Metadata,
  SNAPSHOT_REF,
  UT11_METADATA_XML,
  ut11Metadata,
  RTL30_METADATA_XML,
  rtl30Metadata,
  KA26_METADATA_XML,
  ka26Metadata,
} from "./metadata-snapshot.js";
import type { MetadataMap } from "../../src/types/odata.js";

/**
 * «Поддельная 1С» на снимке схемы БП 3.0: подменяет fetch и отвечает как OData 1С. Коннектор
 * работает целиком (загрузка $metadata, клиент, классификация ошибок), а подделка проверяет каждый
 * запрос так же строго, как настоящая база: объект существует, поля $select / $filter / $orderby
 * есть, в теле записи (и в строках табличных частей) только опубликованные поля, функция регистра и
 * её параметры объявлены в $metadata, вид операции — значение перечисления. Нарушение — ответ 400 с текстом, как у 1С, и запись в `violations`.
 * Данные синтетические: по одной строке каждого объекта со значениями по типам полей.
 */

export const FAKE_BASE_URL = "https://fake-1c.invalid/odata/standard.odata/";

export interface FakeRequest {
  method: string;
  resource: string;
}

export interface Fake1C {
  ctx: ServerContext;
  conn: Connection;
  requests: FakeRequest[];
  violations: string[];
}

/** Функции регистров из снимка (Balance, Turnovers, SliceLast…): «регистр/имя» → параметры и тип результата. */
interface FakeFunction {
  params: Set<string>;
  returns: string;
}
/** Схема, по которой отвечает подделка: БП 3.0 (по умолчанию), УТ 11, Розница 3.0 (семейство УНФ) или КА 2.6. */
export type FakeSchema = "bp30" | "ut11" | "rtl30" | "ka26";
const SCHEMAS: Record<FakeSchema, { xml: string; metadata: () => MetadataMap }> = {
  bp30: { xml: BP30_METADATA_XML, metadata: bp30Metadata },
  ut11: { xml: UT11_METADATA_XML, metadata: ut11Metadata },
  rtl30: { xml: RTL30_METADATA_XML, metadata: rtl30Metadata },
  ka26: { xml: KA26_METADATA_XML, metadata: ka26Metadata },
};

const functionCaches = new Map<FakeSchema, Map<string, FakeFunction>>();
function functions(schema: FakeSchema): Map<string, FakeFunction> {
  const known = functionCaches.get(schema);
  if (known) return known;
  const functionCache = new Map<string, FakeFunction>();
  functionCaches.set(schema, functionCache);
  for (const m of SCHEMAS[schema].xml.matchAll(/<FunctionImport Name="([^"]+)"[\s\S]*?<\/FunctionImport>/g)) {
    const params = [...m[0].matchAll(/<Parameter Name="([^"]+)"\s+Type="([^"]+)"/g)];
    const binding = params.find((p) => p[1] === "bindingParameter")?.[2]?.replace(/^StandardODATA\./, "");
    const returns = /ReturnType="(?:Collection\()?StandardODATA\.([^")]+)/.exec(m[0])?.[1];
    if (binding && returns)
      functionCache.set(`${binding}/${m[1]}`, {
        params: new Set(params.map((p) => p[1]!).filter((n) => n !== "bindingParameter")),
        returns,
      });
  }
  return functionCache;
}

/** Слова языка запросов OData, которые не являются полями. */
const KEYWORDS = new Set(
  (
    "eq ne gt ge lt le and or not true false null guid datetime datetimeoffset time binary " +
    "substringof startswith endswith cast isof year month day hour minute second tolower toupper " +
    "length indexof trim concat replace substring round floor ceiling add sub mul div mod asc desc " +
    "X M L Edm StandardODATA"
  ).split(" "),
);

const complexCaches = new Map<FakeSchema, Map<string, Map<string, string>>>();
function complexTypes(schema: FakeSchema): Map<string, Map<string, string>> {
  const known = complexCaches.get(schema);
  if (known) return known;
  const complexCache = new Map<string, Map<string, string>>();
  complexCaches.set(schema, complexCache);
  for (const m of SCHEMAS[schema].xml.matchAll(/<ComplexType Name="([^"]+)"[\s\S]*?<\/ComplexType>/g))
    complexCache.set(
      m[1]!,
      new Map([...m[0].matchAll(/<Property Name="([^"]+)"\s+Type="([^"]+)"/g)].map((p) => [p[1]!, p[2]!])),
    );
  return complexCache;
}

const associationCaches = new Map<FakeSchema, Map<string, string>>();
/** Куда ведёт ссылочное поле: «Регистр_RecordType_Поле» → набор («Catalog_…»), по Association схемы. */
function associations(schema: FakeSchema): Map<string, string> {
  const known = associationCaches.get(schema);
  if (known) return known;
  const map = new Map<string, string>();
  associationCaches.set(schema, map);
  for (const m of SCHEMAS[schema].xml.matchAll(/<Association Name="([^"]+)"[\s\S]*?<\/Association>/g)) {
    const end = /<End Role="End"\s+Type="StandardODATA\.([^"]+)"/.exec(m[0])?.[1];
    if (end) map.set(m[1]!, end);
  }
  return map;
}

function entityFields(set: string, schema: FakeSchema = "bp30"): Map<string, string> | undefined {
  const meta = SCHEMAS[schema].metadata().entities.get(set);
  if (!meta) return undefined;
  return new Map([
    ...meta.properties.map((p) => [p.name, p.type] as const),
    ...meta.navigations.map((n) => [n.name, "navigation"] as const),
  ]);
}

const operationKinds = (): Set<string> =>
  new Set([...bp30Enums()].filter(([n]) => n.startsWith("ВидыОпераций")).flatMap(([, v]) => [...v]));

/**
 * Вид операции документа по перечислению «ВидыОпераций<Документ>» снимка (Розница: у каждого документа своё) —
 * строже общего множества БП. undefined — у документа своего перечисления в снимке нет.
 */
const docKindCache = new Map<string, Set<string> | null>();
const ENUM_OF: Record<string, string> = {
  Document_ВзаимозачетЗадолженности: "ВидыОперацийВзаимозачетаЗадолженности",
};
function documentKinds(schema: FakeSchema, base: string): Set<string> | undefined {
  const key = `${schema}:${base}`;
  if (!docKindCache.has(key)) {
    // Имя перечисления не всегда повторяет имя документа (УТ: «ВзаимозачетЗадолженности» → «…Взаимозачета…»).
    const name = ENUM_OF[base] ?? `ВидыОпераций${base.replace(/^Document_/, "")}`;
    const m = new RegExp(`<EnumType Name="${name}"[\\s\\S]*?<\\/EnumType>`).exec(SCHEMAS[schema].xml);
    docKindCache.set(
      key,
      m ? new Set([...m[0].matchAll(/<Member Name="([^"]+)"/g)].map((x) => x[1]!)) : null,
    );
  }
  return docKindCache.get(key) ?? undefined;
}

/** Синтетическое значение по типу Edm (ключи — тот же GUID, чтобы проверки «тот ли объект» проходили). */
const EMPTY_GUID = "00000000-0000-0000-0000-000000000000";

function syntheticValue(name: string, type: string): unknown {
  if (type.startsWith("Collection(")) return [];
  if (name === "Parent_Key") return EMPTY_GUID; // объекты в корне: иерархия без циклов
  switch (type) {
    case "Edm.Guid":
      return SNAPSHOT_REF;
    case "Edm.Boolean":
      return false;
    case "Edm.DateTime":
      return "2026-09-01T00:00:00";
    case "Edm.Double":
    case "Edm.Decimal":
    case "Edm.Int16":
    case "Edm.Int32":
      return 0;
    case "Edm.Int64":
      return "0"; // OData v3: 1С отдаёт Int64 строкой («КратностьВзаиморасчетов»: "1")
    default:
      return OVERRIDES[name] ?? (name === "Description" ? "Synthetic" : "");
  }
}

const OVERRIDES: Record<string, unknown> = {
  Контрагент: SNAPSHOT_REF,
  Контрагент_Type: "StandardODATA.Catalog_Контрагенты",
  Owner_Type: "StandardODATA.Catalog_Контрагенты",
  ВидДоговора: "СПокупателем",
  Code: "643",
  Number: "0000-000001",
  DataVersion: "AAAAAAAAAAA=",
  ВидОперации: "ОплатаПокупателя",
};

/** Коды плана счетов, которые ищут инструменты (по одному синтетическому счёту на код). */
const ACCOUNT_CODES = [
  "41.01",
  "43",
  "10.01",
  "50.01",
  "51",
  "52",
  "55",
  "57.03",
  "60.01",
  "60.02",
  "62.01",
  "62.02",
  "76.09",
  "90.01.1",
  "90.02.1",
  "90.03",
  "90.09",
  "91.01",
  "91.02",
  "94",
  "26",
  "44.01",
  "68.02",
  "19.03",
];

/**
 * Связанные объекты (FakeOptions.linked): у каждого объекта своя ссылка, а всё вместе — две независимые «семьи».
 * Договор №1 принадлежит контрагенту №1 и организации №1, договор №2 — второй паре. Без этого режима ссылка у всех
 * одна, владелец совпадает всегда, и чужой договор или счёт в подделке невозможен.
 */
export type Family = 1 | 2;
const hash8 = (text: string): string => {
  let h = 0x811c9dc5;
  for (const c of text) h = Math.imul(h ^ c.codePointAt(0)!, 0x01000193) >>> 0;
  return h.toString(16).padStart(8, "0");
};
/** Ссылка объекта набора set из семьи n. Счёт своей организации — set «Catalog_БанковскиеСчета@Организации». */
export const linkedRef = (set: string, n: Family = 1): string =>
  `${hash8(set)}-aaaa-4aaa-8aaa-00000000000${n}`;
const LINKED_RE = /[0-9a-f]{8}-aaaa-4aaa-8aaa-00000000000([12])/gi;
const familyOf = (text: string): Family[] => [
  ...new Set([...text.matchAll(LINKED_RE)].map((m) => Number(m[1]) as Family)),
];
export const ORG_ACCOUNT = "Catalog_БанковскиеСчета@Организации";

const GOODS_SECTIONS = new Set(["Товары", "Услуги"]);

function linkRow(row: Record<string, unknown>, set: string, schema: FakeSchema, n: Family): typeof row {
  for (const [name, value] of Object.entries(row)) {
    if (Array.isArray(value)) {
      for (const r of value as (typeof row)[]) linkRow(r, `${set}_${name}`, schema, n);
      if (name !== "Ref_Key") continue;
    }
    const type = String(row[`${name}_Type`] ?? "").replace(/^StandardODATA\./, "");
    if (value !== SNAPSHOT_REF && !(value === "" && type)) continue;
    const target =
      name === "Ref_Key" ? set : type || associations(schema).get(`${set}_${name.replace(/_Key$/, "")}`);
    row[name] = linkedRef(target ?? `${set}.${name}`, n);
  }
  return row;
}

function syntheticRow(
  fields: Map<string, string>,
  set: string,
  schema: FakeSchema = "bp30",
): Record<string, unknown> {
  const row: Record<string, unknown> = {};
  for (const [name, type] of fields) {
    if (type === "navigation") continue;
    if (type.startsWith("Collection(")) {
      const section = entityFields(`${set}_${name}`, schema);
      const r = section ? syntheticRow(section, `${set}_${name}`, schema) : undefined;
      // Товары и услуги — две строки (есть что удалить), прочие табличные части — одна.
      const lines = GOODS_SECTIONS.has(name) ? ["1", "2"] : ["1"];
      row[name] = r ? lines.map((LineNumber) => ({ ...r, LineNumber })) : [];
    } else row[name] = syntheticValue(name, type);
  }
  return row;
}

/**
 * Как 1С: в ответе только поля из $select (у составного — вместе с «Поле_Type») и раскрытые связи. Раньше приходили все,
 * и код, который читает не запрошенное поле, тесты проходил.
 */
function selected(url: string, response: Response): Response {
  const params = new URL(url).searchParams;
  const names = (params.get("$select") ?? "").split(",").map((n) => n.trim().split("/")[0]!);
  if (!response.ok || !names[0]) return response;
  const wanted = new Set([...names, ...(params.get("$expand") ?? "").split(",").filter(Boolean)]);
  const pick = (row: Record<string, unknown>) =>
    Object.fromEntries(
      Object.entries(row).filter(
        ([k]) => wanted.has(k) || wanted.has(k.replace(/_Type$/, "")) || k.includes("odata."),
      ),
    );
  const body = bodies.get(response) as Record<string, unknown>;
  const { value } = body;
  return json(200, Array.isArray(value) ? { ...body, value: value.map(pick) } : pick(body));
}

/** Тело ответа до превращения в текст: отбор полей не разбирает JSON заново. */
const bodies = new WeakMap<Response, unknown>();
function json(status: number, body: unknown): Response {
  const response = new Response(body === undefined ? "" : JSON.stringify(body), {
    status,
    headers: { "Content-Type": "application/json" },
  });
  bodies.set(response, body);
  return response;
}

const odataError = (status: number, text: string) =>
  json(status, { "odata.error": { code: "-1", message: { lang: "ru", value: text } } });

/** Имена полей в выражении $filter / $orderby (без строк, литералов и ключевых слов). */
function identifiers(expr: string): string[] {
  const noStrings = expr.replace(/'(?:[^']|'')*'/g, " ");
  return [...noStrings.matchAll(/[A-Za-zА-Яа-яЁё_][\wА-Яа-яЁё]*(?:\/[\wА-Яа-яЁё]+)*/g)]
    .map((m) => m[0]!)
    .filter((w) => !KEYWORDS.has(w) && !/^\d/.test(w));
}

/** Запрос, на который тест может ответить своими строками (после всех проверок схемы). */
export interface FakeQuery {
  /** Объект: «AccumulationRegister_ТоварыНаСкладах», «Catalog_Склады». */
  base: string;
  /** Функция виртуальной таблицы: «Balance», «Turnovers». */
  fn?: string;
  /** Параметры функции, значения без кавычек: { Period: "datetime'…'", Condition: "Склад_Key eq guid'…'" }. */
  args: Record<string, string>;
  params: URLSearchParams;
}

/** Объект по этой ссылке — группа (IsFolder): синтетика отдаёт обычные элементы. */
export const FAKE_FOLDER_REF = "ffffffff-0000-4000-8000-000000000001";

export interface FakeOptions {
  schema?: FakeSchema;
  /** Свои строки коллекции; undefined — синтетическая строка, как без опции. */
  data?: (q: FakeQuery) => Record<string, unknown>[] | undefined;
  /** Объекты, не включённые в «Состав OData»: нет в $metadata, запрос к ним — 404. */
  hidden?: readonly string[];
  /** У каждого объекта своя ссылка, две независимые семьи (linkedRef). */
  linked?: boolean;
}

/** Параметры функции «Имя=значение,…»: запятая и скобка внутри кавычек — часть значения, '' — кавычка. */
function functionArgs(text: string): Record<string, string> {
  const args: Record<string, string> = {};
  for (const m of text.matchAll(/([\wА-Яа-яЁё]+)=('(?:[^']|'')*'|[^,]*)/g)) {
    const raw = m[2]!;
    args[m[1]!] = raw.startsWith("'") ? raw.slice(1, -1).replace(/''/g, "'") : raw;
  }
  return args;
}

export function fake1C(env: Record<string, string> = {}, options: FakeOptions = {}): Fake1C {
  const schema = options.schema ?? "bp30";
  const hidden = new Set(options.hidden ?? []);
  const hide = (xml: string) =>
    hidden.size
      ? xml.replace(/<EntitySet Name="([^"]+)"[^>]*\/>/g, (m, name: string) => (hidden.has(name) ? "" : m))
      : xml;
  const requests: FakeRequest[] = [];
  const violations: string[] = [];
  const kinds = operationKinds();
  /** Признак и версия проведённых в этом прогоне документов, по пути «Набор(guid'…')». */
  const postedState = new Map<string, { Posted: boolean; DataVersion: string }>();
  /** Поля шапки, изменённые PATCH в этом прогоне, по тому же пути. */
  const storedState = new Map<string, Record<string, unknown>>();

  const handle = (url: string, method: string, body: unknown): Response => {
    const raw = url.startsWith(FAKE_BASE_URL) ? url.slice(FAKE_BASE_URL.length) : url;
    const [pathPart = "", query = ""] = raw.split("?");
    const path = decodeURIComponent(pathPart);
    const params = new URLSearchParams(query);
    if (path === "$metadata")
      return new Response(hide(SCHEMAS[schema].xml), {
        status: 200,
        headers: { "Content-Type": "application/xml" },
      });

    const base = /^[^(/]+/.exec(path)?.[0] ?? path;
    requests.push({ method, resource: base });
    if (process.env.FAKE_1C_TRACE)
      process.stderr.write(`[fake-1c] ${method} ${path}?${decodeURIComponent(query)}\n`);
    const fields = hidden.has(base) ? undefined : entityFields(base, schema);
    if (!fields) return odataError(404, `Сущность '${base}' не найдена`);

    // Виртуальная таблица регистра: поля — из её типа; действие документа — без полей.
    const tail = path.slice(base.length).replace(/^\([^)]*\)/, "");
    // Скобка внутри кавычек (Condition='(a or b)') — часть значения, а не конец параметров.
    const call = /^\/([\wА-Яа-яЁё]+)(?:\(((?:'(?:[^']|'')*'|[^)'])*)\))?/.exec(tail);
    const fn = call?.[1];
    const declared = fn ? functions(schema).get(`${base}/${fn}`) : undefined;
    const bad = (where: string, name: string) => {
      violations.push(`${method} ${base}${fn ? `/${fn}` : ""}: ${where} — нет поля «${name}»`);
      return odataError(400, `Неизвестное поле '${name}' (${where})`);
    };
    if (fn && !declared && !["Post", "Unpost"].includes(fn) && !fields.has(fn)) {
      violations.push(`${method} ${base}/${fn}: функция не объявлена в $metadata`);
      return odataError(400, `Неизвестное действие или поле '${fn}' у '${base}'`);
    }
    // Параметры функции — только объявленные (Period, StartPeriod, Condition…).
    if (declared)
      for (const p of (call?.[2] ?? "").replace(/'(?:[^']|'')*'/g, "''").matchAll(/([\wА-Яа-яЁё]+)=/g))
        if (!declared.params.has(p[1]!)) return bad(`параметр ${fn}()`, p[1]!);
    const virtual = declared
      ? (complexTypes(schema).get(declared.returns) ?? entityFields(declared.returns, schema))
      : undefined;
    const scope = virtual ?? fields;
    // $expand ссылки: у результата есть поле «Имя_Key», а объект — по связи из записи регистра или объекта.
    const expanded = new Map<string, Map<string, string>>();
    for (const nav of (params.get("$expand") ?? "")
      .split(",")
      .map((n) => n.trim())
      .filter(Boolean)) {
      const target =
        associations(schema).get(`${base}_RecordType_${nav}`) ?? associations(schema).get(`${base}_${nav}`);
      const targetFields = target ? entityFields(target, schema) : undefined;
      if (!scope.has(`${nav}_Key`) || !targetFields) return bad("$expand", nav);
      expanded.set(nav, targetFields);
    }
    const known = (name: string) => {
      const [head, field] = name.split("/");
      const nested = expanded.get(head!);
      return nested && field ? nested.has(field) : scope.has(head!);
    };
    const args = functionArgs(call?.[2] ?? "");
    // Condition проверяется по полям записи регистра: в 1С он ссылается на измерения, а не на поля результата.
    if (args["Condition"] !== undefined) {
      const record = entityFields(`${base}_RecordType`, schema) ?? fields;
      for (const name of identifiers(args["Condition"]))
        if (!record.has(name.split("/")[0]!)) return bad(`Condition ${fn}()`, name);
    }

    for (const name of (params.get("$select") ?? "").split(",").filter(Boolean))
      if (!known(name.trim())) return bad("$select", name.trim());
    // Отбор по строкам табличной части: «Расшифровка/any(d: d/Поле eq …)». Как настоящая 1С (живая rtl, 17.12.2026):
    // поле — из табличной части, а вместе с любым другим условием 1С отвечает 500 «Ожидается выражение ")"».
    let filterText = params.get("$filter") ?? "";
    const lambda = /([\wА-Яа-яЁё]+)\/any\(([\wА-Яа-яЁё]+):\s*((?:[^()']|'(?:[^']|'')*')*)\)/.exec(filterText);
    if (lambda) {
      const rowFields = entityFields(`${base}_${lambda[1]}`, schema);
      if (!rowFields) return bad("$filter any()", lambda[1]!);
      for (const m of lambda[3]!.matchAll(new RegExp(`${lambda[2]}/([\\wА-Яа-яЁё]+)`, "g")))
        if (!rowFields.has(m[1]!)) return bad("$filter any()", m[1]!);
      if (filterText.trim() !== lambda[0]) {
        violations.push(`${method} ${base}: $filter — any() вместе с другими условиями (1С отвечает 500)`);
        return odataError(500, 'Ожидается выражение ")"');
      }
      filterText = "";
    }
    for (const [key, text] of [
      ["$filter", filterText],
      ["$orderby", params.get("$orderby") ?? ""],
    ] as const)
      for (const name of identifiers(text)) if (!known(name)) return bad(key, name);
    // Как настоящая 1С: составное поле (рядом есть «Поле_Type») с голым guid'…' не сравнивается — 500 «Нельзя
    // сравнивать поля неограниченной длины и поля несовместимых типов»; нужно cast(guid'…', '<тип>'). Наблюдение
    // из форка 1c-odata-mcp-kz (прод 09.11.2026), проверка написана заново.
    const record = entityFields(`${base}_RecordType`, schema);
    for (const [where, text, own] of [
      ["$filter", params.get("$filter") ?? "", scope],
      ["Condition", args["Condition"] ?? "", record ?? fields],
    ] as const)
      for (const m of text.matchAll(/([\wА-Яа-яЁё]+)\s+(?:eq|ne)\s+guid'/g))
        if (own.has(`${m[1]}_Type`)) {
          violations.push(
            `${method} ${base}: ${where} — голый guid по составному полю «${m[1]}», нужен cast`,
          );
          return odataError(
            500,
            "Неверные параметры в операции сравнения. Нельзя сравнивать поля неограниченной длины и поля " +
              `несовместимых типов (${m[1]})`,
          );
        }

    if (method === "POST" && (fn === "Post" || fn === "Unpost")) {
      // Как в 1С: проведение меняет признак и версию документа — инструмент сверяет их после действия.
      const doc = /^[^(]+\([^)]*\)/.exec(path)![0];
      const version = Number(postedState.get(doc)?.DataVersion ?? 0) + 1;
      postedState.set(doc, { Posted: fn === "Post", DataVersion: String(version) });
      return json(200, undefined);
    }
    if (method === "POST" || method === "PATCH") {
      const payload = (body ?? {}) as Record<string, unknown>;
      for (const [key, value] of Object.entries(payload)) {
        if (key.includes("@")) continue;
        if (!fields.has(key)) return bad("тело записи", key);
        if (Array.isArray(value)) {
          const section = entityFields(`${base}_${key}`, schema);
          for (const row of value as Record<string, unknown>[])
            for (const k of Object.keys(row ?? {})) if (!section?.has(k)) return bad(`строка ${key}`, k);
        }
        const own = schema === "bp30" ? undefined : documentKinds(schema, base);
        if (key === "ВидОперации" && typeof value === "string" && !(own ?? kinds).has(value)) {
          violations.push(`${method} ${base}: вид операции «${value}» не входит ни в одно перечисление`);
          return odataError(500, `Перечисление 'ВидыОпераций' не содержит элемент '${value}'`);
        }
      }
      // Изменение запоминается: повторное чтение объекта видит сохранённые поля, как в 1С.
      if (method === "PATCH") {
        const doc = /^[^(]+\([^)]*\)/.exec(path)?.[0];
        if (doc) {
          const scalars = Object.fromEntries(Object.entries(payload).filter(([, v]) => !Array.isArray(v)));
          storedState.set(doc, { ...storedState.get(doc), ...scalars });
        }
      }
      return json(method === "POST" ? 201 : 200, { ...syntheticRow(fields, base, schema), ...payload });
    }

    const own = method === "GET" ? options.data?.({ base, ...(fn ? { fn } : {}), args, params }) : undefined;
    // Объект по ключу: одна запись или 404, как в 1С, а не вся коллекция данных теста.
    const ownKey =
      own && tail === "" ? /^[^(]+\(guid'([0-9a-f-]{36})'\)$/i.exec(path)?.[1]?.toLowerCase() : undefined;
    // Пустой список данных теста на чтение по ключу — тоже 404: настоящая 1С не отвечает коллекцией.
    if (own && ownKey && (own.length === 0 || own.some((r) => "Ref_Key" in r))) {
      const row = own.find((r) => String(r["Ref_Key"]).toLowerCase() === ownKey);
      return row
        ? json(200, row)
        : json(404, {
            "odata.error": { code: "9", message: { lang: "ru", value: "Экземпляр сущности не найден" } },
          });
    }
    if (own) {
      const skip = Number(params.get("$skip") ?? 0);
      const top = params.has("$top") ? Number(params.get("$top")) : own.length;
      // $inlinecount=allpages: 1С отдаёт общее число строк отбора в odata.count (строкой).
      return json(200, {
        value: own.slice(skip, skip + top),
        ...(params.get("$inlinecount") === "allpages" ? { "odata.count": String(own.length) } : {}),
      });
    }
    if (virtual) {
      const row = syntheticRow(virtual, base, schema);
      if (options.linked) linkRow(row, `${base}_RecordType`, schema, familyOf(path)[0] ?? 1);
      for (const [nav, targetFields] of expanded) row[nav] = syntheticRow(targetFields, nav, schema);
      return json(200, { value: [row] });
    }
    const keyed = tail === "" && /^[^(]+\(/.test(path);
    if (Number(params.get("$skip") ?? 0) > 0 && !keyed) return json(200, { value: [] });
    if (base.startsWith("ChartOfAccounts_") && !keyed)
      return json(200, {
        value: [
          ...ACCOUNT_CODES.map((Code) => ({
            ...syntheticRow(fields, base, schema),
            Code,
            Description: Code,
          })),
          // Счета, на которые ссылаются связанные объекты (настройки расчётов и номенклатуры).
          ...(options.linked
            ? ([1, 2] as const).map((n) => ({
                ...syntheticRow(fields, base, schema),
                Ref_Key: linkedRef(base, n),
                Code: `99.0${n}`,
                Description: `99.0${n}`,
              }))
            : []),
        ],
      });
    // Постраничное чтение: синтетика — одна страница, дальше пусто (иначе $skip крутился бы вечно).
    if (Number(params.get("$skip") ?? 0) > 0) return json(200, { value: [] });
    const row = syntheticRow(fields, base, schema);
    const guid = /guid'([0-9a-f-]{36})'/i.exec(path)?.[1];
    if (options.linked) {
      const ref = keyed && guid ? guid.toLowerCase() : "";
      const own = (n: Family) => {
        const r = linkRow(syntheticRow(fields, base, schema), base, schema, n);
        if (base === "Catalog_Организации") r["Description"] = `Организация ${n}`;
        if (base === "Catalog_БанковскиеСчета" && familyText.includes(linkedRef(ORG_ACCOUNT, n)))
          Object.assign(r, {
            Ref_Key: linkedRef(ORG_ACCOUNT, n),
            Owner: linkedRef("Catalog_Организации", n),
            Owner_Type: "StandardODATA.Catalog_Организации",
          });
        return r;
      };
      const familyText = decodeURIComponent(`${path} ${params.get("$filter") ?? ""}`).toLowerCase();
      const families = familyOf(familyText);
      const isObject = fields.has("Ref_Key");
      if (keyed && isObject) {
        // Ссылка чужого вида объекта: договор вместо контрагента — «не найден», как в 1С.
        const n = families[0];
        const found = n && own(n);
        // «Document» — документ семьи любого вида: тест не знает, какой вид инструмент прочитает по основанию.
        if (found && base.startsWith("Document_") && ref === linkedRef("Document", n)) found["Ref_Key"] = ref;
        if (!found || found["Ref_Key"] !== ref)
          return json(404, {
            "odata.error": { code: "9", message: { lang: "ru", value: "Экземпляр сущности не найден" } },
          });
        return json(200, { ...found, ...storedState.get(path), ...postedState.get(path) });
      }
      if (!keyed) {
        const any = / or /.test(familyText);
        // «Владелец — первый, организация — вторая»: такой строки нет.
        const all: Family[] = base === "Catalog_Организации" ? [1, 2] : [1];
        // Ссылка, которой в базе нет: строк по ней нет, как в 1С.
        const unknown = [...familyText.matchAll(/guid'([0-9a-f-]{36})'/g)].some(
          (m) => !familyOf(m[1]!).length && m[1] !== EMPTY_GUID,
        );
        const list =
          (unknown || families.length > 1) && !any ? [] : families.length ? families : unknown ? [] : all;
        const literals = [...(params.get("$filter") ?? "").matchAll(/([\wА-Яа-яЁё]+) eq '((?:[^']|'')*)'/g)];
        return json(200, {
          value: list.map((n) => {
            const r = own(n);
            for (const m of literals) if (m[1]! in r && !any) r[m[1]!] = m[2]!.replace(/''/g, "'");
            return r;
          }),
        });
      }
    }
    if (keyed && guid && "Ref_Key" in row) row.Ref_Key = guid;
    if (keyed && guid === FAKE_FOLDER_REF && "IsFolder" in row) row.IsFolder = true;
    if (keyed) Object.assign(row, storedState.get(path), postedState.get(path));
    // Составной ключ (регистры сведений): запись отвечает теми значениями измерений, по которым её запросили.
    const key = /^[^(]+\(([^)]*)\)/.exec(path)?.[1] ?? "";
    for (const m of key.matchAll(/([\wА-Яа-яЁё]+)=(?:guid'([0-9a-f-]{36})'|'((?:[^']|'')*)')/gi))
      if (m[1]! in row) row[m[1]!] = m[2] ?? m[3]!.replace(/''/g, "'");
    // Отбор «поле eq значение»: строка коллекции ему удовлетворяет, как в настоящей базе.
    if (!keyed)
      for (const m of (params.get("$filter") ?? "").matchAll(
        /([\wА-Яа-яЁё]+) eq (?:guid'([0-9a-f-]{36})'|'((?:[^']|'')*)'|cast\(guid'([0-9a-f-]{36})',\s*'([^']+)'\))/gi,
      )) {
        if (!(m[1]! in row)) continue;
        row[m[1]!] = m[2] ?? m[4] ?? m[3]!.replace(/''/g, "'");
        if (m[5] && `${m[1]}_Type` in row) row[`${m[1]}_Type`] = `StandardODATA.${m[5]}`;
      }
    return json(200, keyed ? row : { value: [row] });
  };

  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = typeof input === "string" ? input : input instanceof URL ? input.href : input.url;
    const method = (init?.method ?? "GET").toUpperCase();
    const body = typeof init?.body === "string" ? (JSON.parse(init.body) as unknown) : undefined;
    return method === "GET" ? selected(url, handle(url, method, body)) : handle(url, method, body);
  });

  const ctx = new ServerContext(
    parseConfig({
      ODATA_BASE_URL: FAKE_BASE_URL,
      ODATA_USERNAME: "u",
      ODATA_PASSWORD: "p",
      ODATA_RETRIES: "0",
      ...env,
    }),
  );
  return { ctx, conn: ctx.db(), requests, violations };
}
