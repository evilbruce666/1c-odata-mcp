import type { Connection } from "../context.js";
import { InputError } from "../errors.js";
import type { ODataEntity } from "../types/odata.js";
import { GUID_RE, num } from "./accounting.js";
import { ODataError } from "./errors.js";
import { fetchAllForAggregation } from "./aggregate.js";
import { cached } from "./cache.js";
import { strictText } from "./inventory.js";
import { buildQuery, cmp, odataGuid, or } from "./query.js";
import { refOf } from "./settlements-aging.js";

/**
 * Цены номенклатуры: документ «Установка цен номенклатуры» и регистр цен — один факт, три устройства.
 * - Управление торговлей 11 (КА 2, ERP 2): прежний механизм (табличная часть «Товары», регистр «Цены номенклатуры»,
 *   виды цен) и ценообразование 2.5 («Товары2_5», регистр «Цены номенклатуры 2.5»);
 * - Бухгалтерия 3.0: тип цен в шапке документа, регистр «Цены номенклатуры» по типам цен, характеристик нет.
 * Признаки — положительные: все поля механизма есть в схеме.
 */
export const PRICE_DOC = "Document_УстановкаЦенНоменклатуры";
const PRICE_DOC_TYPE = `StandardODATA.${PRICE_DOC}`;

export type PriceMechanism = "legacy" | "2.5" | "bp";

export interface MechanismSchema {
  /** Справочник видов (УТ) или типов (Бухгалтерия) цен. */
  kinds: "Catalog_ВидыЦен" | "Catalog_ТипыЦенНоменклатуры";
  /** Поле вида цен в строке документа и в регистре. */
  kindKey: "ВидЦены_Key" | "ТипЦен_Key";
  /** Вид цен в шапке документа, а не в строке (Бухгалтерия). */
  headerKind?: "ТипЦен_Key";
  /** Документ как в Управлении торговлей: статус, табличная часть видов цен, «цена изменена вручную». */
  trade: boolean;
  /** Обязательные поля шапки, строки и записи регистра. */
  header: readonly string[];
  row: readonly string[];
  record: readonly string[];
  /** Табличная часть документа. */
  rows: "Товары" | "Товары2_5" | "Запасы";
  /** Регистр: набор записей по регистратору. */
  register: string;
  /** Записи регистра: срез последних и отбор по периоду. */
  records: string;
  /** Поле характеристики в строке и в регистре (в Бухгалтерии характеристик нет). */
  characteristic?: "Характеристика_Key" | "ХарактеристикаЦО_Key";
  /** Пустые ссылки, обязательные в строке. */
  emptyKeys: readonly string[];
}

const UT_HEADER = ["Date", "Статус", "Согласован", "ВидыЦен"];
const UT_ROW = ["Номенклатура_Key", "ВидЦены_Key", "Цена", "ЦенаИзмененаВручную", "Валюта_Key"];

export const MECHANISMS: Record<PriceMechanism, MechanismSchema> = {
  legacy: {
    kinds: "Catalog_ВидыЦен",
    kindKey: "ВидЦены_Key",
    trade: true,
    header: [...UT_HEADER, "Товары"],
    row: [...UT_ROW, "Характеристика_Key"],
    record: ["Period", "Номенклатура_Key", "ВидЦены_Key", "Цена", "Характеристика_Key"],
    rows: "Товары",
    register: "InformationRegister_ЦеныНоменклатуры",
    records: "InformationRegister_ЦеныНоменклатуры_RecordType",
    characteristic: "Характеристика_Key",
    emptyKeys: ["Упаковка_Key"],
  },
  "2.5": {
    kinds: "Catalog_ВидыЦен",
    kindKey: "ВидЦены_Key",
    trade: true,
    header: [...UT_HEADER, "Товары2_5"],
    row: [...UT_ROW, "ХарактеристикаЦО_Key"],
    record: ["Period", "Номенклатура_Key", "ВидЦены_Key", "Цена", "ХарактеристикаЦО_Key"],
    rows: "Товары2_5",
    register: "InformationRegister_ЦеныНоменклатуры25",
    records: "InformationRegister_ЦеныНоменклатуры25_RecordType",
    characteristic: "ХарактеристикаЦО_Key",
    emptyKeys: ["СерияЦО_Key", "УпаковкаЦО_Key", "Упаковка_Key"],
  },
  bp: {
    kinds: "Catalog_ТипыЦенНоменклатуры",
    kindKey: "ТипЦен_Key",
    headerKind: "ТипЦен_Key",
    trade: false,
    header: ["Date", "ТипЦен_Key", "Товары"],
    row: ["Номенклатура_Key", "Цена", "Валюта_Key"],
    record: ["Period", "Номенклатура_Key", "ТипЦен_Key", "Цена"],
    rows: "Товары",
    register: "InformationRegister_ЦеныНоменклатуры",
    records: "InformationRegister_ЦеныНоменклатуры_RecordType",
    emptyKeys: [],
  },
};

const EMPTY = "00000000-0000-0000-0000-000000000000";
export const KIND_FIELDS = ["Ref_Key", "Description", "ВалютаЦены_Key"];

/** Механизмы, которые поддерживает схема этой базы: документ, вид цен и регистр — со всеми нужными полями. */
export async function priceMechanisms(conn: Connection): Promise<PriceMechanism[]> {
  const meta = await conn.getMetadata();
  const props = (set: string) => new Set(meta.entities.get(set)?.properties.map((p) => p.name) ?? []);
  const doc = props(PRICE_DOC);
  return (Object.keys(MECHANISMS) as PriceMechanism[]).filter((m) => {
    const s = MECHANISMS[m];
    const row = props(`${PRICE_DOC}_${s.rows}`);
    const rec = props(s.records);
    const kinds = props(s.kinds);
    return (
      s.header.every((f) => doc.has(f)) &&
      KIND_FIELDS.every((f) => kinds.has(f)) &&
      meta.entities.has(s.register) &&
      s.row.every((f) => row.has(f)) &&
      s.record.every((f) => rec.has(f))
    );
  });
}

/** Отказ, если цены этой базы не устроены ни одним из известных способов. */
export async function requirePriceSchema(conn: Connection): Promise<PriceMechanism[]> {
  const found = await priceMechanisms(conn);
  if (found.length) return found;
  throw new InputError(
    `Цены не поддерживаются в этой базе: в составе OData нет ${PRICE_DOC}, справочника видов цен (Catalog_ВидыЦен — ` +
      "Управление торговлей, КА, ERP) или типов цен (Catalog_ТипыЦенНоменклатуры — Бухгалтерия) и регистра " +
      "InformationRegister_ЦеныНоменклатуры с нужными полями. Добавьте их в состав OData.",
  );
}

/**
 * Механизм цен базы. В Бухгалтерии он один. В УТ первый признак — какую табличную часть заполняют последние
 * проведённые документы: после перехода на 2.5 прежний регистр остаётся непустым, и записи в обоих регистрах —
 * обычное дело. Второй — в каком регистре есть записи. Не ясно — отказ с просьбой указать mechanism: ошибка в выборе
 * дала бы документ без движений.
 */
export async function detectMechanism(conn: Connection, explicit?: PriceMechanism): Promise<PriceMechanism> {
  const found = await requirePriceSchema(conn);
  if (explicit) {
    if (!found.includes(explicit))
      throw new InputError(
        `Механизм цен ${explicit} в этой базе не опубликован; доступно: ${found.join(", ")}.`,
      );
    return explicit;
  }
  if (found.length === 1) return found[0]!;
  return cached(conn, "price-mechanism", async () => {
    // Только ссылки последних документов, строки — по одной из набора табличной части: строк в документе бывают
    // тысячи (ревью: $select табличных частей 20 документов тянул их все).
    const recent = await conn.client.getCollection(
      `${PRICE_DOC}${buildQuery({ select: ["Ref_Key"], filter: cmp("Posted", "eq", "true"), orderby: "Date desc", top: 5 })}`,
    );
    const refs = (recent.value ?? []).map((d) => String(d["Ref_Key"]));
    const used: PriceMechanism[] = [];
    if (refs.length)
      for (const m of found) {
        const rows = await conn.client.getCollection(
          `${PRICE_DOC}_${MECHANISMS[m].rows}${buildQuery({
            select: ["Ref_Key"],
            filter: or(...refs.map((r) => cmp("Ref_Key", "eq", odataGuid(r)))),
            top: 1,
          })}`,
        );
        if (rows.value?.length) used.push(m);
      }
    if (used.length === 1) return used[0]!;
    const withRecords: PriceMechanism[] = [];
    for (const m of found) {
      const r = await conn.client.getCollection(
        `${MECHANISMS[m].records}${buildQuery({ select: ["Period"], top: 1 })}`,
      );
      if (r.value?.length) withRecords.push(m);
    }
    if (withRecords.length === 1) return withRecords[0]!;
    throw new InputError(
      "Не удалось определить механизм цен этой базы: используются оба или ни один. Укажите mechanism: legacy — " +
        "прежний (табличная часть «Товары»), 2.5 — ценообразование 2.5 («Товары2_5»).",
    );
  });
}

export interface PriceKind {
  ref: string;
  name: string;
  currencyRef?: string;
  method?: string;
  status?: string;
  includesVat?: boolean;
  deleted: boolean;
  folder: boolean;
  baseRef?: string;
  influencing: string[];
}

/** Все виды (типы) цен — их немного: название, валюта, способ задания и от каких видов цена зависит. */
export function readPriceKinds(conn: Connection, mech: PriceMechanism): Promise<PriceKind[]> {
  const set = MECHANISMS[mech].kinds;
  return cached(conn, `price-kinds:${set}`, async () => {
    const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
    const optional = [
      "DeletionMark",
      "IsFolder",
      "СпособЗаданияЦены",
      "Статус",
      "ЦенаВключаетНДС",
      "БазовыйВидЦены_Key",
      "ВлияющиеВидыЦен",
    ].filter((f) => props.has(f));
    const { rows } = await fetchAllForAggregation(
      conn,
      set,
      { select: [...KIND_FIELDS, ...optional] },
      "виды цен",
      5000,
    );
    return rows.map((r) => {
      const currencyRef = refOf(r["ВалютаЦены_Key"]);
      const baseRef = refOf(r["БазовыйВидЦены_Key"]);
      return {
        ref: String(r["Ref_Key"]),
        name: String(r["Description"] ?? ""),
        ...(currencyRef ? { currencyRef } : {}),
        ...(typeof r["СпособЗаданияЦены"] === "string" && r["СпособЗаданияЦены"]
          ? { method: r["СпособЗаданияЦены"] }
          : {}),
        ...(typeof r["Статус"] === "string" && r["Статус"] ? { status: r["Статус"] } : {}),
        ...(typeof r["ЦенаВключаетНДС"] === "boolean" ? { includesVat: r["ЦенаВключаетНДС"] } : {}),
        deleted: r["DeletionMark"] === true,
        folder: r["IsFolder"] === true,
        ...(baseRef ? { baseRef } : {}),
        influencing: ((r["ВлияющиеВидыЦен"] as ODataEntity[] | undefined) ?? [])
          .map((x) => refOf(x["ВлияющийВидЦен_Key"]))
          .filter((x): x is string => !!x),
      };
    });
  });
}

/** Вид цен по Ref_Key или точному названию; несколько с одним названием — отказ со списком. */
export function resolvePriceKind(query: string, kinds: readonly PriceKind[]): PriceKind {
  const q = query.trim();
  const usable = kinds.filter((k) => !k.folder);
  const found = GUID_RE.test(q)
    ? usable.filter((k) => k.ref.toLowerCase() === q.replace(/[{}]/g, "").toLowerCase())
    : usable.filter((k) => strictText(k.name.trim()) === strictText(q));
  if (found.length === 1) return found[0]!;
  if (!found.length) {
    const similar = usable
      .filter((k) => strictText(k.name).includes(strictText(q)))
      .map((k) => `${k.name} (${k.ref})`)
      .slice(0, 10);
    throw new InputError(
      `Вид цен "${query}" не найден.${similar.length ? ` Похожие: ${similar.join("; ")}.` : ""} Укажите Ref_Key или точное название.`,
    );
  }
  throw new InputError(
    `Под "${query}" подходит несколько видов цен: ${found.map((k) => `${k.name} (${k.ref})`).join("; ")}. Укажите Ref_Key.`,
  );
}

/** Виды цен, которые считаются от этого: при установке цены через OData 1С их не пересчитает. */
export function dependentKinds(kind: PriceKind, kinds: readonly PriceKind[]): PriceKind[] {
  return kinds.filter(
    (k) => !k.deleted && k.ref !== kind.ref && (k.baseRef === kind.ref || k.influencing.includes(kind.ref)),
  );
}

export interface PriceRecord {
  itemRef: string;
  characteristicRef?: string;
  kindRef: string;
  price: number;
  period: string;
  recorderRef?: string;
}

const toRecord =
  (mech: PriceMechanism) =>
  (r: ODataEntity): PriceRecord | undefined => {
    const s = MECHANISMS[mech];
    const itemRef = refOf(r["Номенклатура_Key"]);
    const kindRef = refOf(r[s.kindKey]);
    if (!itemRef || !kindRef) return undefined;
    const characteristicRef = s.characteristic ? refOf(r[s.characteristic]) : undefined;
    const recorderRef = refOf(r["Recorder"]);
    return {
      itemRef,
      ...(characteristicRef ? { characteristicRef } : {}),
      kindRef,
      price: Number(r["Цена"] ?? 0),
      period: String(r["Period"] ?? ""),
      ...(recorderRef ? { recorderRef } : {}),
    };
  };

/** Ключ цены в регистре: позиция, характеристика, вид цен. */
export const priceKey = (r: { itemRef: string; characteristicRef?: string | undefined; kindRef: string }) =>
  `${r.itemRef.toLowerCase()}|${(r.characteristicRef ?? "").toLowerCase()}|${r.kindRef.toLowerCase()}`;

/** Пачка ссылок в одном условии: длинный or упирается в лимит вложенности условий 1С. */
const BATCH = 20;

const quoted = (text: string) => `'${text.replace(/'/g, "''")}'`;

/**
 * Только поля записи цены, что опубликованы у регистра. Нужно чтению вида цен целиком: со всеми полями срез вида на
 * 14 тыс. позиций на копии рабочей УТ — 20,8 МБ и 7,4 с, с этими — 1,4 МБ и 0,9 с.
 */
async function recordFields(conn: Connection, mech: PriceMechanism, recorder = false): Promise<string[]> {
  const s = MECHANISMS[mech];
  const props = new Set(
    (await conn.getMetadata()).entities.get(s.records)?.properties.map((p) => p.name) ?? [],
  );
  const wanted = [
    "Номенклатура_Key",
    s.kindKey,
    ...(s.characteristic ? [s.characteristic] : []),
    "Цена",
    "Period",
    ...(recorder ? ["Recorder"] : []),
  ];
  return wanted.filter((f) => props.has(f));
}

/**
 * Действующие цены на момент (срез последних); без itemRefs — все позиции этих видов цен. lean — только поля цены, без
 * регистратора; withRecorder — они же с регистратором: все виды цен копии рабочей УТ со всеми полями — 66 МБ и таймаут.
 */
export async function slicePrices(
  conn: Connection,
  mech: PriceMechanism,
  {
    kindRefs,
    itemRefs,
    at,
    lean,
    withRecorder,
  }: {
    kindRefs: readonly string[];
    itemRefs?: readonly string[];
    at?: string;
    lean?: boolean;
    withRecorder?: boolean;
  },
): Promise<PriceRecord[]> {
  const { records, kindKey } = MECHANISMS[mech];
  const kinds = or(...kindRefs.map((k) => cmp(kindKey, "eq", odataGuid(k))));
  const groups: Array<string[] | undefined> = itemRefs ? chunk([...new Set(itemRefs)], BATCH) : [undefined];
  const select = lean || withRecorder ? await recordFields(conn, mech, withRecorder) : undefined;
  const out: PriceRecord[] = [];
  for (const items of groups) {
    const condition = items
      ? `(${kinds}) and (${or(...items.map((i) => cmp("Номенклатура_Key", "eq", odataGuid(i))))})`
      : kinds;
    const params = [...(at ? [`Period=datetime'${at}'`] : []), `Condition=${quoted(condition)}`];
    const { rows } = await fetchAllForAggregation(
      conn,
      `${records}/SliceLast(${params.join(",")})`,
      select?.length ? { select } : {},
      `цены на ${at ?? "сейчас"}`,
    );
    for (const r of rows) {
      const rec = toRecord(mech)(r);
      if (rec) out.push(rec);
    }
  }
  return out;
}

/**
 * Цены этих позиций и вида цен с периодом не раньше момента: новая цена с ранней датой их не перекроет. Без itemRefs —
 * все позиции вида цен одним запросом (отбирает вызывающий).
 */
export async function laterPrices(
  conn: Connection,
  mech: PriceMechanism,
  {
    kindRef,
    itemRefs,
    after,
    lean,
  }: { kindRef: string; itemRefs?: readonly string[]; after: string; lean?: boolean },
): Promise<PriceRecord[]> {
  const { records, kindKey } = MECHANISMS[mech];
  const out: PriceRecord[] = [];
  const groups: Array<string[] | undefined> = itemRefs ? chunk([...new Set(itemRefs)], BATCH) : [undefined];
  const select = lean ? await recordFields(conn, mech) : undefined;
  for (const items of groups) {
    const filter = [
      cmp(kindKey, "eq", odataGuid(kindRef)),
      cmp("Period", "ge", `datetime'${after}'`),
      ...(items ? [`(${or(...items.map((i) => cmp("Номенклатура_Key", "eq", odataGuid(i))))})`] : []),
    ].join(" and ");
    const { rows } = await fetchAllForAggregation(
      conn,
      records,
      { filter, ...(select?.length ? { select } : {}) },
      "более поздние цены",
    );
    for (const r of rows) {
      const rec = toRecord(mech)(r);
      if (rec) out.push(rec);
    }
  }
  return out;
}

/** Движения документа по регистру цен: набор записей по регистратору, только активные. */
export async function priceMovements(
  conn: Connection,
  mech: PriceMechanism,
  docRef: string,
): Promise<PriceRecord[]> {
  const { register } = MECHANISMS[mech];
  const guid = docRef.replace(/[{}']/g, "");
  let set: ODataEntity;
  try {
    set = await conn.client.getEntity<ODataEntity>(
      `${register}(Recorder=${quoted(guid)}, Recorder_Type=${quoted(PRICE_DOC_TYPE)})?$format=json`,
    );
  } catch (e) {
    // Живая УТ 11.5: у документа без движений набора записей нет — 404, а не пустой набор.
    if (e instanceof ODataError && e.kind === "not_found") return [];
    throw e;
  }
  return ((set["RecordSet"] as ODataEntity[] | undefined) ?? [])
    .filter((r) => r["Active"] !== false)
    .map(toRecord(mech))
    .filter((r): r is PriceRecord => !!r);
}

export interface PriceLine {
  itemRef: string;
  characteristicRef?: string;
  kindRef: string;
  price: number;
}

/** Строки документа цен; вид цен — из строки (УТ) или из шапки (Бухгалтерия). */
export async function priceDocumentLines(
  conn: Connection,
  mech: PriceMechanism,
  docRef: string,
): Promise<{ posted: boolean; lines: PriceLine[] }> {
  const s = MECHANISMS[mech];
  const guid = docRef.replace(/[{}']/g, "");
  const doc = await conn.client.getEntity<ODataEntity>(
    `${PRICE_DOC}(${odataGuid(guid)})${buildQuery({ select: ["Posted", s.rows, ...(s.headerKind ? [s.headerKind] : [])] })}`,
  );
  const headerKind = s.headerKind ? refOf(doc[s.headerKind]) : undefined;
  const lines = ((doc[s.rows] as ODataEntity[] | undefined) ?? []).flatMap((r) => {
    const itemRef = refOf(r["Номенклатура_Key"]);
    const kindRef = headerKind ?? refOf(r[s.kindKey]);
    if (!itemRef || !kindRef) return [];
    const characteristicRef = s.characteristic ? refOf(r[s.characteristic]) : undefined;
    return [
      {
        itemRef,
        ...(characteristicRef ? { characteristicRef } : {}),
        kindRef,
        price: Number(r["Цена"] ?? 0),
      },
    ];
  });
  return { posted: doc["Posted"] === true, lines };
}

const cents = (n: number) => Math.round(n * 100);

/**
 * Сверка движений с документом: каждая строка дала запись с той же ценой до копейки, лишних записей нет. После отмены
 * проведения записей быть не должно.
 */
export function compareMovements(
  lines: readonly PriceLine[],
  movements: readonly PriceRecord[],
  posted: boolean,
): { matched: boolean; expected: number; found: number; mismatches: string[] } {
  const mismatches: string[] = [];
  if (!posted) {
    if (movements.length)
      mismatches.push(`после отмены проведения осталось записей в регистре: ${movements.length}`);
    return { matched: !mismatches.length, expected: 0, found: movements.length, mismatches };
  }
  const byKey = new Map(movements.map((m) => [priceKey(m), m]));
  for (const l of lines) {
    const m = byKey.get(priceKey(l));
    if (!m)
      mismatches.push(`нет записи для ${l.itemRef}${l.characteristicRef ? ` / ${l.characteristicRef}` : ""}`);
    else if (cents(m.price) !== cents(l.price))
      mismatches.push(`${l.itemRef}: в регистре ${m.price}, в документе ${l.price}`);
    byKey.delete(priceKey(l));
  }
  if (byKey.size) mismatches.push(`лишних записей в регистре: ${byKey.size}`);
  return { matched: !mismatches.length, expected: lines.length, found: movements.length, mismatches };
}

export { EMPTY as EMPTY_REF };

function chunk<T>(items: readonly T[], size: number): T[][] {
  const out: T[][] = [];
  for (let i = 0; i < items.length; i += size) out.push(items.slice(i, i + size));
  return out;
}

/**
 * Проверка проведения документа цен: движения регистра совпадают со строками документа до копейки, после отмены
 * проведения записей нет. undefined — это не документ цен известного устройства (проверяют другие). Проведённый
 * документ с расхождением — не успех и не «ничего не сделано»: verified=false и следующий шаг.
 */
export async function verifyPriceMovements(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  if (entitySet !== PRICE_DOC) return undefined;
  if (await unfPriceSchema(conn)) return verifyUnfPriceMovements(conn, ref, post);
  const found = await priceMechanisms(conn);
  if (!found.length) return undefined;
  const guid = ref.replace(/[{}']/g, "");
  try {
    const doc = await conn.client.getEntity<ODataEntity>(
      `${PRICE_DOC}(${odataGuid(guid)})${buildQuery({ select: [...new Set(found.map((m) => MECHANISMS[m].rows))] })}`,
    );
    const mech = found.find((m) => (doc[MECHANISMS[m].rows] as unknown[] | undefined)?.length) ?? found[0]!;
    const { lines } = await priceDocumentLines(conn, mech, guid);
    const movements = await priceMovements(conn, mech, guid);
    const check = compareMovements(lines, movements, post);
    return {
      movementsVerified: check.matched,
      movements: {
        mechanism: mech,
        expected: check.expected,
        found: check.found,
        ...(check.mismatches.length ? { mismatches: check.mismatches.slice(0, 20) } : {}),
      },
      ...(check.matched
        ? {}
        : {
            verified: false,
            note: post
              ? "Документ проведён, но движения регистра цен не совпали со строками. Проверьте документ в 1С; " +
                "отменить проведение — write.document.post_document с post=false."
              : "Проведение отменено, но в регистре цен остались записи документа. Проверьте его в 1С.",
          }),
    };
  } catch (e) {
    return {
      movementsVerified: false,
      verified: false,
      note:
        `Действие выполнено, но движения регистра цен прочитать не удалось (${e instanceof Error ? e.message : String(e)}). ` +
        "Проверьте документ в 1С, прежде чем повторять.",
    };
  }
}

/**
 * Цены в Рознице 3.0 и УНФ: независимый регистр сведений «Цены номенклатуры» (без регистратора, срез последних по
 * самому регистру), вид цен — ВидЦен_Key, справочник «Виды цен». Запись с Актуальность = false — цена снята: в
 * действующие не входит. Документ «Установка цен номенклатуры» (строки «Запасы», вид цен — ВидЦены_Key строки) при
 * проведении пишет в регистр записи с ДокументУстановки = документ (живая rtl, 17.12.2026). priceMechanisms Розницу
 * не находит (у неё своя ветка — mechanism «unf»).
 */
export const UNF_PRICES = "InformationRegister_ЦеныНоменклатуры";
export const UNF_KINDS = "Catalog_ВидыЦен";

export const UNF_PRICE_FIELDS = ["ВидЦен_Key", "Номенклатура_Key", "Цена", "Актуальность"] as const;

/** Схема цен Розницы и УНФ: регистр без регистратора с полями вида цен и актуальности. */
export async function unfPriceSchema(conn: Connection): Promise<boolean> {
  const meta = await conn.getMetadata();
  const rec = new Set(meta.entities.get(UNF_PRICES)?.properties.map((p) => p.name) ?? []);
  return (
    !meta.entities.has(`${UNF_PRICES}_RecordType`) &&
    UNF_PRICE_FIELDS.every((f) => rec.has(f)) &&
    meta.entities.has(UNF_KINDS)
  );
}

export function readUnfPriceKinds(conn: Connection): Promise<PriceKind[]> {
  return cached(conn, "price-kinds:unf", async () => {
    const props = new Set((await conn.getMetadata()).entities.get(UNF_KINDS)?.properties.map((p) => p.name));
    const { rows } = await fetchAllForAggregation(
      conn,
      UNF_KINDS,
      {
        select: [
          "Ref_Key",
          "Description",
          ...["ВалютаЦены_Key", "ЦенаВключаетНДС", "DeletionMark", "БазовыйВидЦен_Key", "ТипВидаЦен"].filter(
            (f) => props.has(f),
          ),
        ],
      },
      "виды цен",
      5000,
    );
    return rows.map((r) => {
      const currencyRef = refOf(r["ВалютаЦены_Key"]);
      const baseRef = refOf(r["БазовыйВидЦен_Key"]);
      return {
        ref: String(r["Ref_Key"]),
        name: String(r["Description"] ?? ""),
        ...(currencyRef ? { currencyRef } : {}),
        ...(typeof r["ТипВидаЦен"] === "string" && r["ТипВидаЦен"] ? { method: r["ТипВидаЦен"] } : {}),
        ...(typeof r["ЦенаВключаетНДС"] === "boolean" ? { includesVat: r["ЦенаВключаетНДС"] } : {}),
        deleted: r["DeletionMark"] === true,
        folder: false,
        ...(baseRef ? { baseRef } : {}),
        influencing: [],
      };
    });
  });
}

export async function sliceUnfPrices(
  conn: Connection,
  { kindRefs, itemRefs, at }: { kindRefs: readonly string[]; itemRefs?: readonly string[]; at?: string },
): Promise<PriceRecord[]> {
  const kinds = or(...kindRefs.map((k) => cmp("ВидЦен_Key", "eq", odataGuid(k))));
  const groups: Array<string[] | undefined> = itemRefs ? chunk([...new Set(itemRefs)], BATCH) : [undefined];
  const out: PriceRecord[] = [];
  for (const items of groups) {
    const condition = items
      ? `(${kinds}) and (${or(...items.map((i) => cmp("Номенклатура_Key", "eq", odataGuid(i))))})`
      : kinds;
    const params = [...(at ? [`Period=datetime'${at}'`] : []), `Condition=${quoted(condition)}`];
    const { rows } = await fetchAllForAggregation(
      conn,
      `${UNF_PRICES}/SliceLast(${params.join(",")})`,
      { select: ["Period", "ВидЦен_Key", "Номенклатура_Key", "Характеристика_Key", "Цена", "Актуальность"] },
      `цены на ${at ?? "сейчас"}`,
    );
    for (const r of rows) {
      if (r["Актуальность"] === false) continue;
      const itemRef = refOf(r["Номенклатура_Key"]);
      const kindRef = refOf(r["ВидЦен_Key"]);
      if (!itemRef || !kindRef) continue;
      const characteristicRef = refOf(r["Характеристика_Key"]);
      out.push({
        itemRef,
        ...(characteristicRef ? { characteristicRef } : {}),
        kindRef,
        price: num(r["Цена"]),
        period: String(r["Period"] ?? ""),
      });
    }
  }
  return out;
}

/** Розница и УНФ: цены вида с периодом не раньше момента — новая цена с ранней датой их не перекроет. */
export async function laterUnfPrices(
  conn: Connection,
  { kindRef, itemRefs, after }: { kindRef: string; itemRefs: readonly string[]; after: string },
): Promise<PriceRecord[]> {
  const out: PriceRecord[] = [];
  for (const items of chunk([...new Set(itemRefs)], BATCH)) {
    const filter = [
      cmp("ВидЦен_Key", "eq", odataGuid(kindRef)),
      cmp("Period", "ge", `datetime'${after}'`),
      `(${or(...items.map((i) => cmp("Номенклатура_Key", "eq", odataGuid(i))))})`,
    ].join(" and ");
    const { rows } = await fetchAllForAggregation(
      conn,
      UNF_PRICES,
      { filter, select: ["Period", "ВидЦен_Key", "Номенклатура_Key", "Характеристика_Key", "Цена"] },
      "более поздние цены",
    );
    for (const r of rows) {
      const itemRef = refOf(r["Номенклатура_Key"]);
      if (!itemRef) continue;
      const characteristicRef = refOf(r["Характеристика_Key"]);
      out.push({
        itemRef,
        ...(characteristicRef ? { characteristicRef } : {}),
        kindRef,
        price: num(r["Цена"]),
        period: String(r["Period"] ?? ""),
      });
    }
  }
  return out;
}

/** Розница и УНФ: сверка проведения документа цен — записи регистра с ДокументУстановки = документ. */
export async function verifyUnfPriceMovements(
  conn: Connection,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown>> {
  const guid = ref.replace(/[{}']/g, "").toLowerCase();
  try {
    const doc = await conn.client.getEntity<ODataEntity>(
      `${PRICE_DOC}(${odataGuid(guid)})${buildQuery({ select: ["Posted", "Запасы"] })}`,
    );
    const lines: PriceLine[] = ((doc["Запасы"] as ODataEntity[] | undefined) ?? []).flatMap((r) => {
      const itemRef = refOf(r["Номенклатура_Key"]);
      const kindRef = refOf(r["ВидЦены_Key"]);
      if (!itemRef || !kindRef) return [];
      const characteristicRef = refOf(r["Характеристика_Key"]);
      return [
        { itemRef, ...(characteristicRef ? { characteristicRef } : {}), kindRef, price: num(r["Цена"]) },
      ];
    });
    const { rows } = await fetchAllForAggregation(
      conn,
      UNF_PRICES,
      {
        // Поле составное: сравнение только через cast к типу документа (живая rtl: иначе 500 «несовместимых типов»).
        filter: `ДокументУстановки eq cast(${odataGuid(guid)}, '${PRICE_DOC}')`,
        select: ["Period", "ВидЦен_Key", "Номенклатура_Key", "Характеристика_Key", "Цена"],
      },
      "записи документа цен",
    );
    const movements: PriceRecord[] = rows.flatMap((r) => {
      const itemRef = refOf(r["Номенклатура_Key"]);
      const kindRef = refOf(r["ВидЦен_Key"]);
      if (!itemRef || !kindRef) return [];
      const characteristicRef = refOf(r["Характеристика_Key"]);
      return [
        {
          itemRef,
          ...(characteristicRef ? { characteristicRef } : {}),
          kindRef,
          price: num(r["Цена"]),
          period: String(r["Period"] ?? ""),
        },
      ];
    });
    const check = compareMovements(lines, movements, post);
    return {
      movementsVerified: check.matched,
      movements: {
        mechanism: "unf",
        expected: check.expected,
        found: check.found,
        ...(check.mismatches.length ? { mismatches: check.mismatches.slice(0, 20) } : {}),
      },
      ...(check.matched
        ? {}
        : {
            verified: false,
            note: post
              ? "Документ проведён, но записи регистра цен не совпали со строками. Проверьте документ в 1С; " +
                "отменить проведение — write.document.post_document с post=false."
              : "Проведение отменено, но в регистре цен остались записи документа. Проверьте его в 1С.",
          }),
    };
  } catch (e) {
    return {
      movementsVerified: false,
      verified: false,
      note:
        `Действие выполнено, но записи регистра цен прочитать не удалось (${e instanceof Error ? e.message : String(e)}). ` +
        "Проверьте документ в 1С, прежде чем повторять.",
    };
  }
}
