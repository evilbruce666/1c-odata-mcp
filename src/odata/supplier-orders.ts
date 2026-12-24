import { unfRetail } from "./configuration.js";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { fetchAllForAggregation } from "./aggregate.js";
import { pageCached } from "./cache.js";
import { callPageStart } from "./call-context.js";
import { num, readByRefs } from "./accounting.js";
import { requireEntity } from "./publication.js";
import { entitySetOfType, refOf } from "./settlements-aging.js";
import { balancePath, qty } from "./stock.js";

/**
 * Незакрытые заказы поставщикам (УТ 11; проверено на копии рабочей УТ 11.5): остатки регистра «Заказы поставщикам»
 * по строкам заказа и шапки заказов — партнёр, номер, дата, ожидаемая дата поступления.
 */

export const SUPPLIER_ORDERS_REGISTER = "AccumulationRegister_ЗаказыПоставщикам";
export const SUPPLIER_ORDERS_LABEL = "Регистр накопления «Заказы поставщикам»";
export const SUPPLIER_ORDER_DOCUMENT = "Document_ЗаказПоставщику";
const DOCUMENT_LABEL = "Документ «Заказ поставщику»";

/** Не больше складов и партнёров за вызов: отбор идёт в коде, но длинный список в запросе — почти всегда ошибка. */
export const MAX_SUPPLIER_ORDER_FILTER = 100;

const ORDER_KEY = "ЗаказПоставщику_Key";
/** В КА 2.6 измерение составное: ссылка в поле без «_Key», рядом её тип. */
const ORDER_POLY = "ЗаказПоставщику";
const SELECT = [
  "Номенклатура_Key",
  "Характеристика_Key",
  "КодСтроки",
  "Склад_Key",
  "ЗаказаноBalance",
  "КОформлениюBalance",
  "СуммаBalance",
];
const HEADER_SELECT = [
  "Ref_Key",
  "Number",
  "Date",
  "Партнер_Key",
  "Контрагент_Key",
  "ДатаПоступления",
  "ЖелаемаяДатаПоступления",
];

export interface SupplierOrderLine {
  orderRef: string;
  /** Номер и дата заказа; нет шапки (удалена или недоступна) — пусто. */
  orderNumber?: string;
  orderDate?: string;
  partnerRef?: string;
  counterpartyRef?: string;
  itemRef?: string;
  characteristicRef?: string;
  warehouseRef?: string;
  lineCode: number;
  ordered: number;
  notReceived: number;
  amount: number;
  expectedDate?: string;
  /** Шапка заказа не найдена: партнёр и даты неизвестны. */
  noHeader: boolean;
}

/** Дата 1С (YYYY-MM-DD...) без времени; пустая дата 1С (0001-01-01) и мусор — нет даты. */
export function dayOf(value: unknown): string | undefined {
  const day = String(value ?? "").slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(day) && !day.startsWith("0001") ? day : undefined;
}

/** Ref_Key без фигурных скобок и в нижнем регистре: так одна ссылка сравнивается независимо от записи. */
export const normRef = (ref: string): string => ref.trim().replace(/[{}]/g, "").toLowerCase();

export const money = (n: number): number => Math.round(n * 100) / 100;

/**
 * Строки незакрытых заказов. Регистр — одним запросом с отбором «КОформлению ≠ 0» на стороне 1С, шапки заказов —
 * пачками по Ref_Key. Отбор по складам — в коде, до чтения шапок. Следующие страницы списка берут эти же строки
 * (pageCached), а не читают регистр заново.
 */
export function readSupplierOrderLines(
  conn: Connection,
  args: { warehouses?: readonly string[] | undefined },
): Promise<SupplierOrderLine[]> {
  const warehouses = [...new Set((args.warehouses ?? []).map(normRef))].sort();
  return pageCached(conn, `supplier-orders:${warehouses.join(",")}`, callPageStart() === 0, async () => {
    if (await unfRetail(conn)) return readUnfOrderLines(conn, warehouses);
    const register = await requireEntity(conn, [SUPPLIER_ORDERS_REGISTER], SUPPLIER_ORDERS_LABEL);
    const documents = await requireEntity(conn, [SUPPLIER_ORDER_DOCUMENT], DOCUMENT_LABEL);
    const fields = (await conn.getMetadata()).entities.get(`${register}_RecordType`)?.properties ?? [];
    const poly = fields.some((p) => p.name === ORDER_POLY) && !fields.some((p) => p.name === ORDER_KEY);
    const { rows: raw } = await fetchAllForAggregation(
      conn,
      balancePath(register),
      {
        select: [...(poly ? [ORDER_POLY, `${ORDER_POLY}_Type`] : [ORDER_KEY]), ...SELECT],
        filter: "КОформлениюBalance ne 0",
      },
      "незакрытые заказы поставщикам",
    );
    // Дальше строки одинаковы. Документ другого вида в этом измерении — не заказ поставщику, его шапки здесь нет.
    const rows: ODataEntity[] = poly
      ? raw
          .filter((r) => entitySetOfType(r[`${ORDER_POLY}_Type`]) === documents)
          .map((r) => ({ ...r, [ORDER_KEY]: r[ORDER_POLY] }))
      : raw;
    const allowed = warehouses.length ? new Set(warehouses) : undefined;
    const own = rows.filter((r) => {
      if (!refOf(r["ЗаказПоставщику_Key"])) return false;
      if (!allowed) return true;
      const wh = refOf(r["Склад_Key"]);
      return !!wh && allowed.has(normRef(wh));
    });
    const orderRefs = [...new Set(own.flatMap((r) => refOf(r["ЗаказПоставщику_Key"]) ?? []))];
    const headers = await readByRefs(conn, documents, orderRefs, HEADER_SELECT);
    const byRef = new Map([...headers].map(([ref, h]) => [normRef(ref), h] as const));
    const lines = own.map((r) => lineOf(r, byRef.get(normRef(String(r["ЗаказПоставщику_Key"])))));
    return poly ? withDocumentAmounts(conn, documents, lines) : lines;
  });
}

/**
 * В КА 2.6 регистр по товарам хранит только количество, «Сумма» в нём пустая (живая база): сумма остатка — доля
 * строки заказа, сумма с НДС / количество × остаток.
 */
async function withDocumentAmounts(
  conn: Connection,
  documents: string,
  lines: SupplierOrderLine[],
): Promise<SupplierOrderLine[]> {
  const bare = new Set(lines.filter((l) => !l.amount && l.notReceived && !l.noHeader).map((l) => l.orderRef));
  if (!bare.size) return lines;
  const orders = await readByRefs(conn, documents, [...bare], ["Ref_Key", "Товары"]);
  const price = new Map<string, number>();
  for (const [ref, order] of orders)
    for (const row of (order["Товары"] as ODataEntity[] | undefined) ?? [])
      if (num(row["Количество"]))
        price.set(`${normRef(ref)}|${num(row["КодСтроки"])}`, num(row["СуммаСНДС"]) / num(row["Количество"]));
  return lines.map((l) => {
    const p = l.amount ? undefined : price.get(`${normRef(l.orderRef)}|${l.lineCode}`);
    return p === undefined ? l : { ...l, amount: money(p * l.notReceived) };
  });
}

/**
 * Розница и УНФ: в регистре «Заказы поставщикам» только остаток количества по заказу, складу и товару. Заказано и
 * сумма — из строк заказа («Запасы»): сумма остатка — остаток × Всего / Количество строки; поставщик — контрагент
 * заказа (партнёров в УНФ нет), ожидаемая дата — дата поступления строки или заказа.
 */
const UNF_SUPPLIER = {
  register: [SUPPLIER_ORDERS_REGISTER, SUPPLIER_ORDERS_LABEL],
  document: [SUPPLIER_ORDER_DOCUMENT, DOCUMENT_LABEL],
  key: ORDER_KEY,
  date: "ДатаПоступления",
  what: "незакрытые заказы поставщикам",
  filter: "КоличествоBalance ne 0",
} as const;
export const UNF_CUSTOMER = {
  register: ["AccumulationRegister_ЗаказыПокупателей", "Регистр накопления «Заказы покупателей»"],
  document: ["Document_ЗаказПокупателя", "Документ «Заказ покупателя»"],
  key: "ЗаказПокупателя_Key",
  date: "ДатаОтгрузки",
  what: "незакрытые заказы покупателей",
  // Отгружено больше заказанного — отгружать нечего, и чужой остаток это не уменьшает.
  filter: "КоличествоBalance gt 0",
} as const;

export async function readUnfOrderLines(
  conn: Connection,
  warehouses: readonly string[],
  side: typeof UNF_SUPPLIER | typeof UNF_CUSTOMER = UNF_SUPPLIER,
): Promise<SupplierOrderLine[]> {
  const register = await requireEntity(conn, [side.register[0]], side.register[1]);
  const documents = await requireEntity(conn, [side.document[0]], side.document[1]);
  const { rows } = await fetchAllForAggregation(
    conn,
    balancePath(register),
    {
      select: [side.key, "Номенклатура_Key", "Характеристика_Key", "Склад_Key", "КоличествоBalance"],
      filter: side.filter,
    },
    side.what,
  );
  const allowed = warehouses.length ? new Set(warehouses) : undefined;
  const own = rows.filter((r) => {
    if (!refOf(r[side.key])) return false;
    if (!allowed) return true;
    const wh = refOf(r["Склад_Key"]);
    return !!wh && allowed.has(normRef(wh));
  });
  const orderRefs = [...new Set(own.flatMap((r) => refOf(r[side.key]) ?? []))];
  const headers = await readByRefs(conn, documents, orderRefs, [
    "Ref_Key",
    "Number",
    "Date",
    "Контрагент_Key",
    side.date,
    "Запасы",
  ]);
  const byRef = new Map([...headers].map(([ref, h]) => [normRef(ref), h] as const));
  return own.map((r) => {
    const header = byRef.get(normRef(String(r[side.key])));
    const itemRef = refOf(r["Номенклатура_Key"]);
    const characteristicRef = refOf(r["Характеристика_Key"]);
    const lines = ((header?.["Запасы"] as ODataEntity[] | undefined) ?? []).filter(
      (l) =>
        // В заказе покупателя поле составное — без «_Key» (живая Розница 3.0).
        normRef(String(l["Номенклатура_Key"] ?? l["Номенклатура"] ?? "")) === normRef(itemRef ?? "") &&
        normRef(String(refOf(l["Характеристика_Key"]) ?? "")) === normRef(characteristicRef ?? ""),
    );
    const ordered = lines.reduce((t, l) => t + num(l["Количество"]), 0);
    const total = lines.reduce((t, l) => t + num(l["Всего"]), 0);
    const notReceived = num(r["КоличествоBalance"]);
    const counterpartyRef = refOf(header?.["Контрагент_Key"]);
    const orderDate = dayOf(header?.["Date"]);
    const expectedDate =
      lines.map((l) => dayOf(l[side.date])).find((d): d is string => !!d) ?? dayOf(header?.[side.date]);
    const number = header?.["Number"];
    const warehouseRef = refOf(r["Склад_Key"]);
    return {
      orderRef: String(r[side.key]),
      ...(typeof number === "string" && number ? { orderNumber: number } : {}),
      ...(orderDate ? { orderDate } : {}),
      ...(counterpartyRef ? { partnerRef: counterpartyRef, counterpartyRef } : {}),
      ...(itemRef ? { itemRef } : {}),
      ...(characteristicRef ? { characteristicRef } : {}),
      ...(warehouseRef ? { warehouseRef } : {}),
      lineCode: 0,
      ordered: qty(ordered),
      notReceived: qty(notReceived),
      amount: money(ordered ? (total / ordered) * notReceived : 0),
      ...(expectedDate ? { expectedDate } : {}),
      noHeader: !header,
    };
  });
}

function lineOf(r: ODataEntity, header: ODataEntity | undefined): SupplierOrderLine {
  const itemRef = refOf(r["Номенклатура_Key"]);
  const characteristicRef = refOf(r["Характеристика_Key"]);
  const warehouseRef = refOf(r["Склад_Key"]);
  const partnerRef = refOf(header?.["Партнер_Key"]);
  const counterpartyRef = refOf(header?.["Контрагент_Key"]);
  const orderDate = dayOf(header?.["Date"]);
  // Фактическая дата поступления важнее желаемой; пустая (0001-01-01) — берётся желаемая.
  const expectedDate = dayOf(header?.["ДатаПоступления"]) ?? dayOf(header?.["ЖелаемаяДатаПоступления"]);
  const number = header?.["Number"];
  return {
    orderRef: String(r["ЗаказПоставщику_Key"]),
    ...(typeof number === "string" && number ? { orderNumber: number } : {}),
    ...(orderDate ? { orderDate } : {}),
    ...(partnerRef ? { partnerRef } : {}),
    ...(counterpartyRef ? { counterpartyRef } : {}),
    ...(itemRef ? { itemRef } : {}),
    ...(characteristicRef ? { characteristicRef } : {}),
    ...(warehouseRef ? { warehouseRef } : {}),
    lineCode: num(r["КодСтроки"]),
    ordered: qty(num(r["ЗаказаноBalance"])),
    notReceived: qty(num(r["КОформлениюBalance"])),
    amount: money(num(r["СуммаBalance"])),
    ...(expectedDate ? { expectedDate } : {}),
    noHeader: !header,
  };
}

/** Просрочена: ожидаемая дата есть и раньше сегодняшней. Без даты — не просрочена. */
export const isOverdue = (l: Pick<SupplierOrderLine, "expectedDate">, today: string): boolean =>
  !!l.expectedDate && l.expectedDate < today;

const cmpStr = (a: string, b: string): number => (a < b ? -1 : a > b ? 1 : 0);

/**
 * Порядок строк: ожидаемая дата по возрастанию (без даты — в конце), затем дата и номер заказа, номенклатура,
 * характеристика. Хвостовые ключи нужны для детерминизма: каждая страница считается заново.
 */
export function compareSupplierOrderLines(a: SupplierOrderLine, b: SupplierOrderLine): number {
  return (
    cmpStr(a.expectedDate ?? "9999-99-99", b.expectedDate ?? "9999-99-99") ||
    cmpStr(a.orderDate ?? "9999-99-99", b.orderDate ?? "9999-99-99") ||
    cmpStr(a.orderNumber ?? "", b.orderNumber ?? "") ||
    cmpStr(a.itemRef ?? "", b.itemRef ?? "") ||
    cmpStr(a.characteristicRef ?? "", b.characteristicRef ?? "") ||
    cmpStr(a.orderRef.toLowerCase(), b.orderRef.toLowerCase()) ||
    a.lineCode - b.lineCode ||
    cmpStr(a.warehouseRef ?? "", b.warehouseRef ?? "")
  );
}
