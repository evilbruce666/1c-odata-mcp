import type { Connection } from "../context.js";
import { accountingRegister } from "../config/accounting.js";
import { resolveEntity } from "../config/mapping.js";

/**
 * Признак базы «торговля без бухучёта»: регистра бухгалтерии нет, а регистры оперативного учёта (склад, продажи)
 * есть — так выглядит Управление торговлей 11. В КА 2 и ERP 2 есть и то и другое, они сюда не попадают: там работают
 * инструменты бухучёта. Признак — по опубликованным объектам, а не по имени конфигурации: OData его не отдаёт.
 */

/** Регистры оперативного учёта, по которым узнаётся торговая конфигурация. Имена — как в stock.ts и item-sales.ts. */
const TRADE_REGISTERS = [
  "AccumulationRegister_ТоварыНаСкладах",
  "AccumulationRegister_ВыручкаИСебестоимостьПродаж",
] as const;

export async function tradeWithoutAccounting(conn: Connection): Promise<boolean> {
  const available = await conn.available();
  return (
    (await withoutAccounting(conn)) &&
    TRADE_REGISTERS.some((r) => available.has(r)) &&
    !(await unfRetail(conn))
  );
}

/**
 * Объекты, которые есть только в семействе УНФ (Управление нашей фирмой, 1С:Розница 3.0 на нём): их нет ни в
 * Бухгалтерии 3.0, ни в УТ 11 (сверено по снимкам test/fixtures/metadata). ЧекККМ, ОтчетОРозничныхПродажах, Закупки,
 * ЗаказыПоставщикам, ДенежныеСредстваВКассахККМ для признака не годятся: одноимённые есть в БП или УТ, но устроены иначе.
 */
const UNF_MARKERS = [
  "Catalog_СтруктурныеЕдиницы",
  "AccumulationRegister_ЗапасыНаСкладах",
  "AccumulationRegister_Запасы",
  "AccumulationRegister_ДенежныеСредства",
  "AccumulationRegister_РасчетыСПокупателями",
  "Document_ПриходнаяНакладная",
  "Document_РасходнаяНакладная",
] as const;
/** Объекты УТ 11 (и КА, ERP), которых нет в УНФ: при любом из них база не считается УНФ. */
const UT_MARKERS = [
  "Catalog_Склады",
  "AccumulationRegister_ТоварыНаСкладах",
  "AccumulationRegister_ВыручкаИСебестоимостьПродаж",
] as const;

/**
 * База семейства УНФ — 1С:Розница 3.0 или Управление нашей фирмой: любой объект только УНФ и ни одного объекта УТ,
 * регистра бухгалтерии из настройки учёта нет («Управленческий» УНФ бухучётом не считается). «Любой» — потому что
 * неполный состав OData встречался (ревью нашло УТ, не узнанную по одному регистру); ветка УНФ всё равно сверяет поля
 * перед запросом, так что ошибка признака даёт отказ, а не чужие цифры.
 */
export async function unfRetail(conn: Connection): Promise<boolean> {
  const available = await conn.available();
  return (
    UNF_MARKERS.some((m) => available.has(m)) &&
    !UT_MARKERS.some((m) => available.has(m)) &&
    (await withoutAccounting(conn))
  );
}

/** Что в Рознице и УНФ работает вместо бухучёта: подсказка для отказов. */
export const UNF_TOOLS_HINT =
  "Для Розницы и УНФ: остатки на складах и в магазинах — read.analytics.get_warehouse_stock, стоимость запасов — " +
  "read.analytics.get_inventory, продажи по регистру (чеки, отчёты о розничных продажах и накладные) — " +
  "read.analytics.get_sales_register, долги покупателей и поставщикам — read.analytics.get_partner_settlements, " +
  "деньги в кассах, кассах ККМ и на счетах — read.analytics.get_cash_balance, документы — read.document.search_documents.";

/** Текст отказа инструмента бухучёта в Рознице или УНФ. */
export const unfRefusal = (what: string): string =>
  `${what} Похоже, это 1С:Розница или Управление нашей фирмой: регламентированного бухгалтерского учёта (плана счетов ` +
  "«Хозрасчётный») в этой конфигурации нет, управленческий учёт его не заменяет. " +
  UNF_TOOLS_HINT;

/** Отказ инструмента бухучёта в базе без него: текст под конфигурацию (УНФ/Розница, УТ) или undefined. */
export async function noAccountingRefusal(conn: Connection, what: string): Promise<string | undefined> {
  if (await unfRetail(conn)) return unfRefusal(what);
  if (await tradeWithoutAccounting(conn)) return tradeRefusal(what);
  return undefined;
}

/**
 * В базе не опубликован регистр бухгалтерии (из настройки плана счетов, по умолчанию «Хозрасчётный»). Шире
 * tradeWithoutAccounting: не требует регистров склада и продаж. Запрет записи и денежная ветка УТ опираются на него —
 * по нему одному, без регистров склада, ревью находило базу УТ, куда уходил PATCH.
 */
export async function withoutAccounting(conn: Connection): Promise<boolean> {
  return !resolveEntity(accountingRegister(conn.cfg), await conn.available());
}

/** Что в такой базе есть вместо бухучёта: подсказка для отказов, ведёт к инструментам, которые там работают. */
export const TRADE_TOOLS_HINT =
  "Для Управления торговлей: остатки на складах — read.analytics.get_warehouse_stock, продажи в штуках и выручка " +
  "по регистру продаж (с розницей) — read.analytics.get_sales_register, долги клиентов и поставщикам — " +
  "read.analytics.get_partner_settlements, деньги на счетах и в кассах — read.analytics.get_cash_balance, документы — " +
  "read.document.search_documents.";

/** Текст отказа инструмента бухучёта в торговой базе. */
export const tradeRefusal = (what: string): string =>
  `${what} В этой базе нет регистра бухгалтерии «Хозрасчётный», но есть регистры оперативного учёта: похоже, это ` +
  "Управление торговлей, бухгалтерского учёта в ней нет. Если это КА или ERP, опубликуйте «Хозрасчётный» в составе " +
  `OData. ${TRADE_TOOLS_HINT}`;
