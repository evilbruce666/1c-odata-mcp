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

/** Поле УТ: есть у десятков её документов и справочников и ни у одного объекта БП 3.0 и Розницы (сверено на полных схемах). */
const UT_FIELD = "Партнер_Key";
const utShaped = new WeakMap<object, boolean>();

/** Документы и справочники устроены как в УТ: поле «Партнёр» и «Хозяйственная операция» у документа. */
async function shapedAsTrade(conn: Connection): Promise<boolean> {
  const { entities } = await conn.getMetadata();
  let shaped = utShaped.get(entities);
  if (shaped === undefined) {
    const having = (field: string, kind: RegExp) =>
      [...entities.values()].some(
        (e) => kind.test(e.entitySet) && e.properties.some((p) => p.name === field),
      );
    // Второе поле — страховка: партнёра могли добавить в доработанную Бухгалтерию, а хозяйственной операции там нет.
    shaped = having(UT_FIELD, /^(Document|Catalog)_/) && having("ХозяйственнаяОперация", /^Document_/);
    utShaped.set(entities, shaped);
  }
  return shaped;
}

/**
 * КА 2 или ERP 2: регистр бухгалтерии есть, а документы и справочники устроены как в УТ. Признак — поле «Партнёр» у
 * любого опубликованного документа или справочника и «Хозяйственная операция» у документа: при неполном составе OData он не теряется, потому что без таких
 * объектов нечего и записывать. Бухгалтерия с ним не путается: поля «Партнёр» в ней нет.
 */
export async function tradeWithAccounting(conn: Connection): Promise<boolean> {
  return !(await withoutAccounting(conn)) && (await shapedAsTrade(conn));
}

/**
 * База без бухучёта похожа на УТ — по регистрам склада и продаж или по полям документов: регистры могли не
 * опубликовать. Только для текста отказа: отчёты и запись решают по tradeWithoutAccounting и tradeWriting.
 */
export async function looksLikeTrade(conn: Connection): Promise<boolean> {
  if (await tradeWithoutAccounting(conn)) return true;
  return (await withoutAccounting(conn)) && !(await unfRetail(conn)) && (await shapedAsTrade(conn));
}

/**
 * База узнана как УТ, КА или ERP, даже если часть регистров не опубликована. По этому признаку решают и допуск к записи
 * своих справочников, и проверка их реквизитов: при разных признаках допуск открывался там, где проверка молчала.
 */
export async function tradeBase(conn: Connection): Promise<boolean> {
  return (await looksLikeTrade(conn)) || (await tradeWithAccounting(conn));
}

/** Оперативный учёт устроен как в УТ: сама УТ или КА 2 / ERP 2. Для отчётов и регистров. */
export async function tradeAccounting(conn: Connection): Promise<boolean> {
  return (await tradeWithoutAccounting(conn)) || (await tradeWithAccounting(conn));
}

/** Документы и справочники пишутся по правилам УТ: нет регистра бухгалтерии (как раньше) или это КА 2 / ERP 2. */
export async function tradeWriting(conn: Connection): Promise<boolean> {
  return (await withoutAccounting(conn)) || (await tradeWithAccounting(conn));
}

/** Документы производства, которые есть в ERP 2 и которых нет в составе живой КА 2.6.3.50. */
const ERP_MARKERS = [
  "Document_ЭтапПроизводства2_2",
  "Document_ЗаказНаПроизводство2_2",
  "Document_ЗаказНаПроизводство",
] as const;

/** ERP 2: живой базы у проекта нет, предпросмотр об этом говорит. */
export async function erpBase(conn: Connection): Promise<boolean> {
  const available = await conn.available();
  return ERP_MARKERS.some((m) => available.has(m)) && (await tradeWithAccounting(conn));
}
export const ERP_NOTE =
  "Похоже, это ERP 2. Документы продаж, закупок, склада и денег собираются так же, как в КА 2.6, где они проверены; на " +
  "живой ERP не проверялись. Сверьте предпросмотр, в первый раз лучше на копии базы.";

/** Приписка к отчётам по проводкам в КА 2 и ERP 2: без неё пустой ответ читался как «долгов нет». */
export const KA_POSTINGS_LAG =
  "КА и ERP: отчёт построен по бухгалтерским проводкам, а они появляются после отражения документов в " +
  "регламентированном учёте, поэтому свежих документов здесь может не быть. Оперативные расчёты с клиентами и " +
  "поставщиками — read.analytics.get_partner_settlements.";

const REFLECTION = "InformationRegister_ОтражениеДокументовВРеглУчете_RecordType";
/** Приписка с числом документов, которые ждут отражения: «0» значит, что проводки полны. Не прочиталось — без числа. */
export async function kaPostingsLag(conn: Connection): Promise<string> {
  if (!(await conn.available()).has(REFLECTION)) return KA_POSTINGS_LAG;
  const filter = "Active eq true and (Статус eq 'КОтражениюВРеглУчете' or Статус eq 'НеУказаныСчетаУчета')";
  try {
    const text = await conn.client.getText(`${REFLECTION}/$count?$filter=${encodeURIComponent(filter)}`);
    const waiting = Number(text.replace(/^\uFEFF/, "").trim());
    if (!text.trim() || !Number.isInteger(waiting)) return KA_POSTINGS_LAG;
    return waiting
      ? `Ждут отражения в регламентированном учёте: ${waiting} док. по всей базе — их проводок здесь нет. ${KA_POSTINGS_LAG}`
      : "КА и ERP: документов, которые ждут отражения в регламентированном учёте, нет — проводки полны.";
  } catch {
    return KA_POSTINGS_LAG;
  }
}

/** Отказ инструмента, построенного на объектах Бухгалтерии, которых в КА 2 и ERP 2 нет в самой конфигурации. */
export const kaRefusal = (what: string): string =>
  `${what} В этой базе бухгалтерский учёт есть, но документы устроены как в Управлении торговлей: похоже, это ` +
  `Комплексная автоматизация 2 или ERP 2, и таких объектов в ней нет. ${TRADE_TOOLS_HINT}`;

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
  if (await looksLikeTrade(conn)) return tradeRefusal(what);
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
  `${what} В этой базе нет регистра бухгалтерии «Хозрасчётный», а объекты — как в оперативном учёте: похоже, это ` +
  "Управление торговлей, бухгалтерского учёта в ней нет. Если это КА или ERP, опубликуйте «Хозрасчётный» в составе " +
  `OData. ${TRADE_TOOLS_HINT}`;

export const KINDS = "Catalog_ВидыНоменклатуры";
export const UNITS = "Catalog_УпаковкиЕдиницыИзмерения";

/** Схема номенклатуры УТ: у позиции есть вид номенклатуры и единица из «Упаковки и единицы измерения». */
export async function tradeNomenclatureSchema(conn: Connection, set: string): Promise<boolean> {
  const available = await conn.available();
  if (!available.has(KINDS) || !available.has(UNITS)) return false;
  const props = (await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name) ?? [];
  return props.includes("ВидНоменклатуры_Key") && props.includes("ЕдиницаИзмерения_Key");
}

/** Документ собирается по правилам Бухгалтерии 3.0, а база ею не узнана. */
export const UNKNOWN_BASE_NOTE =
  "Конфигурация базы не узнана: документ собран по правилам Бухгалтерии 3.0. Сверьте предпросмотр, в первый раз лучше " +
  "на копии базы. Если это Бухгалтерия, добавьте в «Состав OData» банковские документы — по ним она узнаётся.";

/** Семейство конфигурации: как устроены документы и справочники базы. */
export type Family = "accounting" | "trade" | "tradeAccounting" | "unf" | "unknown";

const families = new WeakMap<object, Map<string, Family>>();

/**
 * Семейство базы одним словом, для нового кода: один признак вместо сочетания предикатов выше. Считается один раз на
 * схему ($metadata) и регистр бухгалтерии: схема у логинов одной базы общая, а настройка регистра у каждого своя. accounting — по положительному признаку: регистр бухгалтерии и документы Бухгалтерии 3.0, а не «всё,
 * что не узнано»; незнакомая база — unknown.
 */
export async function familyOf(conn: Connection): Promise<Family> {
  const { entities } = await conn.getMetadata();
  const register = accountingRegister(conn.cfg).join();
  const known = families.get(entities) ?? new Map<string, Family>();
  families.set(entities, known);
  let family = known.get(register);
  if (!family) {
    if (await unfRetail(conn)) family = "unf";
    else if (await tradeWithAccounting(conn)) family = "tradeAccounting";
    else if (await looksLikeTrade(conn)) family = "trade";
    else
      family =
        !(await withoutAccounting(conn)) && ACCOUNTING_MARKERS.some((m) => entities.has(m))
          ? "accounting"
          : "unknown";
    known.set(register, family);
  }
  return family;
}
/** Документы Бухгалтерии 3.0, которых нет в УТ, КА и УНФ: банк и регламентные операции. */
const ACCOUNTING_MARKERS = [
  "Document_ПоступлениеНаРасчетныйСчет",
  "Document_СписаниеСРасчетногоСчета",
  "Document_РегламентнаяОперация",
] as const;
