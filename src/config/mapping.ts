/**
 * Маппинг бизнес-понятий на объекты 1С:Бухгалтерия предприятия 3.0 (и имена Управления торговлей 11 там, где
 * документ называется иначе).
 *
 * Это «ожидаемые» имена. Реальные имена объектов берутся из $metadata
 * при старте; если объект из этого списка не найден в базе, инструмент
 * сообщит об этом понятно, а не упадёт. Кандидаты перечислены по
 * убыванию вероятности — выбирается первый, присутствующий в карте.
 */

export const CATALOGS = {
  counterparties: ["Catalog_Контрагенты"],
  nomenclature: ["Catalog_Номенклатура"],
  organizations: ["Catalog_Организации"],
  contracts: ["Catalog_ДоговорыКонтрагентов", "Catalog_Договоры"],
  warehouses: ["Catalog_Склады", "Catalog_СкладыМеста"],
  bankAccounts: ["Catalog_БанковскиеСчета"],
  currencies: ["Catalog_Валюты"],
  priceTypes: ["Catalog_ТипыЦенНоменклатуры", "Catalog_ТипыЦен"],
  cashflowItems: ["Catalog_СтатьиДвиженияДенежныхСредств"],
  physicalPersons: ["Catalog_ФизическиеЛица"],
  nomenclatureGroups: ["Catalog_НоменклатурныеГруппы"],
} as const;

export const DOCUMENTS = {
  sales: ["Document_РеализацияТоваровУслуг", "Document_РеализацияТоваровИУслуг"],
  customerInvoice: [
    "Document_СчетНаОплатуПокупателю",
    "Document_СчетПокупателю",
    "Document_СчетНаОплатуКлиенту",
  ],
  // Имена Управления торговлей — после имён БП: в одной базе выбирается первое опубликованное.
  purchases: [
    "Document_ПоступлениеТоваровУслуг",
    "Document_ПоступлениеТоваровИУслуг",
    "Document_ПриобретениеТоваровУслуг",
  ],
  supplierInvoice: ["Document_СчетНаОплатуПоставщика"],
  bankIn: ["Document_ПоступлениеНаРасчетныйСчет", "Document_ПоступлениеБезналичныхДенежныхСредств"],
  bankOut: ["Document_СписаниеСРасчетногоСчета", "Document_СписаниеБезналичныхДенежныхСредств"],
  paymentOrder: ["Document_ПлатежноеПоручение"],
  cashIn: ["Document_ПриходныйКассовыйОрдер"],
  cashOut: ["Document_РасходныйКассовыйОрдер"],
  cardPayment: ["Document_ОплатаПлатежнойКартой"],
  // Подотчёт и материалы на затраты (Бухгалтерия).
  advanceReport: ["Document_АвансовыйОтчет"],
  requisition: ["Document_ТребованиеНакладная"],
  // Счета-фактуры (фаза 3) — создаются на основании реализации/поступления.
  issuedInvoice: ["Document_СчетФактураВыданный"],
  commissionReport: ["Document_ОтчетКомитентуОПродажах"],
  receivedInvoice: ["Document_СчетФактураПолученный"],
  // Акт об оказании услуг (фаза 4) — доходы/расходы по номенклатурной группе.
  servicesAct: ["Document_АктОбОказанииПроизводственныхУслуг"],
  // Товарные складские документы (фаза 1).
  returnFromCustomer: ["Document_ВозвратТоваровОтПокупателя", "Document_ВозвратТоваровОтКлиента"],
  returnToSupplier: ["Document_ВозвратТоваровПоставщику"],
  transfer: ["Document_ПеремещениеТоваров"],
  surplus: ["Document_ОприходованиеТоваров", "Document_ОприходованиеИзлишковТоваров"],
  writeoff: ["Document_СписаниеТоваров", "Document_СписаниеНедостачТоваров"],
  inventory: ["Document_ИнвентаризацияТоваровНаСкладе", "Document_ПересчетТоваров"],
  // Цены, заказы и заявки на расходование — для поиска; запись цен — свой инструмент (write.pricing).
  priceSetting: ["Document_УстановкаЦенНоменклатуры"],
  customerOrder: ["Document_ЗаказКлиента", "Document_ЗаказПокупателя"],
  supplierOrder: ["Document_ЗаказПоставщику"],
  paymentRequest: ["Document_ЗаявкаНаРасходованиеДенежныхСредств"],
} as const;

/**
 * Имена документов Управления торговлей в DOCUMENTS: для чтения (поиск, история, свежесть). Запись собирает
 * документы Бухгалтерии, поэтому берёт только WRITE_DOCUMENTS: иначе в КА/ERP с Хозрасчётным запись подставила бы
 * документ УТ с полями БП (предпросмотр выглядел рабочим, 1С отвергала запрос).
 */
/**
 * Документы 1С:Розница 3.0 и УНФ по видам поиска (read.document.search_documents) и свежести данных. Только для
 * списков документов, не для сумм: расходная и приходная накладные УНФ многооперационные (продажа и возврат
 * поставщику в одном виде документа), суммы продаж и закупок в Рознице берутся из регистров. В виде — все
 * опубликованные документы, а не первый, как в DOCUMENTS: розничная продажа — это и чеки, и отчёты о розничных продажах.
 */
export const UNF_DOCUMENTS = {
  sales: [
    "Document_РасходнаяНакладная",
    "Document_ОтчетОРозничныхПродажах",
    "Document_ЧекККМ",
    "Document_ЧекККМВозврат",
  ],
  customer_invoices: ["Document_СчетНаОплату"],
  purchases: ["Document_ПриходнаяНакладная"],
  supplier_invoices: ["Document_СчетНаОплатуПоставщика"],
  bank: ["Document_ПоступлениеНаСчет", "Document_РасходСоСчета", "Document_ПлатежноеПоручение"],
  cash: ["Document_ПоступлениеВКассу", "Document_РасходИзКассы"],
  vat_invoices: ["Document_СчетФактура", "Document_СчетФактураПолученный"],
  warehouse: [
    "Document_ПеремещениеЗапасов",
    "Document_ОприходованиеЗапасов",
    "Document_СписаниеЗапасов",
    "Document_ИнвентаризацияЗапасов",
  ],
  prices: [],
  orders: ["Document_ЗаказПокупателя", "Document_ЗаказПоставщику"],
  payment_requests: [],
} as const;

/**
 * Деньги в Рознице 3.0 и УНФ по документам — для движения денег (get_cashflow), как банк и касса в БП: приход —
 * поступление на счёт и в кассу, расход — расход со счёта и из кассы. Выручка, которая ещё лежит в кассе ККМ, документами
 * не видна, пока её не перенесли в кассу (поступление в кассу «Розничная выручка»).
 */
export const UNF_MONEY = {
  in: ["Document_ПоступлениеНаСчет", "Document_ПоступлениеВКассу"],
  out: ["Document_РасходСоСчета", "Document_РасходИзКассы"],
} as const;

/**
 * Накладные Розницы 3.0 и УНФ для сумм по документам (get_sales_breakdown, get_purchases_breakdown): вид документа
 * многооперационный, сумма — только своей операции (продажа покупателю, поступление от поставщика).
 */
export const UNF_INVOICES = {
  sales: { set: "Document_РасходнаяНакладная", operation: "ПродажаПокупателю" },
  purchases: { set: "Document_ПриходнаяНакладная", operation: "ПоступлениеОтПоставщика" },
} as const;

/** Чеки — только по явному виду: в сети их сотни тысяч, поиск «по всем видам» без них держит прежнее число запросов. */
export const UNF_ONLY_EXPLICIT: ReadonlySet<string> = new Set(["Document_ЧекККМ", "Document_ЧекККМВозврат"]);

/** Виды документов свежести данных в Рознице и УНФ: продажи (накладные и розница), закупки, банк, касса. */
export const UNF_FRESHNESS = [
  "Document_РасходнаяНакладная",
  "Document_ОтчетОРозничныхПродажах",
  "Document_ПриходнаяНакладная",
  "Document_ПоступлениеНаСчет",
  "Document_РасходСоСчета",
  "Document_ПоступлениеВКассу",
  "Document_РасходИзКассы",
  "Document_СчетФактура",
] as const;

export const TRADE_DOCUMENT_NAMES: ReadonlySet<string> = new Set([
  "Document_СчетНаОплатуКлиенту",
  "Document_ПриобретениеТоваровУслуг",
  "Document_ПоступлениеБезналичныхДенежныхСредств",
  "Document_СписаниеБезналичныхДенежныхСредств",
  "Document_ВозвратТоваровОтКлиента",
  "Document_ОприходованиеИзлишковТоваров",
  "Document_СписаниеНедостачТоваров",
  "Document_ПересчетТоваров",
]);

export const WRITE_DOCUMENTS = Object.fromEntries(
  Object.entries(DOCUMENTS).map(([kind, names]) => [kind, names.filter((n) => !TRADE_DOCUMENT_NAMES.has(n))]),
) as unknown as { readonly [K in keyof typeof DOCUMENTS]: readonly string[] };

export const REGISTERS = {
  /** Регистр бухгалтерии (главная книга) — сальдо/обороты по счетам. */
  accounting: ["AccountingRegister_Хозрасчетный"],
  /** Остатки товаров по складам. */
  stock: ["AccumulationRegister_ТоварыНаСкладах", "AccumulationRegister_ТоварыОрганизаций"],
  /** Периодический регистр: директор/гл.бухгалтер/кассир организации (может быть не опубликован). */
  responsiblePersons: [
    "InformationRegister_ОтветственныеЛицаОрганизаций",
    "InformationRegister_ОтветственныеЛицаОрганизации",
  ],
  /** Настройка счетов расчётов и авансов: организация + контрагент + договор + вид расчётов. */
  settlementAccounts: ["InformationRegister_СчетаУчетаРасчетовСКонтрагентами"],
  /** Режим налогообложения по периодам; в «Составе OData» — «Система налогообложения» (часто не опубликован). */
  taxSettings: ["InformationRegister_НастройкиСистемыНалогообложения"],
  /** КА, ERP: объект и ставка УСН — отдельно от системы налогообложения. */
  usnSettings: ["InformationRegister_НастройкиУчетаУСН"],
  vatSettings: ["InformationRegister_НастройкиУчетаНДС"],
  vatOnUsnSettings: ["InformationRegister_НастройкиУчетаНДСПриУСН"],
  profitTaxSettings: ["InformationRegister_НастройкиУчетаНалогаНаПрибыль"],
  accountingPolicy: ["InformationRegister_УчетнаяПолитикаБухУчета"],
  financialPolicy: ["InformationRegister_УчетнаяПолитикаФинансовогоУчета"],
  /** КА, ERP: счета учёта групп финансового учёта. */
  reflectionAccounts: ["InformationRegister_ПорядокОтраженияНаСчетахУчета"],
  /** Расчёт налога УСН по кварталам, плоские записи: объект налогообложения, когда настройки не опубликованы. */
  usnCalculation: ["InformationRegister_РасчетНалогаУСН_RecordType"],
  /** Книги доходов — для порога НДС на УСН (виртуальная таблица Turnovers). */
  usnIncomeBook: ["AccumulationRegister_КнигаУчетаДоходовИРасходов"],
  patentIncomeBook: ["AccumulationRegister_КнигаУчетаДоходовПатент"],
  /** Начисления на единый налоговый счёт со сроками уплаты (плоские записи). */
  taxAccruals: ["InformationRegister_РасчетНачисленияНалоговНаЕНС_RecordType"],
} as const;

/** Получение и прекращение патентов: даты действия каждого патента. */
export const TAX_PATENT_DOCUMENTS = ["Document_ОперацияСПатентом"] as const;
/** Журнал подготовленных отчётов и уведомления об исчисленных суммах. */
export const TAX_REPORTS = ["Document_РегламентированныйОтчет"] as const;
export const TAX_NOTICES = ["Document_УведомлениеОбИсчисленныхСуммахНалогов"] as const;
/** Начисление зарплаты: признак работодателя для отчётов за сотрудников. */
export const PAYROLL_DOCUMENTS = ["Document_НачислениеЗарплаты"] as const;

/**
 * Префиксы счетов плана счетов БП 3.0 для аналитики через регистр Хозрасчетный.
 * Берётся как startswith(Code, prefix) — покрывает все субсчета группы.
 */
export const ACCOUNT_PREFIX = {
  receivables: ["62"], // расчёты с покупателями (дебиторка = Dr)
  payables: ["60"], // расчёты с поставщиками (кредиторка = Cr)
  inventory: ["41", "10", "43"], // товары / материалы / готовая продукция
  cash: ["50", "51", "52", "55", "57"], // касса / р/с / валютные / спецсчета / переводы в пути
  revenue: ["90.01"], // выручка
} as const;

/** Общие поля документов БП 3.0 (для $select и нормализации). */
export const DOC_FIELDS = {
  ref: "Ref_Key",
  number: "Number",
  date: "Date",
  posted: "Posted",
  deletionMark: "DeletionMark",
  amount: "СуммаДокумента",
  counterparty: "Контрагент_Key",
  organization: "Организация_Key",
} as const;

/** Поля справочника контрагентов. */
export const COUNTERPARTY_FIELDS = {
  ref: "Ref_Key",
  name: "Description",
  code: "Code",
  inn: "ИНН",
  kpp: "КПП",
  fullName: "НаименованиеПолное",
  isFolder: "IsFolder",
} as const;

/** Возвращает первое имя-кандидата, присутствующее в карте сущностей. */
export function resolveEntity(
  candidates: readonly string[],
  available: ReadonlySet<string>,
): string | undefined {
  return candidates.find((name) => available.has(name));
}
