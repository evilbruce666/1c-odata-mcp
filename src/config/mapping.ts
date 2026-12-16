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
