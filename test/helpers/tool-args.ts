import { readFileSync } from "node:fs";
import { FAKE_FOLDER_REF } from "./fake-1c.js";
import { SNAPSHOT_REF as id } from "./metadata-snapshot.js";
import { account, inn10, inn12, ogrn, snils } from "./requisites.js";

/** Аргументы для прогона всех инструментов: по схеме из manifest.json, а что по имени не подобрать — OVERRIDES. */

export type Schema = {
  type?: string | string[];
  enum?: unknown[];
  properties?: Record<string, Schema>;
  required?: string[];
  items?: Schema;
  default?: unknown;
};
export const manifest = JSON.parse(readFileSync(new URL("../../manifest.json", import.meta.url), "utf8")) as {
  tools: Array<{ name: string; inputSchema: Schema }>;
};

export const line = { nomenclatureRef: id, quantity: 1, price: 100, vatRate: "БезНДС" };
const SETTINGS_SCOPE = {
  organizationRef: id,
  counterpartyRef: id,
  contractRef: id,
  settlementKind: "РасчетыВВалютеРегламентированногоУчета",
};
// Запись регистра в подделке уже есть, версии у регистра нет — правка «одним пользователем».
const SETTINGS_UPDATE = { mode: "update", singleWriter: true, accounts: { customerSettlement: id } };

/** Аргументы, которые не подобрать по имени поля. Новый инструмент обычно сюда не нужен. */
/** Вымышленные реквизиты с верными разрядами: на них схема запросов доходит до конца, а не до первого отказа. */
const REQUISITES = {
  inn: inn10(1),
  kpp: "980001001",
  ogrn: ogrn(1),
  registrationDate: "2026-01-01",
  prefix: "ТТ",
  taxAuthority: "9800",
  taxRegistrationDate: "2026-01-01",
  oktmo: "99000001",
  okato: "99000",
  okpo: "00000019",
  okopf: "12300",
  okfs: "16",
  okved: "62.01",
  phone: "+79000000001",
  email: "a@example.com",
};
const PERSON = {
  birthDate: "1990-01-01",
  inn: inn12(1),
  snils: snils(1),
  phone: "+79000000001",
  email: "a@example.com",
};
export const OVERRIDES: Record<string, Record<string, unknown>> = {
  "write.document.create_correction": {
    basisRef: id,
    reason: "mistake",
    lines: [{ lineNumber: 1, price: 5 }],
  },
  "write.sales.create_commission_report": {
    principalRef: id,
    rewardPercent: 10,
    rewardAmount: undefined,
    lines: undefined,
    from: undefined,
    to: undefined,
    date: undefined,
  },
  // В схеме они необязательны (в УТ бывают операции без контрагента), в Бухгалтерии — обязательны.
  "write.money.create_payment": { counterpartyRef: id, contractRef: id },
  // Товары (lines) или услуги (services) — одно из двух; услуги проверяет test/purchase-services.test.ts.
  "write.purchase.create_purchase": { lines: [line], services: undefined },
  // Строки со счётом затрат; разбор аналитики — test/advance-report.test.ts.
  "write.money.create_advance_report": {
    expenses: [
      {
        content: "Тест",
        amount: 100,
        expenseAccount: "26",
        documentNumber: "1",
        documentDate: "2026-12-01",
      },
    ],
  },
  // Аналитику затрат разбирает test/requisition.test.ts; здесь — счёт без субконто подделки.
  "write.warehouse.create_requisition": { expenseAccount: "26", costItem: undefined, itemGroup: undefined },
  // Получатель — контрагент; подотчётному лицу (person) — test/accountable.test.ts.
  "write.money.create_payout_order": {
    counterpartyRef: id,
    recipientText: "Тест",
    person: undefined,
    personBankAccount: undefined,
  },
  // groups — вместо group, не вместе с ним: список групп проверяют test/stock.test.ts и test/items.test.ts.
  "read.analytics.get_warehouse_stock": { warehouses: [id], groups: undefined },
  "read.analytics.get_open_supplier_orders": { warehouses: [id], partners: [id] },
  "read.analytics.get_open_customer_orders": { warehouses: [id], partners: [id] },
  // Массив ссылок с минимумом одного элемента — подобрать по имени нельзя.
  "read.analytics.get_last_purchase_prices": { items: [id] },
  "read.analytics.get_sales_register": {
    warehouses: [id],
    groups: undefined,
    managers: [id],
    departments: [id],
  },
  // Массивы ссылок с минимумом одного элемента — подобрать по имени нельзя.
  "read.catalog.list_users": { refs: [id] },
  // Отборы warehouses/managers/partners — только для УТ (в Бухгалтерии отказ): здесь схема Бухгалтерии.
  "read.analytics.get_sales_report": {
    groupBy: ["department"],
    departments: [id],
  },
  "read.analytics.get_purchases_report": {
    groupBy: ["partner"],
    warehouses: [id],
    departments: [id],
    managers: [id],
    partners: [id],
    // Одна ссылка в отборе и исключении — отказ, groups — вместо group, свёртка — только с itemGroup: sales-report.test.
    excludeWarehouses: undefined,
    excludeDepartments: undefined,
    excludeManagers: undefined,
    excludePartners: undefined,
    group: undefined,
    groups: undefined,
    itemGroupLevel: undefined,
  },
  "read.catalog.list_items": { groups: undefined },
  // Механизм — явно: синтетические записи есть в обоих регистрах цен.
  "read.analytics.get_prices": {
    items: [id],
    priceKinds: [id],
    groups: undefined,
    asOf: "2026-01-01",
    mechanism: "legacy",
  },
  "write.pricing.create_price_setting": {
    priceKind: id,
    lines: [{ itemRef: id, price: 100 }],
    mechanism: "legacy",
  },
  "read.analytics.get_partner_settlements": {
    partner: id,
    managers: [id],
    schedule: "month",
    horizon: "2027-01-31",
  },
  // Окно после синтетической даты регистрации и без regime: читаются режим, журнал, уведомления и расчёт.
  "read.accounting.get_tax_calendar": { from: "2027-01-01", to: "2027-04-30", regime: undefined },
  "read.schema.read_register": {
    register: "InformationRegister_НастройкиСистемыНалогообложения",
    select: ["Period"],
    filters: undefined,
    orderBy: "Period",
  },
  // table — имя табличной части из документа, а не произвольная строка.
  "read.document.get_document": { entitySet: "Document_РеализацияТоваровУслуг", ref: id, table: "Товары" },
  "read.document.search_documents": { entitySet: "Document_РеализацияТоваровУслуг" },
  "read.accounting.get_document_postings": {
    documentEntity: "Document_РеализацияТоваровУслуг",
    documentRef: id,
  },
  "read.audit.get_document_history": { documentEntity: "Document_РеализацияТоваровУслуг", documentRef: id },
  "read.analytics.get_deal_history": { contractRef: id },
  "write.counterparty.update_counterparty": { ref: id, name: "Тест" },
  "write.catalog.update_nomenclature": { ref: id, name: "Тест" },
  "read.schema.describe_entity": { entitySet: "Catalog_Контрагенты" },
  "write.document.post_document": { entitySet: "Document_РеализацияТоваровУслуг", ref: id },
  // Справочник, который запись в УТ не создаёт: пометка контрагентов и партнёров в УТ разрешена (TRADE_WRITE).
  "write.entity.mark_for_deletion": { entitySet: "Catalog_Склады", ref: id },
  "write.counterparty.create_partner": { relations: ["client"] },
  "write.entity.update_entity": {
    entitySet: "Catalog_Контрагенты",
    ref: id,
    fields: { Комментарий: "тест" },
  },
  "write.entity.create_folder": { entitySet: "Catalog_Контрагенты", name: "Тест" },
  // Не в себя: это отказ. Папка назначения — группа, чтобы проверились и запросы проверки родителя.
  "write.entity.move_to_folder": { entitySet: "Catalog_Контрагенты", ref: id, folder: FAKE_FOLDER_REF },
  "write.document.update_document_lines": {
    entitySet: "Document_РеализацияТоваровУслуг",
    ref: id,
    lines: [line],
  },
  "write.document.add_document_line": { entitySet: "Document_РеализацияТоваровУслуг", ref: id, line },
  "write.document.remove_document_line": {
    entitySet: "Document_РеализацияТоваровУслуг",
    ref: id,
    lineNumber: 1,
  },
  "write.document.copy_document": { entitySet: "Document_СчетНаОплатуПокупателю", ref: id },
  "write.warehouse.create_transfer": {
    fromWarehouse: "Synthetic",
    toWarehouse: "Synthetic",
    lines: [{ nomenclatureRef: id, quantity: 1, price: 100 }],
  },
  "write.warehouse.create_assembly": {
    kitRef: id,
    quantity: 1,
    components: [{ nomenclatureRef: id, quantity: 2 }],
  },
  "write.catalog.create_customs_declaration": { number: "10702070/171226/0000001/001" },
  "read.schema.read_catalog": {
    catalog: "Catalog_Валюты",
    select: ["Ref_Key", "Description"],
    orderBy: "Description",
    filters: undefined,
  },
  "write.catalog.create_person": { ...PERSON, fullName: "Тестов Тест Тестович" },
  "write.catalog.update_person": { ...PERSON, ref: id, fullName: "Тестов Тест Тестович" },
  "write.organization.create_organization": {
    ...REQUISITES,
    type: "legal",
    name: "Тест",
    personRef: undefined,
  },
  "write.organization.update_organization": { ...REQUISITES, organization: id },
  "write.organization.create_bank_account": {
    organization: id,
    accountNumber: account(1, "049876543"),
    bik: "049876543",
    bankDetails: { name: "Тест" },
  },
  "write.organization.update_bank_account": {
    ref: id,
    label: "Тест",
    bik: undefined,
    bankDetails: undefined,
  },
  "write.catalog.create_cash_desk": { organization: id, name: "Тест" },
  "write.catalog.create_delivery_point": { counterpartyRef: id, address: "Тест" },
  "write.organization.set_responsible_person": {
    organization: id,
    role: "director",
    personRef: id,
    from: "2026-01-01",
  },
  "write.catalog.create_characteristic": { nomenclatureRef: id, name: "42" },
  "write.money.create_debt_adjustment": {
    operation: "offset",
    debtor: { counterpartyRef: id, lines: [{ contractRef: id, amount: 1 }] },
    creditor: { counterpartyRef: id, lines: [{ contractRef: id, amount: 1 }] },
  },
  "write.warehouse.create_opening_stock": {
    warehouse: id,
    date: "2026-01-31",
    lines: [{ nomenclatureRef: id, quantity: 1, amount: 1 }],
  },
  "write.money.create_opening_cash": {
    place: "cash",
    date: "2026-01-31",
    lines: [{ account: id, amount: 1 }],
  },
  "write.money.create_opening_settlements": {
    balance: "customer_debt",
    date: "2026-01-31",
    lines: [{ contractRef: id, amount: 1 }],
  },
  "write.warehouse.create_inventory": {
    lines: [{ nomenclatureRef: id, accountingQuantity: 0, factQuantity: 1, price: 100 }],
  },
  "write.sales.create_services_act": {
    counterpartyRef: id,
    nomenclatureGroupRef: id,
    lines: [{ name: "Тест", quantity: 1, price: 100, nomenclatureRef: id, vatRate: "БезНДС" }],
  },
  "write.money.create_bank_writeoff": { operationKind: "КомиссияБанка", amount: 1 },
  "write.money.create_cash_payment": { operationKind: "ОплатаПоставщику", amount: 1 },
  "write.document.apply_bank_settlement_settings": {
    entitySet: "Document_ПоступлениеНаРасчетныйСчет",
    ref: id,
    contractRef: id,
    side: "customer",
    expectedDataVersion: "AAAAAAAAAAA=",
  },
  "write.document.align_bank_payment_amounts": {
    entitySet: "Document_ПоступлениеНаРасчетныйСчет",
    ref: id,
    expectedDataVersion: "AAAAAAAAAAA=",
  },
  "write.counterparty.set_group": {
    ref: id,
    subjectKind: "counterparty",
    parentRef: "00000000-0000-0000-0000-000000000000",
    expectedDataVersion: "AAAAAAAAAAA=",
  },
  "write.counterparty.create_group": { name: "Тест", parentRef: "00000000-0000-0000-0000-000000000000" },
  "read.accounting.get_settlement_settings": { ...SETTINGS_SCOPE, scope: "contract" },
  "read.accounting.get_contract_settlement_settings": SETTINGS_SCOPE,
  "write.accounting.set_settlement_settings": { ...SETTINGS_SCOPE, ...SETTINGS_UPDATE, scope: "contract" },
  "write.accounting.set_contract_settlement_settings": { ...SETTINGS_SCOPE, ...SETTINGS_UPDATE },
  "write.operation.status": { operationId: "00000000-0000-4000-8000-000000000000" },
};

/** Значение аргумента по имени и схеме поля. */
export function valueFor(name: string, s: Schema): unknown {
  if (s.enum?.length) return s.enum[0];
  if (name === "lines") return [line];
  if (name === "line") return line;
  if (/Ref$|^ref$/.test(name)) return id;
  if (name === "month") return "2026-09";
  if (/^(from|date|asOf|incomingDate|arrivalDate|shipDate)$/.test(name)) return "2026-09-01";
  if (name === "to") return "2026-09-30";
  if (name === "accountNumber") return "40702810000000000001";
  if (name === "bik") return "044525225";
  if (name === "accounts") return { customerSettlement: id };
  if (name === "expectedDataVersion") return "AAAAAAAAAAA=";
  if (name === "fields") return { Комментарий: "тест" };
  const type = Array.isArray(s.type) ? s.type[0] : s.type;
  if (type === "number" || type === "integer") return 1;
  if (type === "boolean") return false;
  if (type === "array") return [];
  if (type === "object") return {};
  return name === "account" ? "62" : "Тест";
}

/** `optional` — заполнить и необязательные аргументы (фильтры, суммы), кроме выбора базы и организации. */
export function argsFor(
  tool: { name: string; inputSchema: Schema },
  optional = false,
): Record<string, unknown> {
  const props = tool.inputSchema.properties ?? {};
  const args: Record<string, unknown> = {};
  const names = optional
    ? Object.keys(props).filter((n) => !["database", "organization", "operationId", "confirm"].includes(n))
    : (tool.inputSchema.required ?? []);
  for (const name of names) args[name] = valueFor(name, props[name] ?? {});
  Object.assign(args, OVERRIDES[tool.name]);
  if (tool.name.startsWith("write.") && "confirm" in props) args.confirm = false;
  return args;
}

/** УТ и КА: что нужно документу, чтобы дойти до предпросмотра. Без этого прогоны проверяли там лишь четверть записи. */
const stockLine = { nomenclatureRef: id, quantity: 1, price: 100 };
const client = {
  counterpartyRef: id,
  contractRef: id,
  agreementRef: id,
  warehouse: id,
  vatTaxation: "ПродажаНеОблагаетсяНДС",
  lines: [line],
};
const { warehouse: _warehouse, ...clientServices } = client;
const SECOND = "33333333-3333-4333-8333-333333333333";
const moneyOf = (operationKind: string, more: Record<string, unknown> = {}) => ({
  operationKind,
  amount: 1,
  cashflowItemRef: id,
  ...more,
});
const party = { counterpartyRef: id, contractRef: id };
export const TRADE_CASES: Record<string, Record<string, unknown>> = {
  "write.sales.create_shipment": client,
  "write.sales.create_customer_order": client,
  "write.sales.create_act": clientServices,
  "write.warehouse.create_return_from_customer": { ...client, basisRef: id },
  "write.warehouse.create_return_to_supplier": {
    ...party,
    agreementRef: id,
    warehouse: id,
    basisRef: id,
    lines: [line],
  },
  "write.warehouse.create_transfer": { fromWarehouse: id, toWarehouse: SECOND, lines: [stockLine] },
  "write.warehouse.create_surplus": { priceKind: id, incomeItem: id, warehouse: id, lines: [stockLine] },
  "write.warehouse.create_writeoff": { expenseItem: id, warehouse: id, lines: [stockLine] },
  "write.money.create_payment": moneyOf("ПоступлениеОплатыОтКлиента", party),
  "write.money.create_bank_writeoff": moneyOf("ОплатаПоставщику", party),
  "write.money.create_cash_receipt": moneyOf("ПоступлениеОплатыОтКлиента", party),
  "write.money.create_cash_payment": moneyOf("ОплатаПоставщику", party),
  "write.money.create_payment_request": {
    operationKind: "ОплатаПоставщику",
    amount: 1,
    cashflowItem: id,
    ...party,
    payForm: "bank",
  },
  "write.counterparty.create_counterparty": { name: "Тест", partnerRef: id, legalType: "ЮридическоеЛицо" },
  "write.catalog.create_nomenclature": { name: "Тест", kind: id, vatRate: id },
};

/** Розница: склад обязателен, договор — по роли контрагента, ставки и тип номенклатуры — из справочников. */
const retailParty = { counterpartyRef: id, contractRef: id, warehouse: id, lines: [line] };
export const RETAIL_CASES: Record<string, Record<string, unknown>> = {
  "write.sales.create_invoice": { counterpartyRef: id, contractRef: id, lines: [line] },
  "write.sales.create_shipment": retailParty,
  "write.sales.create_customer_order": retailParty,
  "write.purchase.create_purchase": retailParty,
  "write.purchase.create_supplier_invoice": { counterpartyRef: id, contractRef: id, lines: [line] },
  "write.purchase.create_supplier_order": retailParty,
  "write.warehouse.create_return_from_customer": retailParty,
  "write.warehouse.create_return_to_supplier": retailParty,
  "write.warehouse.create_surplus": { warehouse: id, lines: [stockLine] },
  "write.warehouse.create_writeoff": { warehouse: id, lines: [stockLine] },
};
const RETAIL_RATES: Array<[string, number]> = [
  ["БезНДС", 0],
  ["Нулевая", 0],
  ["Пониженная", 10],
  ["Общая", 20],
  ["Общая", 22],
];
export const retailData =
  (tool: string) =>
  (q: { base: string; fn?: string }): Record<string, unknown>[] | undefined => {
    if (q.fn) return undefined;
    if (q.base === "Catalog_СтавкиНДС")
      return RETAIL_RATES.map(([kind, rate], i) => ({
        Ref_Key: `44444444-0000-4000-8000-00000000000${i}`,
        Description: `${kind} ${rate}`,
        ВидСтавкиНДС: kind,
        Ставка: rate,
      }));
    if (q.base === "Catalog_Номенклатура")
      return [
        { Ref_Key: id, Description: "Товар", IsFolder: false, DeletionMark: false, ТипНоменклатуры: "Запас" },
      ];
    if (q.base === "Catalog_ДоговорыКонтрагентов")
      return [
        {
          Ref_Key: id,
          Description: "Договор",
          ВидДоговора: /purchase|to_supplier/.test(tool) ? "СПоставщиком" : "СПокупателем",
          Организация_Key: id,
          Недействителен: false,
        },
      ];
    return undefined;
  };
