import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeSchema, FAKE_FOLDER_REF } from "./helpers/fake-1c.js";
import { COMPAT_RUN, SNAPSHOT_REF as id, bp30Metadata } from "./helpers/metadata-snapshot.js";
import { DOCUMENTS } from "../src/config/mapping.js";
import { account, inn10, inn12, ogrn, snils } from "./helpers/requisites.js";

/**
 * Все инструменты против «поддельной 1С» на снимке схемы БП 3.0 (test/helpers/fake-1c.ts):
 * чтение — как есть, запись — в режиме предпросмотра. Ни один запрос не должен обращаться к
 * полю, объекту или значению перечисления, которых нет в типовой конфигурации.
 *
 * Бюджет запросов: число обращений к 1С на каждый инструмент сверяется с
 * test/fixtures/request-budget.json. Больше нормы — тест падает (на облачной 1С каждый запрос —
 * около секунды). Если рост осознанный, обновите норму: UPDATE_REQUEST_BUDGET=1 npx vitest run test/fake-1c.test.ts
 */

const BUDGET_FILE = new URL("./fixtures/request-budget.json", import.meta.url);
const budget: Record<string, number> = existsSync(BUDGET_FILE)
  ? (JSON.parse(readFileSync(BUDGET_FILE, "utf8")) as Record<string, number>)
  : {};
const measured: Record<string, number> = {};

type Schema = {
  type?: string | string[];
  enum?: unknown[];
  properties?: Record<string, Schema>;
  required?: string[];
  items?: Schema;
  default?: unknown;
};
const manifest = JSON.parse(readFileSync(new URL("../manifest.json", import.meta.url), "utf8")) as {
  tools: Array<{ name: string; inputSchema: Schema }>;
};

const line = { nomenclatureRef: id, quantity: 1, price: 100, vatRate: "БезНДС" };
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
const OVERRIDES: Record<string, Record<string, unknown>> = {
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
function valueFor(name: string, s: Schema): unknown {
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
function argsFor(tool: { name: string; inputSchema: Schema }, optional = false): Record<string, unknown> {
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

/**
 * Потолок ответа инструмента в символах. Клиенты обрезают или отвергают большие ответы (Claude Code —
 * около 25 тыс. токенов; русский JSON — примерно 2–3 символа на токен). Большой отчёт — давайте сводку
 * и подробности по фильтру.
 */
const MAX_RESPONSE_CHARS = 50_000;

/**
 * Инструменты, которым синтетических данных подделки мало для успешного ответа (ошибка — по
 * бизнес-логике, а не из-за схемы). Нарушения схемы проверяются и для них.
 */
const EXPECTED_ERRORS: Record<string, string> = {
  // В синтетике сумма документа 0 — выравнивать не по чему; схема чтения документа проверяется.
  "write.document.align_bank_payment_amounts": "Сумма документа не заполнена",
  // Соглашения есть только в УТ, КА и ERP: на снимке Бухгалтерии — отказ с объяснением.
  "write.catalog.create_agreement": "соглашения есть в Управлении торговлей",
  "write.counterparty.create_partner": "партнёры есть в Управлении торговлей",
  // Заявка на расходование — документ УТ: в Бухгалтерии — отказ с указанием платёжного поручения.
  "write.money.create_payment_request": "Заявка на расходование — документ Управления торговлей",
  "write.sales.create_customer_order": "документ Управления торговлей",
  "write.purchase.create_supplier_order": "документ Управления торговлей",
  // В синтетике у всех объектов одна ссылка: комплект совпал с комплектующим. Тело — test/assembly.test.ts.
  "write.warehouse.create_assembly": "своим комплектующим",
  // Снимок Бухгалтерии: сделок там нет. Запись — test/deals.test.ts.
  "write.crm.create_deal": "есть в Комплексной автоматизации",
  "write.crm.move_deal": "есть в Комплексной автоматизации",
  "write.crm.update_deal": "есть в Комплексной автоматизации",
  // Синтетика: продаж комитента нет, обороты нулевые. Тела — test/commission.test.ts и test/trade-docs.test.ts.
  "write.sales.create_commission_report": "нет продаж без отчёта",
  "write.counterparty.create_reconciliation_act": "сверять нечего",
  // Тело — test/accounting-correction.test.ts.
  "write.document.create_correction": "синтетическое основание не проходит проверки",
  // Организацию в Бухгалтерии заводит помощник 1С. Тела — test/organization-write.test.ts.
  "write.organization.create_organization": "В Бухгалтерии и Рознице организацию заводит помощник 1С",
  "write.organization.update_organization": "В Бухгалтерии и Рознице организацию заводит помощник 1С",
  "write.organization.create_bank_account": "В Бухгалтерии и Рознице организацию заводит помощник 1С",
  "write.organization.update_bank_account": "В Бухгалтерии и Рознице организацию заводит помощник 1С",
  "write.organization.set_responsible_person": "В Бухгалтерии и Рознице организацию заводит помощник 1С",
  "write.catalog.create_warehouse": "Здесь заведите элемент в 1С",
  "write.catalog.create_cash_desk": "Здесь заведите элемент в 1С",
  "write.catalog.create_nomenclature_kind": "Здесь заведите элемент в 1С",
  "write.catalog.create_delivery_point": "Точки доставки есть только в Управлении торговлей",
  "write.catalog.create_person": "уже есть",
  "write.catalog.update_person": "уже есть",
  // Снимок Бухгалтерии: характеристик там нет — отказ с заменой.
  "write.catalog.create_characteristic": "характеристик номенклатуры нет",
  // Синтетика отвечает строкой на любой отбор: номер «уже есть». Тело — test/supplier-catalogs.test.ts.
  "write.catalog.create_customs_declaration": "уже есть в справочнике",
  // Синтетический договор — без вида: зачёт только по договорам с покупателем и поставщиком. Тело —
  // test/debt-adjustment.test.ts.
  "write.money.create_debt_adjustment": "нужен договор с покупателем или с поставщиком",
  // Бухгалтерия — отказ с заменой. Тело — test/opening-settlements.test.ts.
  "write.money.create_opening_settlements": "Помощник ввода остатков",
  "write.warehouse.create_opening_stock": "Помощник ввода остатков",
  "write.money.create_opening_cash": "Помощник ввода остатков",
};

afterEach(() => {
  vi.unstubAllGlobals();
});

type Tools = Record<
  string,
  {
    inputSchema?: { parse: (a: unknown) => Record<string, unknown> };
    outputSchema?: {
      safeParse: (a: unknown) => { success: boolean; error?: { issues: unknown } };
    };
    handler: (
      a: Record<string, unknown>,
      e: unknown,
    ) => Promise<{ isError?: boolean; content?: { text?: string }[]; structuredContent?: unknown }>;
  }
>;

/**
 * Инструменты другой конфигурации гоняются на её снимке: в БП 3.0 регистра «Товары на складах» нет, там проверяется
 * только отказ (тест ниже).
 */
const TOOL_SCHEMA: Record<string, FakeSchema> = {
  "read.analytics.get_warehouse_stock": "ut11",
  "read.analytics.get_open_supplier_orders": "ut11",
  "read.analytics.get_open_customer_orders": "ut11",
  "read.crm.get_deals": "ka26",
  "read.accounting.get_accounting_policy": "ka26",
  "read.accounting.get_item_group_accounts": "ka26",
  "read.analytics.get_last_purchase_prices": "ut11",
  "read.analytics.get_sales_register": "ut11",
  "read.analytics.get_prices": "ut11",
  "write.pricing.create_price_setting": "ut11",
  "read.analytics.get_partner_settlements": "ut11",
  "read.analytics.get_purchases_report": "ut11",
};

/** Вызов инструмента так же, как SDK: аргументы проходят схему (значения по умолчанию, проверка типов). */
async function call(name: string, raw: Record<string, unknown>, schema = TOOL_SCHEMA[name]) {
  const fake = fake1C({ READ_ONLY: "true" }, schema ? { schema } : {});
  const registered = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools[
    name
  ]!;
  const args = registered.inputSchema ? registered.inputSchema.parse(raw) : raw;
  const r = await registered.handler(args, {});
  const text = (r.content ?? []).map((c) => c.text ?? "").join("");
  expect(
    text.length,
    `${name}: ответ ${text.length} символов — больше ${MAX_RESPONSE_CHARS}, в контекст модели не поместится`,
  ).toBeLessThanOrEqual(MAX_RESPONSE_CHARS);
  // Текст ответа — компактный JSON: отступы — около пятой части токенов, модель читает текст целиком (идея из форка
  // 1c-odata-mcp-kz). Проверяется и чтение, и предпросмотр записи с обёрткой operationId.
  if (!r.isError)
    for (const c of r.content ?? [])
      if (c.text && /^[[{]/.test(c.text))
        expect(c.text, `${name}: JSON ответа с отступами`).toBe(JSON.stringify(JSON.parse(c.text)));
  // Клиент, обрезающий длинный ответ сам, не должен потерять итоги и признак неполноты.
  if (!r.isError && name.startsWith("read.") && name !== "read.system.list_databases") {
    const kinds = Object.values(r.structuredContent as object).map((v) =>
      v && typeof v === "object" ? 1 : 0,
    );
    expect(kinds, `${name}: простые поля должны идти раньше списков`).toEqual([...kinds].sort());
    expect(JSON.parse(text)).toEqual(r.structuredContent);
  }
  // Настоящий MCP-клиент отвергает ответ, не прошедший outputSchema, а прямой вызов обработчика — нет.
  if (!r.isError && registered.outputSchema) {
    const parsed = registered.outputSchema.safeParse(r.structuredContent);
    expect(
      parsed.success,
      `${name}: ответ не проходит outputSchema: ${JSON.stringify(parsed.error?.issues)}`,
    ).toBe(true);
  }
  return { fake, r, text };
}

describe("все инструменты против поддельной 1С на снимке схемы БП 3.0", () => {
  it.each(manifest.tools.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
    const { fake, r, text } = await call(name, argsFor(tool));
    expect(fake.violations, "запросы к полям, которых нет в схеме БП 3.0").toEqual([]);
    if (!EXPECTED_ERRORS[name]) expect(r.isError, text).not.toBe(true);

    const count = fake.requests.length;
    measured[name] = count;
    if (process.env.UPDATE_REQUEST_BUDGET !== "1" && !COMPAT_RUN && budget[name] !== undefined)
      expect(
        count,
        `${name} делает ${count} запросов к 1С вместо ${budget[name]}. Если так задумано — обновите норму (см. шапку теста).`,
      ).toBeLessThanOrEqual(budget[name]!);
  });

  it.skipIf(COMPAT_RUN)("у каждого инструмента есть норма запросов", () => {
    if (process.env.UPDATE_REQUEST_BUDGET === "1") {
      writeFileSync(BUDGET_FILE, `${JSON.stringify(measured, Object.keys(measured).sort(), 2)}\n`);
      return;
    }
    expect(manifest.tools.map((t) => t.name).filter((n) => budget[n] === undefined)).toEqual([]);
  });
});

/**
 * Инструменты чтения на схеме УТ 11: каждый отвечает или отказывает понятно (не опубликовано, не поддерживается,
 * неверный ввод), но ни один не шлёт запрос к полю, которого в УТ нет. Так на живой УТ падали find_counterparty (Code)
 * и get_sales_breakdown (ДоговорКонтрагента_Key).
 */
const UT_ALLOWED_ERRORS = new Set(["not_published", "refused", "input"]);

describe("все инструменты чтения на снимке схемы УТ 11", () => {
  const reads = manifest.tools.filter((t) => t.name.startsWith("read."));
  it.each(reads.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
    for (const optional of [false, true]) {
      const raw: Record<string, unknown> = { ...argsFor(tool, optional), ...OVERRIDES[name] };
      for (const arg of [...(OPTIONAL_OMIT[name] ?? []), ...(FLAGS_OMIT[name] ?? [])]) delete raw[arg];
      const { fake, r, text } = await call(name, raw, "ut11");
      expect(fake.violations, `${name}: запросы к полям, которых нет в схеме УТ`).toEqual([]);
      if (r.isError) {
        const kind = (r as { _meta?: Record<string, string> })._meta?.["odata-1c/errorKind"];
        expect(UT_ALLOWED_ERRORS.has(kind ?? ""), `${name}: ${kind} — ${text.slice(0, 200)}`).toBe(true);
      }
    }
  });
});

/**
 * Инструменты чтения на снимке схемы 1С:Розница 3.0 (семейство УНФ): каждый отвечает или отказывает понятно, и ни один
 * не шлёт запрос к полю, которого в Рознице нет. Живой прогон 16.12.2026: get_cash_balance и get_open_supplier_orders
 * падали 400 на полях УТ.
 */
describe("все инструменты чтения на снимке схемы Розницы 3.0", () => {
  const reads = manifest.tools.filter((t) => t.name.startsWith("read."));
  it.each(reads.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
    for (const optional of [false, true]) {
      const raw: Record<string, unknown> = { ...argsFor(tool, optional), ...OVERRIDES[name] };
      for (const arg of [...(OPTIONAL_OMIT[name] ?? []), ...(FLAGS_OMIT[name] ?? [])]) delete raw[arg];
      const { fake, r, text } = await call(name, raw, "rtl30");
      expect(fake.violations, `${name}: запросы к полям, которых нет в схеме Розницы`).toEqual([]);
      if (r.isError) {
        const kind = (r as { _meta?: Record<string, string> })._meta?.["odata-1c/errorKind"];
        expect(UT_ALLOWED_ERRORS.has(kind ?? ""), `${name}: ${kind} — ${text.slice(0, 200)}`).toBe(true);
      }
    }
  });
});

describe("LineNumber в строках от пользователя — не отказ и не перебивает нумерацию (форк 1c-odata-mcp-kz)", () => {
  const withLines = manifest.tools.filter((t) => {
    const props = t.inputSchema.properties ?? {};
    return t.name.startsWith("write.") && ("lines" in props || "line" in props);
  });
  const inject = (args: Record<string, unknown>) => {
    const out = { ...args };
    if (Array.isArray(out.lines))
      out.lines = (out.lines as Record<string, unknown>[]).map((l) => ({ ...l, LineNumber: 99 }));
    if (out.line && typeof out.line === "object") out.line = { ...(out.line as object), LineNumber: 99 };
    return out;
  };
  it.each(withLines.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
    const raw: Record<string, unknown> = { ...argsFor(tool), ...OVERRIDES[name] };
    const plain = await call(name, raw);
    const injected = await call(name, inject(raw));
    expect(injected.r.isError ?? false, `${name}: ${injected.text.slice(0, 200)}`).toBe(
      plain.r.isError ?? false,
    );
    expect(injected.text).not.toContain('"LineNumber":99');
  });
});

describe("запрет записи закрывается при сбое проверки базы (ревью: 503 на $metadata — и PATCH уходил)", () => {
  it("update_entity с confirm: проверка не удалась — отказ, запросов на запись нет", async () => {
    const fake = fake1C(
      { READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_REQUIRE_PREVIEW: "false" },
      { schema: "ut11" },
    );
    vi.spyOn(fake.conn, "available").mockRejectedValueOnce(new Error("HTTP 503"));
    const tool = manifest.tools.find((t) => t.name === "write.entity.update_entity")!;
    const registered = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools[
      tool.name
    ]!;
    const args = registered.inputSchema!.parse({ ...argsFor(tool), confirm: true });
    const r = await registered.handler(args, {});
    const text = (r.content ?? []).map((c) => c.text ?? "").join("");
    expect(r.isError, text).toBe(true);
    expect(text).toContain("Не удалось проверить конфигурацию");
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});

/** Регистры склада и продаж, по которым узнаётся УТ: без них (неполный состав OData) запрет держался только на них. */
const TRADE_REGISTERS = [
  "AccumulationRegister_ТоварыНаСкладах",
  "AccumulationRegister_ВыручкаИСебестоимостьПродаж",
];

/** Запись, проверенная для Управления торговлей (TRADE_WRITE в src/mcp/server.ts): её допуск — отдельным тестом ниже. */
const TRADE_WRITE_TOOLS = new Set([
  "write.catalog.create_person",
  "write.catalog.update_person",
  "write.catalog.create_warehouse",
  "write.catalog.create_cash_desk",
  "write.catalog.create_nomenclature_kind",
  "write.catalog.create_delivery_point",
  "write.organization.create_organization",
  "write.organization.update_organization",
  "write.organization.create_bank_account",
  "write.organization.update_bank_account",
  "write.organization.set_responsible_person",
  "write.crm.create_deal",
  "write.crm.move_deal",
  "write.crm.update_deal",
  "write.sales.create_commission_report",
  "write.counterparty.create_reconciliation_act",
  "write.document.create_correction",
  "write.money.create_advance_report",
  "write.warehouse.create_requisition",
  "write.warehouse.create_assembly",
  "write.money.create_debt_adjustment",
  "write.money.create_opening_settlements",
  "write.warehouse.create_opening_stock",
  "write.money.create_opening_cash",
  "write.catalog.create_customs_declaration",
  "write.catalog.create_characteristic",
  "write.pricing.create_price_setting",
  "write.counterparty.create_counterparty",
  "write.counterparty.create_partner",
  "write.counterparty.update_counterparty",
  "write.counterparty.create_bank_account",
  "write.counterparty.create_contact_person",
  "write.catalog.create_contract",
  "write.catalog.create_agreement",
  "write.catalog.create_nomenclature",
  "write.catalog.update_nomenclature",
  "write.warehouse.create_transfer",
  "write.warehouse.create_surplus",
  "write.warehouse.create_writeoff",
  "write.warehouse.create_inventory",
  "write.money.create_cash_receipt",
  "write.money.create_cash_payment",
  "write.money.create_payment",
  "write.money.create_bank_writeoff",
  "write.money.create_payment_request",
  "write.money.create_payout_order",
  "write.sales.create_shipment",
  "write.sales.create_act",
  "write.sales.create_services_act",
  "write.sales.create_invoice",
  "write.sales.create_customer_order",
  "write.sales.create_issued_invoice",
  "write.purchase.create_purchase",
  "write.purchase.create_supplier_invoice",
  "write.purchase.create_supplier_order",
  "write.purchase.create_received_invoice",
  "write.warehouse.create_return_from_customer",
  "write.warehouse.create_return_to_supplier",
]);

describe("запись на снимке схемы УТ 11 отказывает до предпросмотра", () => {
  const writes = manifest.tools.filter(
    (t) =>
      t.name.startsWith("write.") && t.name !== "write.operation.status" && !TRADE_WRITE_TOOLS.has(t.name),
  );
  const cases = writes.flatMap((t) => [
    [t.name, "полный состав", t] as const,
    // Ревью: опубликованы только справочники и документы — запрет не узнавал УТ, и PATCH уходил в базу.
    [t.name, "без регистров склада и продаж", t] as const,
  ]);
  it.each(cases)("%s — %s", async (name, variant, tool) => {
    // Без READ_ONLY: запись включена, и остановить её должна именно проверка конфигурации.
    const fake = fake1C(
      { READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_REQUIRE_PREVIEW: "false" },
      { schema: "ut11" },
    );
    if (variant !== "полный состав") {
      const available = await fake.conn.available();
      vi.spyOn(fake.conn, "available").mockResolvedValue(
        new Set([...available].filter((s) => !TRADE_REGISTERS.some((r) => s.startsWith(r)))),
      );
    }
    const registered = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools[
      name
    ]!;
    // Реализация в УТ теперь поддержана: «другой документ» — отчёт о розничных продажах (его делает касса).
    const raw = argsFor(tool);
    if (raw["entitySet"] === "Document_РеализацияТоваровУслуг")
      raw["entitySet"] = "Document_ОтчетОРозничныхПродажах";
    // Справочники, которые коннектор создаёт, общая правка и пометка в УТ берут; остальные — нет.
    if (String(raw["entitySet"]).startsWith("Catalog_")) raw["entitySet"] = "Catalog_СтруктураПредприятия";
    const args = registered.inputSchema ? registered.inputSchema.parse(raw) : raw;
    const r = await registered.handler(args, {});
    const text = (r.content ?? []).map((c) => c.text ?? "").join("");
    expect(r.isError, `${name}: ${text.slice(0, 160)}`).toBe(true);
    // Инструмент в УТ есть, а объект не поддержан — отказ называет объект; остальным инструментам в УТ делать нечего.
    expect(text).toMatch(/только для Бухгалтерии|не поддержан для объекта/);
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});

describe("запись цен в УТ: допуск только для документа цен, остальное по-прежнему отказывает", () => {
  const PRICE_DOC = "Document_УстановкаЦенНоменклатуры";
  const call = async (name: string, args: Record<string, unknown>, schema: FakeSchema = "ut11") => {
    const fake = fake1C(
      { READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_REQUIRE_PREVIEW: "false" },
      { schema },
    );
    const registered = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools[
      name
    ]!;
    const r = await registered.handler(registered.inputSchema!.parse(args), {});
    return { fake, r, text: (r.content ?? []).map((c) => c.text ?? "").join("") };
  };
  const price = { priceKind: id, lines: [{ itemRef: id, price: 100 }], mechanism: "legacy" };

  it("установка цен в УТ проходит защиту: предпросмотр, ничего не записано", async () => {
    const { r, text, fake } = await call("write.pricing.create_price_setting", price);
    expect(r.isError, text.slice(0, 300)).toBeFalsy();
    expect(text).toContain('"dryRun":true');
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });

  it.each([
    ["write.document.post_document", { ref: id, post: true }],
    ["write.entity.mark_for_deletion", { ref: id, mark: true }],
  ] as const)("%s: документ цен — проходит, другой документ УТ — отказ", async (name, args) => {
    const allowed = await call(name, { ...args, entitySet: PRICE_DOC });
    expect(allowed.text).not.toContain("только для Бухгалтерии");
    const other = await call(name, { ...args, entitySet: "Document_ОтчетОРозничныхПродажах" });
    expect(other.r.isError).toBe(true);
    expect(other.text).toContain("Document_ОтчетОРозничныхПродажах");
    expect(other.text).toContain("не поддержан для объекта");
    expect(other.text).toContain("write.pricing.create_price_setting");
    expect([...allowed.fake.requests, ...other.fake.requests].filter((q) => q.method !== "GET")).toEqual([]);
  });

  it("в Бухгалтерии установка цен — по типам цен (bp): предпросмотр, ничего не записано", async () => {
    const { r, text, fake } = await call(
      "write.pricing.create_price_setting",
      { priceKind: id, lines: [{ itemRef: id, price: 100 }] },
      "bp30",
    );
    expect(r.isError, text.slice(0, 300)).toBeFalsy();
    expect(text).toContain('"mechanism":"bp"');
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });

  it("сбой чтения схемы при проверке цен — отказ, а не допуск", async () => {
    const fake = fake1C(
      { READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_REQUIRE_PREVIEW: "false" },
      { schema: "ut11" },
    );
    // Состав базы известен (регистр бухгалтерии не опубликован — УТ), а схема полей не читается: проверка цен падает.
    const meta = await fake.conn.getMetadata();
    vi.spyOn(fake.conn, "available").mockResolvedValue(new Set(meta.entities.keys()));
    vi.spyOn(fake.conn, "getMetadata").mockRejectedValue(new Error("503 при чтении $metadata"));
    const registered = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools[
      "write.document.post_document"
    ]!;
    const r = await registered.handler(
      registered.inputSchema!.parse({ entitySet: PRICE_DOC, ref: id, post: true, confirm: true }),
      {},
    );
    expect(r.isError).toBe(true);
    // Отказ именно защиты: иначе тест прошёл бы и при допуске — инструмент упал бы на той же схеме сам.
    expect((r.content ?? []).map((c) => c.text ?? "").join("")).toContain(
      "Не удалось проверить конфигурацию",
    );
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});

describe("запрет записи по регистру из настройки учёта (ревью: жёсткое имя тихо отключило бы запись в Беларуси)", () => {
  const CUSTOM = "AccountingRegister_ХозрасчетныйСвой";
  const run = async (published: boolean) => {
    const fake = fake1C({
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_REQUIRE_PREVIEW: "false",
      ODATA_ACCOUNTING_CONFIG: JSON.stringify({ register: CUSTOM }),
    });
    const available = await fake.conn.available();
    // Стандартного регистра нет: опубликован только свой — или ни одного.
    vi.spyOn(fake.conn, "available").mockResolvedValue(
      new Set([
        ...[...available].filter((s) => !s.startsWith("AccountingRegister_Хозрасчетный")),
        ...(published ? [CUSTOM] : []),
      ]),
    );
    const tool = manifest.tools.find((t) => t.name === "write.entity.mark_for_deletion")!;
    const registered = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools[
      tool.name
    ]!;
    const r = await registered.handler(registered.inputSchema!.parse(argsFor(tool)), {});
    return (r.content ?? []).map((c) => c.text ?? "").join("");
  };

  it("свой регистр опубликован — запись не запрещена", async () => {
    expect(await run(true)).not.toContain("только для Бухгалтерии");
  });

  it("свой регистр не опубликован — отказ называет его, а не «Хозрасчётный»", async () => {
    const text = await run(false);
    expect(text).toContain("только для Бухгалтерии");
    expect(text).toContain(CUSTOM);
  });
});

describe("самопроверка: поддельная 1С отвечает на ошибки так же, как настоящая", () => {
  const expectRejected = async (fake: ReturnType<typeof fake1C>, run: () => Promise<unknown>) => {
    await expect(run()).rejects.toThrow();
    expect(fake.violations.length).toBe(1);
    return fake.violations[0]!;
  };

  it("голый guid по составному полю (есть «Поле_Type») — 500, как в 1С; cast(guid, тип) проходит", async () => {
    const ref = "11111111-1111-4111-8111-111111111111";
    const fake = fake1C({ READ_ONLY: "true" });
    const set = "Document_ПоступлениеНаРасчетныйСчет";
    const v = await expectRejected(fake, () =>
      fake.conn.client.getCollection(
        `${set}?$format=json&$filter=${encodeURIComponent(`Контрагент eq guid'${ref}'`)}`,
      ),
    );
    expect(v).toContain("составному полю «Контрагент»");
    const ok = fake1C({ READ_ONLY: "true" });
    await ok.conn.client.getCollection(
      `${set}?$format=json&$filter=${encodeURIComponent(`Контрагент eq cast(guid'${ref}', 'Catalog_Контрагенты')`)}`,
    );
    expect(ok.violations).toEqual([]);
    // Condition функции регистра — тоже: Склад в «Выручке и себестоимости продаж» УТ составной.
    const ut = fake1C({ READ_ONLY: "true" }, { schema: "ut11" });
    const cond = (value: string) =>
      `AccumulationRegister_ВыручкаИСебестоимостьПродаж/Turnovers(Condition='${value.replace(/'/g, "''")}')?$format=json`;
    await expect(ut.conn.client.getCollection(cond(`Склад eq guid'${ref}'`))).rejects.toThrow();
    expect(ut.violations).toHaveLength(1);
    const ut2 = fake1C({ READ_ONLY: "true" }, { schema: "ut11" });
    await ut2.conn.client.getCollection(cond(`Склад eq cast(guid'${ref}', 'Catalog_Склады')`));
    expect(ut2.violations).toEqual([]);
  });

  it("объект по ключу из данных теста — одна запись или 404, а не вся коллекция", async () => {
    // Раньше подделка отдавала на Catalog_Контрагенты(guid'…') весь список данных теста: счётчик строк видел 5 строк
    // там, где 1С вернёт одну.
    const known = "11111111-1111-4111-8111-111111111111";
    const rows = [known, "22222222-2222-4222-8222-222222222222"].map((Ref_Key) => ({
      Ref_Key,
      Description: "Тест",
    }));
    const fake = fake1C(
      { READ_ONLY: "true" },
      { data: (q) => (q.base === "Catalog_Контрагенты" ? rows : undefined) },
    );
    const one = await fake.conn.client.getEntity(`Catalog_Контрагенты(guid'${known}')?$format=json`);
    expect(one).toMatchObject({ Ref_Key: known });
    expect(one).not.toHaveProperty("value");
    await expect(
      fake.conn.client.getEntity(
        "Catalog_Контрагенты(guid'33333333-3333-4333-8333-333333333333')?$format=json",
      ),
    ).rejects.toMatchObject({ kind: "not_found" });
  });

  it("поле, которого нет у объекта, в $select / $filter", async () => {
    const fake = fake1C({ READ_ONLY: "true" });
    const v = await expectRejected(fake, () =>
      fake.conn.client.getCollection(
        "Document_ПоступлениеНаРасчетныйСчет?$format=json&$select=Контрагент_Key",
      ),
    );
    expect(v).toContain("Контрагент_Key");
    const f2 = fake1C({ READ_ONLY: "true" });
    await expectRejected(f2, () =>
      f2.conn.client.getCollection(
        `Catalog_Контрагенты?$format=json&$filter=${encodeURIComponent("Выдуманное eq 'x'")}`,
      ),
    );
  });

  it("запись поля, которого нет в документе или в строке табличной части", async () => {
    // Ошибка из первой версии PR #43: у банковских документов контрагент составной, Контрагент_Key нет.
    const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_REQUIRE_PREVIEW: "false" });
    const v = await expectRejected(fake, () =>
      fake.conn.client.request(`Document_ПоступлениеНаРасчетныйСчет(guid'${id}')?$format=json`, "PATCH", {
        Контрагент_Key: id,
      }),
    );
    expect(v).toContain("Контрагент_Key");
    const f2 = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_REQUIRE_PREVIEW: "false" });
    await expectRejected(f2, () =>
      f2.conn.client.request(`Document_ПоступлениеНаРасчетныйСчет(guid'${id}')?$format=json`, "PATCH", {
        РасшифровкаПлатежа: [{ Выдуманное: 1 }],
      }),
    );
  });

  it("вид операции, которого нет в перечислениях", async () => {
    const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_REQUIRE_PREVIEW: "false" });
    const v = await expectRejected(fake, () =>
      fake.conn.client.request(`Document_ПоступлениеНаРасчетныйСчет(guid'${id}')?$format=json`, "PATCH", {
        ВидОперации: "ОплатаОтПокупателя",
      }),
    );
    expect(v).toContain("ОплатаОтПокупателя");
  });

  it("функция регистра, которой нет в $metadata, и её необъявленный параметр", async () => {
    const fake = fake1C({ READ_ONLY: "true" });
    const v = await expectRejected(fake, () =>
      fake.conn.client.getCollection("AccountingRegister_Хозрасчетный/Остатки?$format=json"),
    );
    expect(v).toContain("не объявлена");
    const f2 = fake1C({ READ_ONLY: "true" });
    const v2 = await expectRejected(f2, () =>
      f2.conn.client.getCollection(
        "AccountingRegister_Хозрасчетный/Balance(Период=datetime'2026-09-01T00:00:00')?$format=json",
      ),
    );
    expect(v2).toContain("Период");
  });

  it("объект, который не опубликован", async () => {
    const fake = fake1C({ READ_ONLY: "true" });
    await expect(fake.conn.client.getCollection("Catalog_Выдуманный?$format=json")).rejects.toThrow(
      /не найден/,
    );
  });
});

/** Необязательные аргументы, которые не заполнить по имени: взаимоисключающие или особой формы. */
const TRADE_MONEY_FIELDS = [
  "cash",
  "cashflowItem",
  "incomeItem",
  "expenseItem",
  "department",
  "person",
  "fromCash",
  "toBankAccount",
  "fromBankAccount",
  "partyText",
  "budget",
];
const OPTIONAL_OMIT: Record<string, string[]> = {
  "read.analytics.get_deal_history": ["dealKey"], // взаимоисключающий с contractRef
  // Штрихкод: регистр есть не во всех снимках, синтетика не проходит формат — свои тесты в barcode-write.test.ts.
  // Корректировка долга: стороны зависят от операции (offset — debtor и creditor из ARGS), прочие — отказ формы.
  "write.money.create_debt_adjustment": ["balance", "from", "to", "advance", "debt"],
  "write.catalog.create_nomenclature": ["barcode", "measures"], // меры — test/line-units.test.ts
  "write.catalog.update_nomenclature": ["barcode"],
  "write.document.copy_document": ["lines"], // правки строк по номеру, не новые строки
  // Строки по нескольким договорам и суммы строк — свои тесты на схеме БП 3.0 (bp-other-operations,
  // existing-bank-settlement): синтетический массив здесь не проходит схему аргументов.
  "write.document.align_bank_payment_amounts": ["lineAmounts"],
  "read.analytics.get_sales_report": [
    ...["warehouses", "managers", "partners"],
    // Исключения: в Бухгалтерии — только подразделения, а одна ссылка в отборе и исключении — отказ (sales-report.test).
    ...["excludeWarehouses", "excludeDepartments", "excludeManagers", "excludePartners"],
    // Папки товаров: в Бухгалтерии их нет — отказ.
    ...["group", "groups", "itemGroupLevel"],
  ],
  // Поля денежных документов Управления торговлей: в Бухгалтерии — отказ, здесь проверяется схема Бухгалтерии.
  ...Object.fromEntries(
    [
      "write.money.create_cash_receipt",
      "write.money.create_cash_payment",
      "write.money.create_bank_writeoff",
      "write.money.create_payment",
      "write.money.create_payment_request",
    ].map((n) => [
      n,
      [
        ...TRADE_MONEY_FIELDS,
        ...(n === "write.money.create_payment" ? ["purposeText", "comment"] : []),
        ...(n === "write.money.create_payment" || n === "write.money.create_bank_writeoff"
          ? ["settlementLines"]
          : []),
      ],
    ]),
  ),
};

/** Аргументы, с которыми инструмент законно отказывает: отбор без данных или взаимоисключающие параметры. */
const FLAGS_OMIT: Record<string, string[]> = {
  // Группы «Тест» в подделке нет: отказ с перечнем групп верен, его проверяет accounting-policy.test.ts.
  "read.accounting.get_item_group_accounts": ["group"],
  "read.analytics.get_inventory": ["group"],
  "read.analytics.get_warehouse_stock": ["group"],
  "read.analytics.get_sales_register": ["group"],
  // barcode — точный поиск, с group и query не совмещается.
  "read.catalog.list_items": ["group", "barcode"],
  "read.analytics.get_prices": ["group"],
  // У реализации нет назначения платежа: purposeContains по ней — законный отказ.
  // postedOnly и unpostedOnly исключают друг друга.
  "read.document.search_documents": ["kind", "purposeContains", "postedOnly"],
};

describe("чтение со всеми необязательными флагами", () => {
  // В прогонах выше флаги остаются false, а отказ инструмента не проверяется. Содержимое веток с данными
  // проверяют точечные тесты: в подделке сальдо нулевое (см. test/page-load.test.ts).
  const reads = manifest.tools.filter((t) => t.name.startsWith("read."));
  it.each(reads.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
    const raw: Record<string, unknown> = { ...argsFor(tool, true), ...OVERRIDES[name] };
    for (const arg of [...(OPTIONAL_OMIT[name] ?? []), ...(FLAGS_OMIT[name] ?? [])]) delete raw[arg];
    const props = (tool.inputSchema as { properties?: Record<string, { type?: string }> }).properties ?? {};
    for (const [key, schema] of Object.entries(props))
      if (schema.type === "boolean" && !FLAGS_OMIT[name]?.includes(key)) raw[key] = true;
    const { fake, r, text } = await call(name, raw);
    expect(r.isError, `${name}: ${text.slice(0, 200)}`).toBeFalsy();
    expect(fake.violations, "запросы к полям, которых нет в схеме БП 3.0").toEqual([]);
  });
});

describe("с заполненными необязательными аргументами", () => {
  // Фильтры и параметры, которые не задаются в основном прогоне. Синтетические строки («Тест» вместо
  // имени счёта или объекта) дают отказы бизнес-логики — здесь проверяется только схема запросов.
  it.each(manifest.tools.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
    const raw = { ...argsFor(tool, true), ...OVERRIDES[name] };
    for (const arg of OPTIONAL_OMIT[name] ?? []) delete raw[arg];
    if (name.startsWith("write.")) raw.confirm = false;
    const { fake } = await call(name, raw);
    expect(fake.violations, "запросы к полям, которых нет в схеме БП 3.0").toEqual([]);
  });
});

/**
 * Все инструменты на снимках УТ 11 и Розницы 3.0 с заполненными необязательными аргументами (чтение и предпросмотр
 * записи): ни один не шлёт запрос к полю, которого в этой конфигурации нет, а отказ — понятный. Так в Рознице поля
 * одноимённых регистров УТ давали 400 (живая rtl, 16.12.2026): проверка ловит класс до живой базы.
 */
describe.each(["ut11", "rtl30"] as const)(
  "все инструменты с необязательными аргументами на снимке %s",
  (schema) => {
    it.each(manifest.tools.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
      for (const optional of [false, true]) {
        const raw: Record<string, unknown> = { ...argsFor(tool, optional), ...OVERRIDES[name] };
        for (const arg of [...(OPTIONAL_OMIT[name] ?? []), ...(optional ? [] : (FLAGS_OMIT[name] ?? []))])
          delete raw[arg];
        if (name.startsWith("write.")) raw.confirm = false;
        const { fake, r, text } = await call(name, raw, schema);
        expect(fake.violations, `${name}: запросы к полям, которых нет в схеме ${schema}`).toEqual([]);
        if (r.isError) {
          const kind = (r as { _meta?: Record<string, string> })._meta?.["odata-1c/errorKind"];
          expect(UT_ALLOWED_ERRORS.has(kind ?? ""), `${name}: ${kind} — ${text.slice(0, 200)}`).toBe(true);
        }
      }
    });
  },
);

/** Инструменты, которые принимают любой документ: прогоняются по всем видам документов из маппинга. */
const ANY_DOCUMENT: Record<string, string> = {
  "read.document.search_documents": "entitySet",
  "read.document.get_document": "entitySet",
  "read.accounting.get_document_postings": "documentEntity",
  "read.audit.get_document_history": "documentEntity",
};
const DOCUMENT_SETS = [...new Set(Object.values(DOCUMENTS).flat())].filter((s) =>
  bp30Metadata().entities.has(s),
);

/**
 * Известные ошибки — тест ждёт, что нарушение ещё есть. Исправили — уберите строку отсюда.
 */
const KNOWN_VIOLATIONS: Record<string, string> = {};

describe("инструменты для любого документа — по всем видам документов БП 3.0", () => {
  const cases = Object.entries(ANY_DOCUMENT).flatMap(([name, field]) =>
    DOCUMENT_SETS.map((set) => [`${name} ${set}`, name, field, set] as const),
  );
  it.each(cases)("%s", async (label, name, field, set) => {
    const tool = manifest.tools.find((t) => t.name === name)!;
    const { fake } = await call(name, { ...argsFor(tool, true), ...OVERRIDES[name], [field]: set });
    const known = KNOWN_VIOLATIONS[label];
    if (known)
      expect(fake.violations.join("\n"), "ошибка исправлена — уберите её из KNOWN_VIOLATIONS").toContain(
        known,
      );
    else expect(fake.violations, "запросы к полям, которых нет в схеме БП 3.0").toEqual([]);
  });
});

// Снимок — схема реальной БП 3.0: в записях регистра (_RecordType) нет полей ExtDimension. Субконто
// проводок должны браться из RecordsWithExtDimensions; раньше тест проводок рисовал субконто прямо в
// записях, и то, что на живой базе их не было никогда, тесты не видели (#49).
describe("проводки документа на схеме БП 3.0 — субконто из «Движений с субконто»", () => {
  it("в записях регистра снимка субконто нет", () => {
    const props = bp30Metadata().entities.get("AccountingRegister_Хозрасчетный_RecordType")!.properties;
    expect(props.some((p) => p.name.startsWith("ExtDimension"))).toBe(false);
  });
  it("get_document_postings не отвечает «субконто недоступны»", async () => {
    const { r: result, fake } = await call("read.accounting.get_document_postings", {
      documentEntity: "Document_РеализацияТоваровУслуг",
      documentRef: id,
    });
    expect(result.isError).toBeFalsy();
    const sc = result.structuredContent as {
      postings: Array<{ debit: { dimensionsStatus: string } | null }>;
      dimensionsNote?: string;
    };
    expect(sc.postings[0]!.debit!.dimensionsStatus).not.toBe("not_in_schema");
    expect(sc.dimensionsNote).toBeUndefined();
    // «Движения с субконто» — функция самого регистра (поддельная 1С пишет в requests имя регистра).
    expect(fake.requests.some((r) => r.resource === "AccountingRegister_Хозрасчетный")).toBe(true);
    expect(fake.violations).toEqual([]);
  });
});

/**
 * Нераспознанные аргументы записи (src/mcp/ignored-args.ts): лишний ключ в корне и в строке не меняет предпросмотр,
 * а ответ его называет — и при успехе, и при отказе. Вызов — настоящим клиентом: исходные аргументы видит только
 * проверка входа SDK.
 */
describe("инструменты записи называют нераспознанные аргументы", () => {
  const viaClient = async (name: string, args: Record<string, unknown>) => {
    const fake = fake1C({ READ_ONLY: "true" }, TOOL_SCHEMA[name] ? { schema: TOOL_SCHEMA[name] } : {});
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    // Список инструментов — до вызова: так клиент сверяет ответ с объявленной outputSchema.
    await client.listTools();
    const r = (await client.callTool({ name, arguments: args })) as {
      isError?: boolean;
      structuredContent?: Record<string, unknown>;
      content: { text?: string }[];
    };
    await client.close();
    return { r, text: r.content.map((c) => c.text ?? "").join("\n") };
  };
  /** Ответ без того, что меняется от вызова к вызову (operationId, новые ссылки), и без заметки. */
  const stable = (r: { isError?: boolean; structuredContent?: Record<string, unknown> }, text: string) => {
    if (r.isError) return text.split("\nНе распознаны")[0];
    const {
      operationId: _o,
      ignoredArguments: _i,
      ignoredArgumentsNote: _n,
      ...rest
    } = r.structuredContent ?? {};
    return (
      JSON.stringify(rest)
        .replace(/[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}/g, "<uuid>")
        // Дата документа по умолчанию — «сейчас» до секунды: два вызова могут попасть в разные секунды.
        .replace(/T\d\d:\d\d:\d\d/g, "T<время>")
        // В читаемом виде предпросмотра — до минуты: «2026-12-16 17:06».
        .replace(/\d{4}-\d\d-\d\d \d\d:\d\d/g, "<дата и время>")
    );
  };
  const writes = manifest.tools.filter((t) => t.name.startsWith("write."));

  it.each(writes.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
    const args = argsFor(tool);
    const extra: Record<string, unknown> = { ...args, zzLishniy: 1 };
    const arrays = Object.entries(args).filter(
      ([, v]) => Array.isArray(v) && v.length && v[0] && typeof v[0] === "object",
    );
    for (const [k, v] of arrays)
      extra[k] = (v as Record<string, unknown>[]).map((row) => ({ ...row, zzVStroke: 2 }));
    const plain = await viaClient(name, args);
    const noisy = await viaClient(name, extra);
    expect(stable(noisy.r, noisy.text)).toBe(stable(plain.r, plain.text));
    const expected = ["zzLishniy", ...arrays.map(([k]) => `${k}[].zzVStroke`)];
    // Ключи строк из общего генератора, которых у инструмента нет (vatRate у излишков), названы и без шума.
    const already = (plain.r.structuredContent?.["ignoredArguments"] as string[] | undefined) ?? [];
    if (noisy.r.isError) for (const e of expected) expect(noisy.text).toContain(e);
    else
      expect([...((noisy.r.structuredContent?.["ignoredArguments"] as string[]) ?? [])].sort()).toEqual(
        [...new Set([...already, ...expected])].sort(),
      );
    for (const e of expected) expect(plain.text).not.toContain(e);
    // Модель читает текст: имена должны быть и в нём, а не только в structuredContent.
    for (const e of expected) expect(noisy.text).toContain(e);
  });
});
