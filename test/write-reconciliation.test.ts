import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it, vi } from "vitest";
import { ODataError } from "../src/odata/errors.js";
import {
  CREATE_CASES,
  SNAPSHOT_REF as id,
  snapshotConnection,
  snapshotTools,
} from "./helpers/metadata-snapshot.js";

/**
 * Любая запись с operationId должна оставлять в журнале способ сверки: назначенный Ref_Key
 * (созданный объект ищется простым GET) или проверку (`check`, например число строк документа).
 * Иначе после потерянного ответа 1С `write.operation.status` не отличит «не дошло» от «создано»
 * и посоветует повторить — так получаются дубли. Новый инструмент записи добавьте в ARGS.
 */

const line = { nomenclatureRef: id, quantity: 1, price: 100, vatRate: "БезНДС" };
const doc = { entitySet: "Document_СчетНаОплатуПокупателю", ref: id };
const ARGS: Record<string, Record<string, unknown>> = {
  ...Object.fromEntries(CREATE_CASES),
  "write.counterparty.create_group": { name: "Synthetic", parentRef: "00000000-0000-0000-0000-000000000000" },
  "write.sales.create_customer_order": {
    counterpartyRef: id,
    agreementRef: id,
    vatTaxation: "ПродажаНеОблагаетсяНДС",
    warehouse: id,
    lines: [line],
  },
  "write.purchase.create_supplier_order": { counterpartyRef: id, warehouse: id, lines: [line] },
  "write.money.create_advance_report": {
    person: id,
    expenses: [{ content: "Synthetic", amount: 1, expenseAccount: id }],
  },
  "write.catalog.create_person": { fullName: "Тестов Тест Тестович" },
  "write.catalog.create_warehouse": { name: "Synthetic" },
  "write.catalog.create_cash_desk": { organization: id, name: "Synthetic" },
  "write.catalog.create_nomenclature_kind": { name: "Synthetic", type: "goods" },
  "write.catalog.create_delivery_point": { counterpartyRef: id, address: "Synthetic" },
  "write.organization.create_organization": { type: "legal", name: "Synthetic", inn: "0000000019" },
  "write.organization.create_bank_account": { organization: id, accountNumber: "1", bik: "1" },
  "write.organization.set_responsible_person": {
    organization: id,
    role: "director",
    personRef: id,
    from: "2026-01-01",
  },
  "write.catalog.create_customs_declaration": { number: "10702070/171226/0000001/001" },
  "write.catalog.create_characteristic": { nomenclatureRef: id, name: "42" },
  "write.crm.create_deal": { name: "Synthetic", customerRef: id },
  "write.sales.create_commission_report": { principalRef: id },
  "write.counterparty.create_reconciliation_act": {
    counterpartyRef: id,
    from: "2026-01-01",
    to: "2026-02-01",
  },
  "write.document.create_correction": {
    basisRef: id,
    reason: "mistake",
    lines: [{ lineNumber: 1, price: 5 }],
  },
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
  "write.warehouse.create_assembly": {
    warehouse: id,
    kitRef: id,
    quantity: 1,
    components: [{ nomenclatureRef: "11111111-1111-4111-8111-111111111112", quantity: 2 }],
  },
  "write.warehouse.create_requisition": {
    expenseAccount: id,
    lines: [{ nomenclatureRef: id, quantity: 1, materialAccount: id }],
  },
  "write.money.create_payment_request": {
    operationKind: "ПрочаяВыдачаДенежныхСредств",
    amount: 1,
    payForm: "cash",
    cashflowItem: id,
    expenseItem: id,
  },
  "write.pricing.create_price_setting": {
    priceKind: id,
    lines: [{ itemRef: id, price: 100 }],
    mechanism: "legacy",
  },
  "write.counterparty.set_group": {
    ref: id,
    subjectKind: "counterparty",
    parentRef: "00000000-0000-0000-0000-000000000000",
    expectedDataVersion: "v1",
  },
  "write.accounting.set_contract_settlement_settings": {
    organizationRef: id,
    counterpartyRef: id,
    contractRef: id,
    settlementKind: "РасчетыВВалютеРегламентированногоУчета",
    mode: "create",
    accounts: { supplierSettlement: id },
  },
  "write.accounting.set_settlement_settings": {
    scope: "contract",
    organizationRef: id,
    counterpartyRef: id,
    contractRef: id,
    settlementKind: "РасчетыВВалютеРегламентированногоУчета",
    mode: "create",
    accounts: { supplierSettlement: id },
  },
  "write.document.apply_bank_settlement_settings": {
    entitySet: "Document_СписаниеСРасчетногоСчета",
    ref: id,
    contractRef: id,
    side: "supplier",
    expectedDataVersion: "v1",
  },
  "write.document.align_bank_payment_amounts": {
    entitySet: "Document_ПоступлениеНаРасчетныйСчет",
    ref: id,
    expectedDataVersion: "v1",
  },
  "write.document.post_document": { ...doc, post: true, expectedDataVersion: "v1" },
  "write.sales.create_services_act": {
    counterpartyRef: id,
    contractRef: id,
    nomenclatureGroupRef: id,
    lines: [{ name: "Тест", quantity: 1, price: 100, nomenclatureRef: id, vatRate: "БезНДС" }],
  },
  "write.warehouse.create_transfer": {
    fromWarehouse: "Synthetic",
    toWarehouse: "Synthetic",
    lines: [{ nomenclatureRef: id, quantity: 1, price: 100 }],
  },
  "write.sales.create_issued_invoice": { baseDocumentRef: id },
  "write.purchase.create_received_invoice": { baseDocumentRef: id },
  "write.counterparty.create_bank_account": {
    ownerRef: id,
    accountNumber: "40702810000000000001",
    bik: "044525225",
  },
  "write.counterparty.create_contact_person": { ownerRef: id, name: "Тест" },
  "write.entity.create_folder": { entitySet: "Catalog_Контрагенты", name: "Тест" },
  "write.catalog.create_agreement": { side: "client", counterpartyRef: id, name: "Synthetic" },
  "write.counterparty.create_partner": { name: "Synthetic", relations: ["client"] },
  "write.document.copy_document": doc,
  "write.document.add_document_line": { ...doc, line },
  "write.document.remove_document_line": { ...doc, lineNumber: 1 },
};

/** Инструменты Управления торговлей: в Бухгалтерии они законно отказывают, их журнал проверяется на снимке УТ. */
/** Сделки — в test/deals.test.ts: на снимках БП и УТ их нет. */
/** В Бухгалтерии — отказ, а синтетическая номенклатура УТ не ведёт характеристик: запись — в test/characteristic.test.ts. */
const RETAIL_ONLY = new Set([
  "write.catalog.create_characteristic",
  "write.crm.create_deal",
  // Отчёт, акт и корректировка: синтетике нечего отчитывать и сверять — test/commission.test.ts, test/trade-docs.test.ts.
  "write.sales.create_commission_report",
  "write.counterparty.create_reconciliation_act",
  "write.document.create_correction",
]);
/**
 * Свой тест сверки: корректировке долга нужны договоры с покупателем и поставщиком, а синтетика снимка отдаёт
 * договор «Прочее» — сверка после таймаута — в test/debt-adjustment.test.ts (снимок БП).
 */
const OWN_RECONCILE = new Set([
  "write.money.create_debt_adjustment",
  // Бухгалтерия — отказ; потерянный ответ — test/opening-settlements.test.ts.
  "write.money.create_opening_settlements",
  "write.warehouse.create_opening_stock",
  "write.money.create_opening_cash",
  // Синтетика находит двойника на любой отбор; потерянный ответ и повтор — test/organization-write.test.ts.
  "write.catalog.create_warehouse",
  "write.catalog.create_cash_desk",
  "write.catalog.create_nomenclature_kind",
  // Повтор подтверждения — test/delivery.test.ts.
  "write.catalog.create_delivery_point",
  "write.organization.create_organization",
  "write.organization.create_bank_account",
  "write.organization.set_responsible_person",
]);
const UT_TOOLS = new Set([
  "write.sales.create_customer_order",
  "write.purchase.create_supplier_order",
  "write.money.create_payment_request",
  "write.pricing.create_price_setting",
  "write.catalog.create_agreement",
  "write.counterparty.create_partner",
]);

function setup(schema: "bp30" | "ut11" = "bp30") {
  const conn = snapshotConnection(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_REQUIRE_PREVIEW: "false",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-reconcile-")),
    },
    schema,
  );
  const originalGet = vi.mocked(conn.client.getEntity).getMockImplementation()!;
  vi.mocked(conn.client.getEntity).mockImplementation(async (path) => {
    if (path.startsWith("InformationRegister_СчетаУчетаРасчетовСКонтрагентами("))
      throw new ODataError({ kind: "not_found", message: "Synthetic absent setting" });
    const record = await originalGet(path);
    // Выравнивание сумм: рублёвое поступление с одной строкой расшифровки без сумм.
    const unalignedReceipt = path.startsWith("Document_ПоступлениеНаРасчетныйСчет(")
      ? {
          СуммаДокумента: 100,
          РасшифровкаПлатежа: [
            {
              ...(record.РасшифровкаПлатежа as Array<Record<string, unknown>>)?.[0],
              ДоговорКонтрагента_Key: id,
              СуммаПлатежа: 0,
              СуммаВзаиморасчетов: 0,
              СтавкаНДС: "БезНДС",
            },
          ],
        }
      : {};
    if (path.startsWith("Catalog_Валюты(")) return { ...record, Code: "643" };
    return {
      ...record,
      Ref_Key: path.match(/guid'([^']+)'/)?.[1] ?? id,
      IsFolder: false,
      Parent_Key: "00000000-0000-0000-0000-000000000000",
      DataVersion: "v1",
      ВидДоговора: "Прочее",
      Партнер_Key: id,
      РасчетыВУсловныхЕдиницах: false,
      ЗапретитьИспользоватьВПроводках: false,
      Контрагент: id,
      Контрагент_Type: "StandardODATA.Catalog_Контрагенты",
      ВидОперации: "ОплатаПоставщику",
      ВалютаДокумента_Key: id,
      РасшифровкаПлатежа: [],
      ...unalignedReceipt,
    };
  });
  const originalCollection = vi.mocked(conn.client.getCollection).getMockImplementation()!;
  vi.mocked(conn.client.getCollection).mockImplementation(async (path) =>
    // Номенклатура по ссылкам — строка на каждую запрошенную (комплект и комплектующее — разные позиции).
    path.startsWith("Catalog_Номенклатура?") && /Ref_Key eq guid'/.test(decodeURIComponent(path))
      ? {
          value: [...decodeURIComponent(path).matchAll(/Ref_Key eq guid'([^']+)'/g)].map((m) => ({
            Ref_Key: m[1],
            Description: "Synthetic",
            IsFolder: false,
            DeletionMark: false,
            Услуга: false,
          })),
        }
      : path.startsWith("InformationRegister_СчетаУчетаРасчетовСКонтрагентами?")
        ? {
            value: [
              {
                Организация_Key: id,
                Контрагент_Key: id,
                Договор_Key: id,
                ВидРасчетовПоДоговору: "РасчетыВВалютеРегламентированногоУчета",
                СчетУчетаРасчетовСПоставщиком_Key: id,
                СчетУчетаАвансовВыданных_Key: id,
              },
            ],
          }
        : originalCollection(path),
  );
  // Запрос в 1С ушёл, ответ потерян: исход неизвестен, как при таймауте сети.
  vi.spyOn(conn.client, "request").mockImplementation(async (_path, method = "GET") => {
    if (method === "GET") return {} as never;
    throw new ODataError({ kind: "timeout", message: "ответ потерян (тест)" });
  });
  return { conn, tools: snapshotTools(conn) };
}

const journaled = Object.entries(setup().tools)
  .filter(
    ([name, t]) =>
      name !== "write.operation.status" &&
      // Правки, повтор которых безопасен, журнал не удерживает: test/edit-preview.test.ts.
      !/\.(update_|mark_|move_)/.test(name) &&
      t.inputSchema?.shape?.["operationId"] !== undefined,
  )
  .map(([name]) => name)
  .sort();

describe("сверка записи после потерянного ответа", () => {
  it("у каждого инструмента с operationId есть аргументы в тесте", () => {
    expect(journaled.filter((name) => !ARGS[name])).toEqual([]);
  });

  it.each(journaled.filter((name) => ARGS[name] && !RETAIL_ONLY.has(name) && !OWN_RECONCILE.has(name)))(
    "%s",
    async (name) => {
      const { conn, tools } = setup(UT_TOOLS.has(name) ? "ut11" : "bp30");
      const args = ARGS[name]!;
      const preview = await tools[name]!.handler({ ...args, confirm: false }, {});
      expect(preview.isError, preview.content?.[0]?.text).not.toBe(true);
      const operationId = preview.structuredContent?.["operationId"];
      expect(typeof operationId).toBe("string");

      const confirmed = await tools[name]!.handler({ ...args, confirm: true, operationId }, {});
      expect(confirmed.isError).toBe(true);

      const entry = await conn.client.operationEntry(String(operationId));
      expect(entry?.state).toBe("outcome_unknown");
      expect(
        entry?.refKey !== undefined || entry?.check !== undefined,
        "в журнале нет ни назначенного Ref_Key, ни проверки — после таймаута операцию не сверить",
      ).toBe(true);

      // Объект в 1С есть (GET отвечает): созданное по назначенному Ref_Key статус должен найти.
      const status = await tools["write.operation.status"]!.handler({ operationId }, {});
      const state = status.structuredContent?.["status"];
      if (entry?.refKey) expect(state).toBe("found_reconciled");
      else expect(["found_reconciled", "not_found", "unverifiable"]).toContain(state);
    },
  );

  it("самопроверка: запись без назначенного Ref_Key и без проверки видна как несверяемая", async () => {
    const { conn, tools } = setup();
    // Так журналировали группы в PR #43: prepareCreate с withRefKey: false и без check.
    const prepare = conn.client.prepareCreate.bind(conn.client);
    vi.spyOn(conn.client, "prepareCreate").mockImplementation((set, payload) =>
      prepare(set, payload, { withRefKey: false }),
    );
    const args = ARGS["write.counterparty.create_counterparty"]!;
    const preview = await tools["write.counterparty.create_counterparty"]!.handler(
      { ...args, confirm: false },
      {},
    );
    const operationId = String(preview.structuredContent?.["operationId"]);
    await tools["write.counterparty.create_counterparty"]!.handler(
      { ...args, confirm: true, operationId },
      {},
    );
    const entry = await conn.client.operationEntry(operationId);
    expect(entry?.refKey === undefined && entry?.check === undefined).toBe(true);
  });
});
