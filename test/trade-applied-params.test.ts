import { describe, expect, it } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";
import { TRADE_CASES } from "./helpers/tool-args.js";

/** УТ и КА: банковский счёт и дата оплаты записываются, а лишнее для документа или операции названо. */
type Row = Record<string, unknown>;
const line = { nomenclatureRef: id, quantity: 2, price: 50, vatRate: "БезНДС" };
const CASES: Record<string, Row> = {
  ...TRADE_CASES,
  "write.sales.create_invoice": { counterpartyRef: id, lines: [line] },
  "write.purchase.create_purchase": { counterpartyRef: id, warehouse: id, lines: [line] },
  "write.purchase.create_supplier_order": { counterpartyRef: id, warehouse: id, lines: [line] },
};
async function preview(name: string, args: Row) {
  const { result, violations } = await callTool(
    name,
    { ...CASES[name], ...args },
    // Второй счёт организации: отправитель и получатель денег — разные.
    (q) =>
      "fromBankAccount" in args && q.base === "Catalog_БанковскиеСчетаОрганизаций"
        ? [
            { Ref_Key: id, Description: "Первый" },
            { Ref_Key: id.replace(/^./, "9"), Description: "Второй" },
          ]
        : undefined,
    "ut11",
  );
  expect(result.isError, result.content?.[0]?.text).toBeFalsy();
  expect(violations).toEqual([]);
  const sc = result.structuredContent as { payload: Row; notes?: string[] };
  return { payload: sc.payload, notes: (sc.notes ?? []).join("\n") };
}

it.each([
  ["write.sales.create_invoice", "БанковскийСчет_Key"],
  ["write.sales.create_shipment", "БанковскийСчетОрганизации_Key"],
  ["write.sales.create_act", "БанковскийСчетОрганизации_Key"],
])("%s: банковский счёт — в %s", async (name, field) => {
  const r = await preview(name, { orgBankAccount: id });
  expect(r.payload).toMatchObject({ [field]: id });
  expect(r.notes).not.toContain("Не применены");
  expect((await preview(name, {})).payload).not.toHaveProperty(field);
});

it.each([
  ["write.purchase.create_purchase", "КредитПослеПоступления", "ОтДатыОтгрузки"],
  ["write.purchase.create_supplier_order", "КредитПослеПоступления", "ОтДатыЗаказа"],
  ["write.sales.create_customer_order", "КредитПослеОтгрузки", "ОтДатыЗаказа"],
])("%s: дата оплаты — один этап на всю сумму; не названа — этапов нет", async (name, kind, from) => {
  const r = await preview(name, { paymentDueDate: "2027-02-15" });
  expect(r.payload["ЭтапыГрафикаОплаты"]).toMatchObject([
    {
      ВариантОплаты: kind,
      ВариантОтсчета: from,
      ДатаПлатежа: "2027-02-15T00:00:00",
      ПроцентПлатежа: 100,
      СуммаПлатежа: r.payload["СуммаДокумента"],
    },
  ]);
  expect((await preview(name, {})).payload).not.toHaveProperty("ЭтапыГрафикаОплаты");
});

describe("лишнее названо", () => {
  it.each([
    ["write.sales.create_invoice", { agreementRef: id, vatTaxation: "x" }, "agreementRef, vatTaxation"],
    ["write.sales.create_invoice", { lines: [{ ...line, content: "за июль" }] }, "lines[].content"],
    ["write.purchase.create_purchase", { basisRef: id }, "basisRef"],
    ["write.warehouse.create_return_to_supplier", { paymentDueDate: "2027-02-15" }, "paymentDueDate"],
    ["write.money.create_payment", { person: "Тест", incomeItem: "x" }, "incomeItem, person"],
    [
      "write.money.create_payment",
      {
        operationKind: "ПоступлениеДенежныхСредствСДругогоСчета",
        counterpartyRef: undefined,
        contractRef: undefined,
        orgBankAccount: id,
        fromBankAccount: "Второй",
        cashflowItem: id,
      },
      "cashflowItem",
    ],
  ] as Array<[string, Row, string]>)("%s %j", async (name, args, names) => {
    expect((await preview(name, args)).notes).toContain(`Не применены: ${names} —`);
  });
});
