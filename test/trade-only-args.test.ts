import { afterEach, describe, expect, it, vi } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import { CREATE_CASES, SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/**
 * Параметры Управления торговлей в документах Бухгалтерии: ответ называет те, что не применил. Раньше operationKind, вид
 * цены и статьи пропадали молча, и вызывающий считал их записанными.
 */
afterEach(() => vi.unstubAllGlobals());

const base = Object.fromEntries(CREATE_CASES);
const service = { nomenclatureRef: id, quantity: 1, price: 10, expenseAccount: "26" };
const cp = { counterpartyRef: id, contractRef: id };

const CASES: Array<[string, Record<string, unknown>, Record<string, unknown>, string]> = [
  [
    "write.sales.create_shipment",
    base["write.sales.create_shipment"]!,
    { operationKind: "РеализацияКлиенту" },
    "operationKind",
  ],
  [
    "write.purchase.create_purchase",
    base["write.purchase.create_purchase"]!,
    { operationKind: "ПриемНаКомиссию" },
    "operationKind",
  ],
  [
    "write.purchase.create_purchase",
    { ...cp, services: [service] },
    { operationKind: "ПриемНаКомиссию" },
    "operationKind",
  ],
  [
    "write.warehouse.create_return_from_customer",
    base["write.warehouse.create_return_from_customer"]!,
    { operationKind: "ВозвратТоваровОтКлиента" },
    "operationKind",
  ],
  [
    "write.warehouse.create_return_to_supplier",
    base["write.warehouse.create_return_to_supplier"]!,
    { operationKind: "ВозвратТоваровКомитенту" },
    "operationKind",
  ],
  [
    "write.warehouse.create_surplus",
    base["write.warehouse.create_surplus"]!,
    { priceKind: "Закупочная", incomeItem: "Излишки", department: "Склад" },
    "priceKind, incomeItem, department",
  ],
  [
    "write.warehouse.create_writeoff",
    base["write.warehouse.create_writeoff"]!,
    { expenseItem: "Недостачи", department: "Склад" },
    "expenseItem, department",
  ],
  [
    "write.catalog.create_contract",
    base["write.catalog.create_contract"]!,
    { settlementOrder: "orders" },
    "settlementOrder",
  ],
];

const preview = async (name: string, args: Record<string, unknown>) => {
  const { result } = await callTool(name, args);
  expect(result.isError, result.content?.[0]?.text).toBeFalsy();
  const { payload, notes = [] } = result.structuredContent as {
    payload: Record<string, unknown>;
    notes?: string[];
  };
  return { payload, notes: notes.join("\n") };
};

describe("Бухгалтерия: параметры Управления торговлей", () => {
  it.each(CASES)("%s %#: названы, документ прежний", async (name, args, extra, names) => {
    const plain = await preview(name, args);
    const r = await preview(name, { ...args, ...extra });
    expect(r.notes).toContain(`Не применены: ${names} — это параметры Управления торговлей`);
    expect({ ...r.payload, Date: "", Дата: "" }).toEqual({ ...plain.payload, Date: "", Дата: "" });
    expect(plain.notes).not.toContain("Не применены");
  });

  it("названы только переданные; серия в строке акта — тоже", async () => {
    const surplus = await preview("write.warehouse.create_surplus", {
      ...base["write.warehouse.create_surplus"],
      department: "Склад",
    });
    expect(surplus.notes).toContain("Не применены: department — ");
    const line = { nomenclatureRef: id, name: "Услуга", quantity: 1, price: 10 };
    const act = await preview("write.sales.create_services_act", {
      ...cp,
      nomenclatureGroupRef: id,
      lines: [line, { ...line, seriesRef: id }],
    });
    expect(act.notes).toContain("Не применены: lines[].seriesRef — ");
  });
});

describe("Управление торговлей: те же параметры применяются, заметки нет", () => {
  it("списание со статьёй расходов", async () => {
    const args = {
      warehouse: id,
      expenseItem: id,
      lines: [{ nomenclatureRef: id, quantity: 1 }],
    };
    const { result } = await callTool("write.warehouse.create_writeoff", args, undefined, "ut11");
    expect(result.isError, result.content?.[0]?.text).toBeFalsy();
    expect(result.content?.[0]?.text).not.toContain("Не применены");
  });
});
