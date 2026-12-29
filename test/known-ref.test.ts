import { describe, expect, it } from "vitest";
import { ODataError } from "../src/odata/errors.js";
import { callTool } from "./helpers/call-tool.js";
import type { FakeOptions, FakeQuery } from "./helpers/fake-1c.js";

/**
 * Ссылка из другой базы: пустой ответ на неё читался как «продаж не было». Проверяются все инструменты чтения, которые
 * отбирают по ссылке и без проверки ответили бы нулём. Данные вымышленные.
 */
const REF = "abcdef01-0000-4000-8000-000000000001";
const PERIOD = { from: "2026-01-01", to: "2026-12-31" };
type Schema = NonNullable<FakeOptions["schema"]>;

const CASES: Array<[name: string, args: Record<string, unknown>, catalog: string, schema: Schema]> = [
  ["read.counterparty.list_contracts", { counterpartyRef: REF }, "Catalog_Контрагенты", "bp30"],
  ["read.counterparty.get_customer_history", { ref: REF }, "Catalog_Контрагенты", "bp30"],
  ["read.counterparty.get_supplier_history", { ref: REF }, "Catalog_Контрагенты", "ka26"],
  ["read.document.search_documents", { counterpartyRef: REF }, "Catalog_Контрагенты", "bp30"],
  [
    "read.document.search_documents",
    { counterpartyRef: REF, entitySet: "Document_РеализацияТоваровУслуг" },
    "Catalog_Контрагенты",
    "bp30",
  ],
  ["read.document.search_documents", { responsibleRef: REF }, "Catalog_Пользователи", "bp30"],
  [
    "read.analytics.get_payments_breakdown",
    { counterpartyRef: REF, ...PERIOD },
    "Catalog_Контрагенты",
    "bp30",
  ],
  [
    "read.analytics.get_payments_breakdown",
    { counterpartyRef: REF, ...PERIOD },
    "Catalog_Контрагенты",
    "ka26",
  ],
  ["read.analytics.get_sales_breakdown", { counterpartyRef: REF, ...PERIOD }, "Catalog_Контрагенты", "bp30"],
  [
    "read.analytics.get_sales_breakdown",
    { contractRef: REF, ...PERIOD },
    "Catalog_ДоговорыКонтрагентов",
    "bp30",
  ],
  [
    "read.analytics.get_purchases_breakdown",
    { counterpartyRef: REF, ...PERIOD },
    "Catalog_Контрагенты",
    "bp30",
  ],
  ["read.analytics.get_deal_history", { contractRef: REF }, "Catalog_ДоговорыКонтрагентов", "bp30"],
  [
    "read.accounting.get_account_card",
    { account: "62", counterpartyRef: REF, ...PERIOD },
    "Catalog_Контрагенты",
    "bp30",
  ],
  [
    "read.accounting.get_balance_origin",
    { account: "62", counterpartyRef: REF },
    "Catalog_Контрагенты",
    "bp30",
  ],
  ["read.crm.get_deals", { managerRef: REF }, "Catalog_Пользователи", "ka26"],
];

/** База, в которой есть только catalog с этой ссылкой (или без неё): документов и движений нет. */
const empty =
  (catalog: string, answer: () => Record<string, unknown>[]) =>
  (q: FakeQuery): Record<string, unknown>[] | undefined => {
    if (q.base === catalog && (q.params.get("$filter") ?? "").includes(REF)) return answer();
    return /^(Document_|AccountingRegister_|InformationRegister_|AccumulationRegister_)/.test(q.base) ||
      (q.params.get("$filter") ?? "").includes(REF) ||
      q.base === "Catalog_СделкиСКлиентами"
      ? []
      : undefined;
  };
const textOf = (r: { content?: Array<{ text: string }> }) => (r.content ?? []).map((c) => c.text).join("\n");

describe.each(CASES)("%s %j", (name, args, catalog, schema) => {
  it("ссылки в базе нет — отказ, а не ноль", async () => {
    const { result, violations } = await callTool(
      name,
      args,
      empty(catalog, () => []),
      schema,
    );
    expect(result.isError, textOf(result).slice(0, 300)).toBe(true);
    expect(textOf(result)).toMatch(/не найден в базе default: Ref_Key действует только в своей базе/);
    expect(violations).toEqual([]);
  });

  it("объект есть, данных нет — обычный пустой ответ без пометки", async () => {
    const { result } = await callTool(
      name,
      args,
      empty(catalog, () => [{ Ref_Key: REF }]),
      schema,
    );
    expect(result.isError, textOf(result).slice(0, 300)).toBeFalsy();
    expect(textOf(result)).not.toContain("не проверено, есть ли");
  });

  it("справочник не прочитан — ответ остаётся с пометкой", async () => {
    const denied = () => {
      throw new ODataError({ kind: "auth", message: "нет прав" });
    };
    const { result } = await callTool(name, args, empty(catalog, denied), schema);
    expect(result.isError, textOf(result).slice(0, 300)).toBeFalsy();
    expect(textOf(result)).toContain("Ответ неполный: не проверено, есть ли в этой базе");
  });
});

it("справочник закрыт в OData — ответ остаётся с пометкой", async () => {
  const { result } = await callTool(
    "read.analytics.get_sales_breakdown",
    { counterpartyRef: REF, ...PERIOD },
    empty("Catalog_Контрагенты", () => []),
    "bp30",
    ["Catalog_Контрагенты"],
  );
  expect(result.isError, textOf(result).slice(0, 300)).toBeFalsy();
  expect(textOf(result)).toContain("не проверено, есть ли в этой базе контрагент");
});

it("физлицо в банковских документах — не чужая ссылка", async () => {
  const { result } = await callTool(
    "read.analytics.get_payments_breakdown",
    { counterpartyRef: REF, ...PERIOD },
    empty("Catalog_ФизическиеЛица", () => [{ Ref_Key: REF }]),
    "bp30",
  );
  expect(result.isError, textOf(result).slice(0, 300)).toBeFalsy();
});

it("пустая ссылка — законный отбор «без договора»", async () => {
  const { result } = await callTool(
    "read.analytics.get_sales_breakdown",
    { contractRef: "00000000-0000-0000-0000-000000000000", ...PERIOD },
    empty("Catalog_ДоговорыКонтрагентов", () => []),
  );
  expect(result.isError, textOf(result).slice(0, 300)).toBeFalsy();
});

it("данные нашлись — справочник о ссылке не спрашивают", async () => {
  const { result, queries } = await callTool("read.analytics.get_sales_breakdown", {
    counterpartyRef: REF,
    groupBy: "total",
    ...PERIOD,
  });
  expect(result.isError, textOf(result).slice(0, 300)).toBeFalsy();
  expect(result.structuredContent!["documents"]).toBeGreaterThan(0);
  expect(queries.filter((q) => q.base === "Catalog_Контрагенты")).toEqual([]);
});

it.each(["read.accounting.get_account_card", "read.accounting.get_balance_origin"])(
  "%s: неизвестное субконто — пометка, а не отказ: видов субконто много",
  async (name) => {
    const args = { account: "62", dimensionRef: REF, ...(name.endsWith("card") ? PERIOD : {}) };
    const foreign = await callTool(
      name,
      args,
      empty("Catalog_ДоговорыКонтрагентов", () => []),
    );
    expect(foreign.result.isError, textOf(foreign.result).slice(0, 300)).toBeFalsy();
    expect(textOf(foreign.result)).toContain("не проверено, есть ли в этой базе объект");
    const known = await callTool(
      name,
      args,
      empty("Catalog_ДоговорыКонтрагентов", () => [{ Ref_Key: REF }]),
    );
    expect(textOf(known.result)).not.toContain("не проверено, есть ли");
  },
);
