import { describe, expect, it } from "vitest";
import { callTool } from "./helpers/call-tool.js";

/**
 * search_documents, деньги Розницы и УНФ: валюта документа — «ВалютаДенежныхСредств». Раньше коннектор её не знал и
 * складывал рубли с долларами: 100 000 ₽ и 500 $ давали 100 500.
 */
const id = (n: number) => `abcdef02-0000-4000-8000-${String(n).padStart(12, "0")}`;
const [RUB, USD] = [id(900), id(901)];
const MONEY = [
  "Document_ПоступлениеНаСчет",
  "Document_РасходСоСчета",
  "Document_ПоступлениеВКассу",
  "Document_РасходИзКассы",
];

const totals = async (set: string, docs: Array<{ amount: number; currency: string }>) => {
  const rows = docs.map((d, i) => ({
    Ref_Key: id(i + 1),
    Number: `0000-00000${i + 1}`,
    Date: "2026-08-10T10:00:00",
    Posted: true,
    DeletionMark: false,
    СуммаДокумента: d.amount,
    ВалютаДенежныхСредств_Key: d.currency,
  }));
  const { result, violations } = await callTool(
    "read.document.search_documents",
    { entitySet: set, from: "2026-08-01", to: "2026-08-31" },
    (q) => (q.base === set ? rows : undefined),
    "rtl30",
  );
  expect(result.isError, result.content?.[0]?.text).toBeFalsy();
  expect(violations).toEqual([]);
  return result.structuredContent!["totals"];
};

describe.each(MONEY)("search_documents, Розница: %s", (set) => {
  it("разные валюты не складываются", async () => {
    const mixed = [
      { amount: 100_000, currency: RUB },
      { amount: 500, currency: USD },
    ];
    expect(await totals(set, mixed)).toEqual([{ entitySet: set, documents: 2, posted: { documents: 2 } }]);
  });

  it("одна валюта — сумма прежняя", async () => {
    const roubles = [
      { amount: 100_000, currency: RUB },
      { amount: 500, currency: RUB },
    ];
    expect(await totals(set, roubles)).toEqual([
      { entitySet: set, documents: 2, posted: { documents: 2, amount: 100_500 } },
    ]);
  });
});
