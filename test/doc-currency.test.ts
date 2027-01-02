import { describe, expect, it } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import type { FakeSchema } from "./helpers/fake-1c.js";

/** Сумма документа — в его валюте: 100 000 ₽ и 500 $ не дают 100 500 ни в одном отчёте, который складывает документы. */
const g = (n: number) => `66666666-0000-4000-8000-${String(n).padStart(12, "0")}`;
const [RUB, USD] = [g(1), g(2)];
const RATES = [
  { Ref_Key: RUB, Description: "RUB", Code: "643" },
  { Ref_Key: USD, Description: "USD", Code: "840" },
];
const FIELDS: Record<FakeSchema, string> = {
  bp30: "ВалютаДокумента_Key",
  ut11: "Валюта_Key",
  ka26: "Валюта_Key",
  rtl30: "ВалютаДенежныхСредств_Key",
};
const SETS: Record<FakeSchema, { bank: string; sale: string; tax: Record<string, string> }> = {
  bp30: {
    bank: "Document_ПоступлениеНаРасчетныйСчет",
    sale: "Document_РеализацияТоваровУслуг",
    tax: { set: "Document_СписаниеСРасчетногоСчета" },
  },
  ut11: {
    bank: "Document_ПоступлениеБезналичныхДенежныхСредств",
    sale: "Document_РеализацияТоваровУслуг",
    tax: { set: "Document_СписаниеБезналичныхДенежныхСредств" },
  },
  ka26: {
    bank: "Document_ПоступлениеБезналичныхДенежныхСредств",
    sale: "Document_РеализацияТоваровУслуг",
    tax: { set: "Document_СписаниеБезналичныхДенежныхСредств" },
  },
  rtl30: { bank: "Document_ПоступлениеНаСчет", sale: "", tax: { set: "Document_РасходСоСчета" } },
};
const doc = (schema: FakeSchema, n: number, sum: number, currency: string) => ({
  Ref_Key: g(n),
  Number: String(n),
  Date: "2026-08-10T00:00:00",
  Posted: true,
  СуммаДокумента: sum,
  [FIELDS[schema]]: currency,
});
const period = { from: "2026-08-01", to: "2026-08-31" };
type Sc = Record<string, unknown>;

async function report(schema: FakeSchema, name: string, set: string, docs: unknown[], args: Sc = {}) {
  const { result, violations, queries } = await callTool(
    name,
    { ...period, ...args },
    (q) => {
      if (q.base === "Catalog_Валюты") return RATES;
      if (q.base === set) return docs as Sc[];
      return q.base.startsWith("Document_") ? [] : undefined;
    },
    schema,
  );
  expect(result.isError, result.content?.[0]?.text).toBeFalsy();
  expect(violations).toEqual([]);
  return {
    sc: result.structuredContent as Sc,
    text: result.content?.map((c) => c.text).join("") ?? "",
    currencies: queries.filter((q) => q.base === "Catalog_Валюты").length,
  };
}

describe.each(["bp30", "ut11", "ka26", "rtl30"] as const)("%s", (schema) => {
  const s = SETS[schema];
  const cases: Array<[string, string, string, boolean]> = [
    ["read.analytics.get_cashflow", s.bank, "inflow", false],
    ["read.analytics.get_payments_breakdown", s.bank, "inflow", false],
    ["read.analytics.get_taxes_paid", s.tax["set"]!, "total", true],
    ...(s.sale
      ? ([
          ["read.analytics.get_sales", s.sale, "total", true],
          ["read.analytics.get_sales_breakdown", s.sale, "total", true],
        ] as Array<[string, string, string, boolean]>)
      : []),
  ];
  it.each(cases)("%s: рубли — в итоге, доллары — отдельно", async (name, set, field, flat) => {
    const rub = doc(schema, 11, 100_000, RUB);
    const usd = doc(schema, 12, 500, USD);
    const { sc, text } = await report(schema, name, set, [rub, usd]);
    expect(sc[field]).toBe(100_000);
    const isIn = field === "inflow";
    expect(sc["otherCurrencies"]).toEqual([
      {
        // В снимке Розницы, как и на живой базе, справочника валют нет: валюта — ссылкой.
        currency: schema === "rtl30" ? USD : "USD",
        documents: 1,
        ...(flat ? { amount: 500 } : { inflow: isIn ? 500 : 0, outflow: isIn ? 0 : 500 }),
      },
    ]);
    expect(String(sc["note"])).toContain(schema === "rtl30" ? "в otherCurrencies" : "Итоги — в валюте RUB");
    if (schema === "rtl30") expect(text).toContain("опубликуйте справочник «Валюты»");

    const one = await report(schema, name, set, [rub, doc(schema, 13, 1, RUB)]);
    expect(one.sc[field]).toBe(100_001);
    expect(one.sc).not.toHaveProperty("otherCurrencies");
    expect(one.currencies, "одна валюта — одно чтение справочника").toBeLessThanOrEqual(1);
    expect(String(one.sc["note"] ?? "")).not.toContain("Итоги — в валюте");
  });
});

it("основная — рубль, даже если долларовых документов больше; пустая валюта — основная", async () => {
  const docs = [
    doc("bp30", 1, 10, USD),
    doc("bp30", 2, 20, USD),
    doc("bp30", 3, 7, RUB),
    doc("bp30", 4, 1, "00000000-0000-0000-0000-000000000000"),
  ];
  const { sc } = await report("bp30", "read.analytics.get_cashflow", SETS.bp30.bank, docs);
  expect(sc).toMatchObject({ inflow: 8, otherCurrencies: [{ currency: "USD", documents: 2, inflow: 30 }] });
});

describe("одна чужая валюта", () => {
  const NONE = "00000000-0000-0000-0000-000000000000";
  const ask = (docs: unknown[]) =>
    report("bp30", "read.analytics.get_cashflow", SETS.bp30.bank, docs).then((r) => r.sc);

  it("документы без валюты рядом с долларами — рубли: не складываются", async () => {
    const sc = await ask([doc("bp30", 1, 100_000, NONE), doc("bp30", 2, 500, USD), doc("bp30", 3, 1, USD)]);
    expect(sc).toMatchObject({
      inflow: 100_000,
      otherCurrencies: [{ currency: "USD", documents: 2, inflow: 501 }],
    });
    expect(sc["note"]).toContain("Итоги — в валюте учёта");
  });

  it("справочник валют закрыт — суммы сложены, но ответ об этом предупреждает", async () => {
    const { result } = await callTool(
      "read.analytics.get_cashflow",
      period,
      (q) =>
        q.base === SETS.bp30.bank
          ? [doc("bp30", 1, 100, NONE), doc("bp30", 2, 5, USD)]
          : q.base.startsWith("Document_")
            ? []
            : undefined,
      "bp30",
      ["Catalog_Валюты"],
    );
    expect(result.isError).toBeFalsy();
    expect(JSON.stringify(result)).toContain("итог может смешивать валюты");
  });

  it("все документы в долларах: итог назван долларовым", async () => {
    const sc = await ask([doc("bp30", 1, 500, USD), doc("bp30", 2, 1, USD)]);
    expect(sc["inflow"]).toBe(501);
    expect(sc).not.toHaveProperty("otherCurrencies");
    expect(sc["note"]).toContain("Итоги — в валюте USD");
  });

  it("все без валюты или в рублях с пустыми — ответ прежний", async () => {
    for (const docs of [[doc("bp30", 1, 5, NONE)], [doc("bp30", 1, 5, NONE), doc("bp30", 2, 6, RUB)]]) {
      const sc = await ask(docs);
      expect(sc["inflow"]).toBe(docs.length === 1 ? 5 : 11);
      expect(String(sc["note"] ?? "")).not.toContain("Итоги — в валюте");
    }
  });
});

it("история сделки: валюта — у каждого события, итоги — в рублях", async () => {
  const purpose = { НазначениеПлатежа: "по договору 77" };
  const { sc } = await report(
    "bp30",
    "read.analytics.get_deal_history",
    SETS.bp30.bank,
    [
      { ...doc("bp30", 1, 100, RUB), ...purpose },
      { ...doc("bp30", 2, 5, USD), ...purpose },
    ],
    { dealKey: "77" },
  );
  expect(sc).toMatchObject({ events: 2, inflow: 100, otherCurrencies: [{ currency: "USD", inflow: 5 }] });
  expect((sc["items"] as Sc[]).map((i) => i["currency"])).toEqual(["RUB", "USD"]);
});
