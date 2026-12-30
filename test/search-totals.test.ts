import { describe, expect, it } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import type { FakeQuery } from "./helpers/fake-1c.js";

/**
 * Итоги, которые модель раньше складывала сама или получала неверными (замер точности 30.12.2026). Данные вымышленные.
 */
const SALES = "Document_РеализацияТоваровУслуг";
const OUT = "Document_СписаниеСРасчетногоСчета";
const ORDER = "Document_ПлатежноеПоручение";
const PERIOD = { from: "2026-07-01", to: "2026-09-30" };
const id = (n: number) => `abcdef02-0000-4000-8000-${String(n).padStart(12, "0")}`;
const RUB = id(900);
const doc = (n: number, extra: Record<string, unknown> = {}) => ({
  Ref_Key: id(n),
  Number: `0000-${String(n).padStart(6, "0")}`,
  Date: "2026-08-10T10:00:00",
  Posted: true,
  DeletionMark: false,
  СуммаДокумента: 10.1,
  ВалютаДокумента_Key: RUB,
  ...extra,
});
const search = (rows: Record<string, unknown>[], args: Record<string, unknown>, set = SALES) =>
  callTool("read.document.search_documents", { ...PERIOD, ...args }, (q: FakeQuery) =>
    q.base === set
      ? rows.slice(
          Number(q.params.get("$skip") ?? 0),
          Number(q.params.get("$skip") ?? 0) + Number(q.params.get("$top") ?? 1e6),
        )
      : q.base.startsWith("Document_")
        ? []
        : undefined,
  );

describe("search_documents: итог по всем найденным", () => {
  const rows = [
    doc(1),
    doc(2),
    doc(3),
    doc(4, { Posted: false, СуммаДокумента: 7 }),
    doc(5, { Posted: false, DeletionMark: true, СуммаДокумента: 500 }),
  ];
  const WANT = {
    entitySet: SALES,
    documents: 5,
    posted: { documents: 3, amount: 30.3 },
    unposted: { documents: 1, amount: 7 },
    deletionMarked: 1,
  };

  it("всё поместилось — проведённые, черновики и помеченные порознь", async () => {
    const { result, queries } = await search(rows, { entitySet: SALES });
    expect(result.structuredContent).toMatchObject({ count: 5, totals: [WANT] });
    expect(queries.filter((q) => q.base === SALES)).toHaveLength(1);
  });

  it("регламентная операция: признак проведения не выдаётся за черновик", async () => {
    const set = "Document_РегламентнаяОперация";
    const done = [1, 2].map((n) => ({ ...doc(n), Posted: false, Состояние: "Выполнена" }));
    const { result } = await search(done, { entitySet: set }, set);
    expect(result.structuredContent!["totals"]).toEqual([{ entitySet: set, documents: 2 }]);
  });

  it("не поместилось в limit — итога нет; totals=true читает всё, строк на странице столько же", async () => {
    const part = await search(rows, { entitySet: SALES, limit: 2 });
    expect(part.result.structuredContent).toMatchObject({ count: 2, truncated: true });
    expect(part.result.structuredContent).not.toHaveProperty("totals");
    const full = await search(rows, { entitySet: SALES, limit: 2, totals: true });
    expect(full.result.structuredContent).toMatchObject({
      count: 2,
      truncated: true,
      nextOffset: 2,
      totals: [WANT],
    });
  });

  it("по виду: прочитано не всё — more, а found не выдаётся за число документов", async () => {
    const part = await search(rows, { kind: "sales", limit: 2 });
    expect(part.result.structuredContent!["searched"]).toContainEqual({
      entitySet: SALES,
      found: 3,
      more: true,
    });
    const full = await search(rows, { kind: "sales", limit: 2, totals: true });
    expect(full.result.structuredContent!["searched"]).toContainEqual({ entitySet: SALES, found: 5 });
    expect(full.result.structuredContent!["totals"]).toEqual([WANT]);
  });

  it("разные валюты не складываются", async () => {
    const { result } = await search([doc(1), doc(2, { ВалютаДокумента_Key: id(901) })], { entitySet: SALES });
    expect(result.structuredContent!["totals"]).toEqual([
      { entitySet: SALES, documents: 2, posted: { documents: 2 } },
    ]);
  });

  it("unpostedOnly — отбор на сервере, без помеченных; вместе с postedOnly — отказ", async () => {
    const { queries } = await search([], { entitySet: SALES, unpostedOnly: true });
    const filter = queries.find((q) => q.base === SALES)!.params.get("$filter")!;
    expect(filter).toContain("Posted eq false");
    expect(filter).toContain("DeletionMark eq false");
    const both = await search([], { entitySet: SALES, unpostedOnly: true, postedOnly: true });
    expect(both.result.isError).toBe(true);
  });
});

it("get_taxes_paid: платёжное поручение не прибавляется к списанию по нему", async () => {
  const { result, queries } = await callTool("read.analytics.get_taxes_paid", PERIOD, (q) =>
    q.base === OUT || q.base === ORDER ? [doc(1, { СуммаДокумента: 1000 })] : undefined,
  );
  expect(result.structuredContent).toMatchObject({ total: 1000, documents: 1 });
  expect(queries.some((q) => q.base === ORDER)).toBe(false);
});

it("get_payments_breakdown: банк и касса порознь", async () => {
  const { result } = await callTool(
    "read.analytics.get_payments_breakdown",
    { ...PERIOD, direction: "out" },
    (q) =>
      q.base === OUT
        ? [doc(1, { СуммаДокумента: 1000 })]
        : q.base === "Document_РасходныйКассовыйОрдер"
          ? [doc(2, { СуммаДокумента: 5 })]
          : undefined,
  );
  expect(result.structuredContent).toMatchObject({
    outflow: 1005,
    byDocument: {
      [OUT]: { documents: 1, sum: 1000 },
      Document_РасходныйКассовыйОрдер: { documents: 1, sum: 5 },
    },
  });
});
