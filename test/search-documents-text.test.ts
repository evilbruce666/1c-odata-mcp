import { afterEach, describe, expect, it, vi } from "vitest";
import type { CallToolResult } from "@modelcontextprotocol/server";
import { createServer } from "../src/mcp/server.js";
import { fake1C } from "./helpers/fake-1c.js";

function searchDocuments(ctx: ReturnType<typeof fake1C>["ctx"]) {
  const tools = (
    createServer(ctx) as unknown as {
      _registeredTools: Record<string, { handler: (args: object, extra: object) => Promise<CallToolResult> }>;
    }
  )._registeredTools;
  return (args: object) =>
    tools["read.document.search_documents"]!.handler(
      { postedOnly: false, limit: 50, offset: 0, ...args },
      {},
    );
}
const textOf = (r: CallToolResult) => JSON.stringify(r.content);
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

/** Отбор, который ушёл в 1С по документу entitySet. */
async function filterFor(args: Record<string, unknown>, schema?: "bp30" | "ut11") {
  const f = fake1C({}, schema ? { schema } : {});
  const getCollection = vi.spyOn(f.conn.client, "getCollection");
  const r = await searchDocuments(f.ctx)(args);
  const sent = getCollection.mock.calls
    .map((c) => decodeURIComponent(String(c[0])))
    .find((p) => p.startsWith(String(args["entitySet"])));
  return { r, sent: sent ?? "", f };
}

describe("search_documents: назначение, комментарий, вид операции, сумма «до»", () => {
  it("purposeContains — подстрокой на стороне 1С; другое значение — другой отбор", async () => {
    const a = await filterFor({ entitySet: "Document_СписаниеСРасчетногоСчета", purposeContains: "аренда" });
    expect(a.r.isError, textOf(a.r)).toBeFalsy();
    expect(a.sent).toContain("substringof('аренда', НазначениеПлатежа)");
    const b = await filterFor({ entitySet: "Document_СписаниеСРасчетногоСчета", purposeContains: "связь" });
    expect(b.sent).toContain("substringof('связь', НазначениеПлатежа)");
    expect(a.f.violations).toEqual([]);
  });

  it("commentContains — по комментарию", async () => {
    const { r, sent, f } = await filterFor({
      entitySet: "Document_РеализацияТоваровУслуг",
      commentContains: "Ozon",
    });
    expect(r.isError, textOf(r)).toBeFalsy();
    expect(sent).toContain("substringof('Ozon', Комментарий)");
    expect(f.violations).toEqual([]);
  });

  it("operationKind — ВидОперации в Бухгалтерии", async () => {
    const { r, sent } = await filterFor({
      entitySet: "Document_ПоступлениеНаРасчетныйСчет",
      operationKind: "ОплатаПокупателя",
    });
    expect(r.isError, textOf(r)).toBeFalsy();
    expect(sent).toContain("ВидОперации eq 'ОплатаПокупателя'");
  });

  it("operationKind — ХозяйственнаяОперация в Управлении торговлей", async () => {
    const { r, sent } = await filterFor(
      { entitySet: "Document_РеализацияТоваровУслуг", operationKind: "РеализацияКлиенту" },
      "ut11",
    );
    expect(r.isError, textOf(r)).toBeFalsy();
    expect(sent).toContain("ХозяйственнаяОперация eq 'РеализацияКлиенту'");
  });

  it("maxAmount — сумма «до», вместе с minAmount — диапазон", async () => {
    const { sent } = await filterFor({
      entitySet: "Document_РеализацияТоваровУслуг",
      minAmount: 100,
      maxAmount: 5000,
    });
    expect(sent).toContain("СуммаДокумента ge 100");
    expect(sent).toContain("СуммаДокумента le 5000");
  });

  it("у документа нет назначения платежа — явный отказ, а не поиск без фильтра", async () => {
    const f = fake1C();
    const r = await searchDocuments(f.ctx)({
      entitySet: "Document_РеализацияТоваровУслуг",
      purposeContains: "аренда",
    });
    expect(r.isError).toBe(true);
    expect(textOf(r)).toContain("purposeContains неприменим");
  });

  it("по всем видам: документы без поля назначения пропускаются, банк ищется", async () => {
    const f = fake1C();
    const getCollection = vi.spyOn(f.conn.client, "getCollection");
    const r = await searchDocuments(f.ctx)({ kind: "bank", purposeContains: "аренда" });
    expect(r.isError, textOf(r)).toBeFalsy();
    const sent = getCollection.mock.calls.map((c) => decodeURIComponent(String(c[0])));
    expect(
      sent.some((p) => p.startsWith("Document_") && p.includes("substringof('аренда', НазначениеПлатежа)")),
    ).toBe(true);
  });
});
