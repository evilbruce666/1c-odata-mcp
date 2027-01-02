import { afterEach, describe, expect, it, vi } from "vitest";
import { callServer, callTool, type ToolResult } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";

/**
 * Проверка месяца видит черновики всех документов, которые меняют учёт, — и тех, что создаёт сам коннектор
 * (create_commission_report, create_correction, create_assembly). Раньше при них отвечала «Все документы месяца проведены».
 */
afterEach(() => vi.unstubAllGlobals());

const TOOL = "read.accounting.check_month_close";
const DRAFTS = [
  "Document_ОтчетКомитентуОПродажах",
  "Document_КорректировкаРеализации",
  "Document_КорректировкаПоступления",
  "Document_КомплектацияНоменклатуры",
  "Document_ОплатаПлатежнойКартой",
];
const unposted = (r: ToolResult) => {
  expect(r.isError, r.content?.[0]?.text).toBeFalsy();
  const checks = r.structuredContent!["checks"] as Array<{ id: string; status: string; message: string }>;
  return checks.find((c) => c.id === "unposted")!;
};
const draft = {
  Ref_Key: "abcdef02-0000-4000-8000-000000000001",
  Number: "0000-000007",
  Date: "2026-08-20T12:00:00",
  СуммаДокумента: 5000,
};

describe("check_month_close: непроведённые документы", () => {
  it.each(DRAFTS)("черновик %s назван", async (set) => {
    const { result, violations } = await callTool(TOOL, { month: "2026-08" }, (q) => {
      if (!q.base.startsWith("Document_")) return undefined;
      return q.base === set && (q.params.get("$filter") ?? "").includes("Posted eq false") ? [draft] : [];
    });
    expect(violations).toEqual([]);
    expect(unposted(result)).toMatchObject({
      status: "warning",
      items: [{ document: set.replace("Document_", ""), number: "0000-000007" }],
    });
  });

  it("черновиков нет — «Все документы месяца проведены»", async () => {
    const { result } = await callTool(TOOL, { month: "2026-08" }, (q) =>
      q.base.startsWith("Document_") ? [] : undefined,
    );
    expect(unposted(result)).toMatchObject({ status: "ok", message: "Все документы месяца проведены." });
  });

  it.each([
    [403, "Доступ запрещён"],
    [500, "Нарушение прав доступа!"],
  ])("нет прав на один вид документов (%s) — отчёт отвечает и называет его", async (status, message) => {
    const fake = fake1C(
      { READ_ONLY: "true", ODATA_RETRIES: "0" },
      { data: (q) => (q.base.startsWith("Document_") ? [] : undefined) },
    );
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) =>
      decodeURIComponent(String(url)).includes("/Document_КорректировкаПоступления?")
        ? new Response(JSON.stringify({ "odata.error": { code: "-1", message: { value: message } } }), {
            status,
          })
        : inner(url, init),
    );
    const check = unposted(await callServer(fake.ctx, TOOL, { month: "2026-08" }));
    expect(check.status).toBe("warning");
    expect(check.message).toContain("среди проверенных нет");
    expect(check.message).toContain("Не проверены, нет доступа: Корректировка поступления");
  });

  it("черновик найден, а другой вид закрыт — назван и непроверенный; обычный сбой 1С — ошибка", async () => {
    const run = (status: number) => {
      const fake = fake1C(
        { READ_ONLY: "true", ODATA_RETRIES: "0" },
        { data: (q) => (q.base === DRAFTS[0] ? [draft] : q.base.startsWith("Document_") ? [] : undefined) },
      );
      const inner = globalThis.fetch;
      vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) =>
        decodeURIComponent(String(url)).includes("/Document_КорректировкаПоступления?")
          ? new Response("{}", { status })
          : inner(url, init),
      );
      return callServer(fake.ctx, TOOL, { month: "2026-08" });
    };
    expect(unposted(await run(403)).message).toMatch(/1 документ[\s\S]*Не проверены, нет доступа/);
    expect((await run(500)).isError).toBe(true);
  });
});
