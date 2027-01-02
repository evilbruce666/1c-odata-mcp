import { afterEach, expect, it, vi } from "vitest";
import { callTool } from "./helpers/call-tool.js";

afterEach(() => vi.unstubAllGlobals());

/**
 * Все виды цен копии рабочей УТ 11.5 (02.01.2027): со всеми полями — 66 МБ, ответ не успевал за 30 секунд, и отчёт шёл две минуты
 * или кончался таймаутом; с нужными полями — 12 МБ и 5 секунд, ответ тот же.
 */
it.each([
  ["ut11", "ВидЦены_Key", ["Recorder"]],
  ["ka26", "ВидЦены_Key", ["Recorder"]],
  ["bp30", "ТипЦен_Key", ["Recorder"]],
  ["rtl30", "ВидЦен_Key", []],
] as const)("%s: срез цен просит у 1С только нужные поля", async (schema, kind, extra) => {
  const args = kind === "ВидЦены_Key" ? { mechanism: "legacy" } : {};
  const { result, queries, violations } = await callTool(
    "read.analytics.get_prices",
    args,
    undefined,
    schema,
  );
  expect(result.isError, result.content?.[0]?.text).toBeFalsy();
  expect(violations).toEqual([]);
  const slices = queries.filter((q) => q.fn === "SliceLast");
  expect(slices.length).toBeGreaterThan(0);
  for (const q of slices) {
    const fields = q.params.get("$select")?.split(",") ?? [];
    expect(fields).toEqual(expect.arrayContaining(["Номенклатура_Key", kind, "Цена", "Period", ...extra]));
    expect(fields.length).toBeLessThanOrEqual(6);
  }
});
