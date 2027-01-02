import { writeFileSync } from "node:fs";
import { afterAll, afterEach, beforeEach, describe, it, vi } from "vitest";
import release from "./fixtures/api-contract/release.json" with { type: "json" };
import { callServer } from "./helpers/call-tool.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";
import { CREATE_CASES } from "./helpers/metadata-snapshot.js";
import { argsFor, RETAIL_CASES, retailData, TRADE_CASES, type Schema } from "./helpers/tool-args.js";

/**
 * Ответы всех инструментов на вызовы, возможные в выпущенной версии: аргументы — по её схемам (api-contract/release.json).
 * Сам ничего не проверяет: scripts/compare-release.mjs запускает файл дважды, с прежним и новым src, и сравнивает записи.
 */
const OUT = process.env["RELEASE_ANSWERS_OUT"];
const tools = release.tools as unknown as Array<{ name: string; inputSchema: Schema }>;
const create = Object.fromEntries(CREATE_CASES) as Record<string, Record<string, unknown>>;
const answers: Record<string, unknown> = {};

describe.runIf(OUT)("ответы для сравнения выпусков", () => {
  // Дата в документах — сегодняшняя: прогоны сравнимы только с одними часами.
  beforeEach(() => void vi.useFakeTimers({ toFake: ["Date"], now: new Date("2026-12-15T09:00:00Z") }));
  afterEach(() => {
    vi.useRealTimers();
    vi.unstubAllGlobals();
  });
  afterAll(() => writeFileSync(OUT!, JSON.stringify(answers)));

  it.each(
    (["bp30", "ut11", "ka26", "rtl30"] as const).flatMap((schema) =>
      tools.map((t) => [schema, t.name, t] as [FakeSchema, string, (typeof tools)[number]]),
    ),
  )("%s %s", { timeout: 60_000 }, async (schema, name, tool) => {
    const own = {
      bp30: create[name],
      ut11: TRADE_CASES[name],
      ka26: TRADE_CASES[name],
      rtl30: RETAIL_CASES[name],
    }[schema];
    // Налог сверху и ненулевая ставка: на «БезНДС» ошибки расчёта НДС не видны.
    const props = tool.inputSchema.properties ?? {};
    const withVat = (v: Record<string, unknown>): Record<string, unknown> => ({
      ...v,
      ...("sumIncludesVat" in props ? { sumIncludesVat: false } : {}),
      ...("vatRate" in props ? { vatRate: "НДС20" } : {}),
      ...(Array.isArray(v["lines"]) && "vatRate" in (props["lines"]?.items?.properties ?? {})
        ? { lines: (v["lines"] as object[]).map((l) => ({ ...l, vatRate: "НДС20" })) }
        : {}),
    });
    const required = argsFor(tool);
    const variants = {
      required,
      all: argsFor(tool, true),
      ...(own ? { own } : {}),
      ...(JSON.stringify(props).includes("vatRate") ? { vat: withVat(own ?? required) } : {}),
    };
    for (const [variant, args] of Object.entries(variants)) {
      const data = schema === "rtl30" ? { data: retailData(name) } : {};
      const fake = fake1C({ READ_ONLY: "true" }, { schema, ...data });
      // Инструмента нет в этой версии или ответ не прошёл outputSchema: для пользователя это тоже отказ.
      const r = await callServer(fake.ctx, name, args as Record<string, unknown>).catch((e: unknown) => ({
        isError: true,
        content: [{ text: String(e) }],
        structuredContent: undefined,
      }));
      answers[`${schema} ${name} ${variant}`] = {
        error: !!r.isError,
        text: (r.content ?? [])
          .map((c) => c.text)
          .join("\n")
          .slice(0, 300),
        data: r.structuredContent ?? null,
      };
    }
  });
});
