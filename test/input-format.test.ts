import { readFileSync } from "node:fs";
import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { createServer } from "../src/mcp/server.js";
import { formatProblems } from "../src/mcp/input-format.js";
import { fake1C } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/**
 * Формат дат и ссылок во входе записи (src/mcp/input-format.ts): «16.12.2026» в поле даты и «Гвозди» в поле Ref_Key
 * раньше доходили до POST. Метрика: у каждого инструмента записи каждое такое поле (в корне и в строках) с неверным
 * значением даёт отказ без единой записи в 1С; верные значения проходят как раньше (общий прогон test/fake-1c.test.ts).
 */

type Schema = { type?: string; properties?: Record<string, Schema>; items?: Schema; required?: string[] };
const manifest = JSON.parse(readFileSync(new URL("../manifest.json", import.meta.url), "utf8")) as {
  tools: Array<{ name: string; inputSchema: Schema }>;
};
const DATES = new Set(["date", "paymentDueDate", "incomingDate", "paymentDate", "documentDate"]);

/** Пути полей даты и ссылок в схеме: «date», «lines[].nomenclatureRef». Бюджетные реквизиты не проверяются. */
function fields(s: Schema, path = ""): Array<{ path: string; kind: "date" | "ref" }> {
  const out: Array<{ path: string; kind: "date" | "ref" }> = [];
  for (const [k, v] of Object.entries(s.properties ?? {})) {
    if (k === "budget") continue;
    const at = path ? `${path}.${k}` : k;
    if (v.type === "string" && DATES.has(k)) out.push({ path: at, kind: "date" });
    else if (v.type === "string" && (k === "ref" || k.endsWith("Ref"))) out.push({ path: at, kind: "ref" });
    else if (v.type === "array" && v.items?.type === "object") out.push(...fields(v.items, `${at}[]`));
    else if (v.type === "object") out.push(...fields(v, at));
  }
  return out;
}

/** Аргументы с одним испорченным полем: строки — массив из одной строки с этим полем. */
function withBad(path: string, value: string): Record<string, unknown> {
  const parts = path.split(".");
  const root: Record<string, unknown> = {};
  let cur: Record<string, unknown> = root;
  parts.forEach((p, i) => {
    const last = i === parts.length - 1;
    if (p.endsWith("[]")) {
      const row: Record<string, unknown> = {};
      cur[p.slice(0, -2)] = [row];
      cur = row;
    } else if (last) cur[p] = value;
    else {
      const obj: Record<string, unknown> = {};
      cur[p] = obj;
      cur = obj;
    }
  });
  return root;
}

describe("formatProblems", () => {
  it("даты, ссылки, строки; бюджетные реквизиты и дата цены — не проверяются", () => {
    expect(
      formatProblems("write.x", {
        date: "16.12.2026",
        counterpartyRef: "Ромашка",
        lines: [{ nomenclatureRef: id }, { nomenclatureRef: "Гвозди" }],
        budget: { date: "0", period: "МС.12.2026" },
      }),
    ).toEqual([
      "date «16.12.2026» — нужна дата YYYY-MM-DD",
      expect.stringContaining("counterpartyRef «Ромашка» — нужен Ref_Key"),
      expect.stringContaining("lines[].nomenclatureRef «Гвозди» — нужен Ref_Key"),
    ]);
    expect(formatProblems("write.x", { date: "2026-12-16", ref: `{${id}}`, contractRef: "" })).toEqual([]);
    expect(formatProblems("write.pricing.create_price_setting", { date: "2026-12-16T10:00:00" })).toEqual([]);
  });
});

describe("каждый инструмент записи: неверная дата и ссылка — отказ без записи", () => {
  const cases = manifest.tools
    .filter((t) => t.name.startsWith("write."))
    .flatMap((t) =>
      fields(t.inputSchema)
        .filter((f) => !(t.name === "write.pricing.create_price_setting" && f.path === "date"))
        .map((f) => [t.name, f.path, f.kind] as const),
    );
  it("полей для проверки достаточно", () => expect(cases.length).toBeGreaterThan(150));
  it.each(cases)("%s: %s", async (name, path, kind) => {
    const fake = fake1C({
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-fmt-")),
    });
    const tool = (
      createServer(fake.ctx) as unknown as {
        _registeredTools: Record<
          string,
          {
            handler: (a: unknown, e: unknown) => Promise<{ isError?: boolean; content?: { text: string }[] }>;
          }
        >;
      }
    )._registeredTools[name]!;
    const r = await tool.handler(
      { ...withBad(path, kind === "date" ? "16.12.2026" : "Гвозди"), confirm: true },
      {},
    );
    expect(r.isError).toBe(true);
    expect(r.content?.map((c) => c.text).join("")).toContain(`${path} «`);
    expect(fake.requests).toEqual([]);
  });
});
