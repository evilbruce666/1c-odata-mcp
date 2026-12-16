import { readFileSync } from "node:fs";
import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { createServer } from "../src/mcp/server.js";
import { formatProblems, normalizeDates } from "../src/mcp/input-format.js";
import { refGuid } from "../src/odata/query.js";
import { fake1C } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/**
 * Формат дат во входе записи (src/mcp/input-format.ts): «16.12.2026» в поле даты раньше доходило до POST мусором.
 * Метрика: у каждого инструмента записи каждое поле даты (в корне и в строках) с неверным значением даёт отказ без
 * единой записи в 1С; дата с любым хвостом (время, пояс) приводится к дню (ревью 16.12.2026: так её отдают
 * инструменты чтения, и обработчики УТ её принимали). Ссылки по имени поля не проверяются; в УТ их приводит refGuid.
 */

type Schema = { type?: string; properties?: Record<string, Schema>; items?: Schema; required?: string[] };
const manifest = JSON.parse(readFileSync(new URL("../manifest.json", import.meta.url), "utf8")) as {
  tools: Array<{ name: string; inputSchema: Schema }>;
};
const DATES = new Set(["date", "paymentDueDate", "incomingDate", "paymentDate", "documentDate"]);

/** Пути полей даты в схеме: «date», «lines[].nomenclatureRef». Бюджетные реквизиты не проверяются. */
function fields(s: Schema, path = ""): Array<{ path: string }> {
  const out: Array<{ path: string }> = [];
  for (const [k, v] of Object.entries(s.properties ?? {})) {
    if (k === "budget") continue;
    const at = path ? `${path}.${k}` : k;
    if (v.type === "string" && DATES.has(k)) out.push({ path: at });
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

describe("formatProblems и normalizeDates", () => {
  it("неверные даты — нарушения; ссылки здесь не проверяются; бюджетные реквизиты и дата цены — не трогаются", () => {
    expect(
      formatProblems("write.x", {
        date: "16.12.2026",
        counterpartyRef: "Ромашка",
        lines: [{ nomenclatureRef: id, paymentDate: "2026-02-31" }],
        budget: { date: "0", period: "МС.12.2026" },
      }),
    ).toEqual([
      "date «16.12.2026» — нужна дата YYYY-MM-DD",
      "lines[].paymentDate «2026-02-31» — нужна дата YYYY-MM-DD",
    ]);
    expect(formatProblems("write.x", { date: "2026-12-16", ref: `{${id}}`, contractRef: "" })).toEqual([]);
    expect(formatProblems("write.pricing.create_price_setting", { date: "2026-12-16T10:00:00" })).toEqual([]);
  });

  it("дата со временем и с пробелами — к дню; объект без изменений — тот же", () => {
    const args = {
      paymentDueDate: "2026-11-30T00:00:00",
      incomingDate: " 2026-11-20 ",
      documentDate: "2026-11-21T00:00:00Z",
      paymentDate: "2026-11-22 10:30:00",
      lines: [{ paymentDate: "2026-11-01T10:30:00.000+03:00" }],
      budget: { date: "0" },
    };
    expect(normalizeDates("write.x", args)).toEqual({
      problems: [],
      args: {
        paymentDueDate: "2026-11-30",
        incomingDate: "2026-11-20",
        documentDate: "2026-11-21",
        paymentDate: "2026-11-22",
        lines: [{ paymentDate: "2026-11-01" }],
        budget: { date: "0" },
      },
    });
    expect(formatProblems("write.x", { date: "2026-11-301" })).toEqual([
      "date «2026-11-301» — нужна дата YYYY-MM-DD",
    ]);
    expect(args.paymentDueDate).toBe("2026-11-30T00:00:00");
    const same = { date: "2026-12-16", lines: [{ nomenclatureRef: id }] };
    expect(normalizeDates("write.x", same).args).toBe(same);
    const price = { date: "2026-12-16T10:00:00" };
    expect(normalizeDates("write.pricing.create_price_setting", price).args).toBe(price);
  });
});

describe("ссылки: скобки и кавычки снимаются, название не трогается", () => {
  it("normalizeDates: «{guid}», «'guid'», пробелы — к GUID в корне и в строках; название и пустое — как есть", () => {
    const args = {
      counterpartyRef: `{${id}}`,
      ref: ` '${id}' `,
      cashRef: "Касса ТЕСТ",
      contractRef: "",
      lines: [{ nomenclatureRef: `{${id.toUpperCase()}}` }],
      comment: `{${id}}`,
    };
    expect(normalizeDates("write.x", args)).toEqual({
      problems: [],
      args: {
        counterpartyRef: id,
        ref: id,
        cashRef: "Касса ТЕСТ",
        contractRef: "",
        lines: [{ nomenclatureRef: id.toUpperCase() }],
        comment: `{${id}}`,
      },
    });
  });
});

describe("ссылки в обработчиках УТ", () => {
  it("refGuid: скобки, кавычки, пробелы снимаются; название — InputError", () => {
    expect(refGuid(` {${id}} `)).toBe(id);
    expect(refGuid(`'${id}'`)).toBe(id);
    expect(() => refGuid("Гвозди")).toThrow(/«Гвозди» — нужен Ref_Key/);
  });
});

describe("каждый инструмент записи: неверная дата — отказ без записи", () => {
  const cases = manifest.tools
    .filter((t) => t.name.startsWith("write."))
    .flatMap((t) =>
      fields(t.inputSchema)
        .filter((f) => !(t.name === "write.pricing.create_price_setting" && f.path === "date"))
        .map((f) => [t.name, f.path] as const),
    );
  it("полей для проверки достаточно", () => expect(cases.length).toBeGreaterThan(10));
  it.each(cases)("%s: %s", async (name, path) => {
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
    const r = await tool.handler({ ...withBad(path, "16.12.2026"), confirm: true }, {});
    expect(r.isError).toBe(true);
    expect(r.content?.map((c) => c.text).join("")).toContain(`${path} «`);
    expect(fake.requests).toEqual([]);
  });
});

describe("обработчик получает дату, приведённую к дню", () => {
  it("Бухгалтерия: поступление на счёт с датой «…T10:00:00Z» — документ от этого дня", async () => {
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
            handler: (
              a: unknown,
              e: unknown,
            ) => Promise<{ isError?: boolean; structuredContent?: unknown; content?: { text: string }[] }>;
          }
        >;
      }
    )._registeredTools["write.money.create_payment"]!;
    const r = await tool.handler(
      { counterpartyRef: id, contractRef: id, amount: 10, date: "2026-09-01T10:00:00Z" },
      {},
    );
    expect(r.isError, r.content?.[0]?.text).toBeFalsy();
    expect((r.structuredContent as { payload: Record<string, unknown> }).payload["Date"]).toBe(
      "2026-09-01T00:00:00",
    );
  });
});

describe("Бухгалтерия: GUID в скобках доходит до записи голым", () => {
  it("поступление на счёт с counterpartyRef «{guid}» и contractRef «'guid'»", async () => {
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
            handler: (
              a: unknown,
              e: unknown,
            ) => Promise<{ isError?: boolean; structuredContent?: unknown; content?: { text: string }[] }>;
          }
        >;
      }
    )._registeredTools["write.money.create_payment"]!;
    const r = await tool.handler({ counterpartyRef: `{${id}}`, contractRef: `'${id}'`, amount: 10 }, {});
    expect(r.isError, r.content?.[0]?.text).toBeFalsy();
    const payload = (r.structuredContent as { payload: Record<string, unknown> }).payload;
    expect(payload["Контрагент"]).toBe(id);
    expect(payload["ДоговорКонтрагента_Key"]).toBe(id);
  });
});
