import { readFileSync } from "node:fs";
import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { createServer } from "../src/mcp/server.js";
import { formatProblems, normalizeDates } from "../src/mcp/input-format.js";
import { assertKeyFields, invalidKeyFields, odataGuid, refGuid } from "../src/odata/query.js";
import { fake1C } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/**
 * Формат дат во входе записи (src/mcp/input-format.ts): «16.12.2026» в поле даты раньше доходило до POST мусором.
 * Метрика: у каждого инструмента записи каждое поле даты (в корне и в строках) с неверным значением даёт отказ без
 * единой записи в 1С; дата со временем приводится к дню (ревью 16.12.2026: так её отдают инструменты чтения, и
 * обработчики УТ её принимали). Ссылки проверяются там, где попадают в запись: refGuid и поля тела в клиенте — их
 * прогон по всем инструментам в test/fake-1c.test.ts («ссылка-мусор…»).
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
      lines: [{ paymentDate: "2026-11-01T10:30" }],
      budget: { date: "0" },
    };
    expect(normalizeDates("write.x", args)).toEqual({
      problems: [],
      args: {
        paymentDueDate: "2026-11-30",
        incomingDate: "2026-11-20",
        lines: [{ paymentDate: "2026-11-01" }],
        budget: { date: "0" },
      },
    });
    expect(args.paymentDueDate).toBe("2026-11-30T00:00:00");
    const same = { date: "2026-12-16", lines: [{ nomenclatureRef: id }] };
    expect(normalizeDates("write.x", same).args).toBe(same);
    const price = { date: "2026-12-16T10:00:00" };
    expect(normalizeDates("write.pricing.create_price_setting", price).args).toBe(price);
  });
});

describe("ссылки там, где они попадают в запись", () => {
  it("refGuid: скобки, кавычки, пробелы снимаются; название — InputError", () => {
    expect(refGuid(` {${id}} `)).toBe(id);
    expect(refGuid(`'${id}'`)).toBe(id);
    expect(() => refGuid("Гвозди")).toThrow(/«Гвозди» — нужен Ref_Key/);
    expect(() => odataGuid("Гвозди")).toThrow(/«Гвозди» — нужен Ref_Key/);
  });
  it("тело записи: «…_Key» и составная ссылка с «_Type»; прочие поля и пустые значения — нет", () => {
    expect(
      invalidKeyFields({
        Договор_Key: "Ромашка",
        Контрагент: "Ромашка",
        Контрагент_Type: "StandardODATA.Catalog_Контрагенты",
        Комментарий: "Ромашка",
        СубконтоДт1: "Налог",
        СубконтоДт1_Type: "StandardODATA.Enum_ВидыПлатежейВГосБюджет",
        СубконтоДт2: "100",
        СубконтоДт2_Type: "Edm.String",
        Склад_Key: "",
        Товары: [{ Номенклатура_Key: id }, { Номенклатура_Key: "Гвозди" }],
      }),
    ).toEqual(["Договор_Key «Ромашка»", "Контрагент «Ромашка»", "Номенклатура_Key «Гвозди»"]);
    expect(() => assertKeyFields({ Договор_Key: id })).not.toThrow();
    expect(() => assertKeyFields({ Договор_Key: "x" })).toThrow(/Неверная ссылка: Договор_Key «x»/);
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
