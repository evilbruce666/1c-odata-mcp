import { afterEach, describe, expect, it, vi } from "vitest";
import { callServer } from "./helpers/call-tool.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";
import { CREATE_CASES } from "./helpers/metadata-snapshot.js";
import { argsFor, manifest, TRADE_CASES } from "./helpers/tool-args.js";
import { tracked } from "../src/mcp/unused-args.js";

/**
 * Каждый переданный параметр либо меняет ответ, либо назван, либо отвергнут. Прогон — все инструменты, все параметры,
 * четыре конфигурации. Новый параметр, который инструмент забыл применить, падает здесь сам.
 *
 * Законное молчание — в SILENT с причиной: в синтетике одна строка, и сортировать или отбирать в ней нечего.
 */
const ONE_ROW = "одна строка данных";
const SILENT: Record<string, string> = {
  "write.operation.status markNotApplied": "операции с таким id нет",
  "* uniqueArticle": "проверяет article, а он не передан",
  "* allowRepeat": "повторного ввода в синтетике нет",
  "write.document.copy_document fields": "пустой набор правок",
  "write.counterparty.create_bank_account currency": "в синтетике одна валюта",
  "write.catalog.create_contract currency": "в синтетике одна валюта",
  "write.catalog.create_agreement currency": "в синтетике одна валюта",
  "write.catalog.create_agreement useContracts": "true — значение по умолчанию",
  "write.sales.create_invoice sumIncludesVat": "ставка в прогоне — без НДС",
  "* cashflowItem": "то же, что cashflowItemRef, а он передан",
  "read.document.get_document includeBinary": "двоичных полей нет",
  "read.schema.read_register compact": ONE_ROW,
  "read.schema.read_catalog compact": ONE_ROW,
  "read.catalog.list_warehouses kind": ONE_ROW,
  "read.counterparty.find_counterparty subjectKind": ONE_ROW,
  "* includeDeleted": ONE_ROW,
  "* includeInactive": ONE_ROW,
  "* overdueOnly": ONE_ROW,
  "* sortBy": ONE_ROW,
  "* abc": "продаж в синтетике нет",
  "* defaultTermDays": "долгов в синтетике нет",
  "read.accounting.get_account_card summaryOnly": "проводок в синтетике нет",
  "read.accounting.get_balance_origin maxYears": "остатка в синтетике нет",
  "read.analytics.get_payments_breakdown direction": "both — значение по умолчанию",
  "read.analytics.get_open_customer_orders from": "заказ в синтетике позже этой даты",
};
const allowed = (tool: string, param: string) => `${tool} ${param}` in SILENT || `* ${param}` in SILENT;

const OTHER = "22222222-2222-4222-8222-222222222222";
type Schema = {
  type?: string | string[];
  enum?: unknown[];
  items?: Schema;
  properties?: Record<string, Schema>;
  required?: string[];
  default?: unknown;
};
function valueOf(s: Schema, name: string): unknown {
  const type = Array.isArray(s.type) ? s.type[0] : s.type;
  if (s.enum) return s.enum.at(-1);
  if (/Ref$|^ref$|^(partner|manager)$/.test(name)) return OTHER;
  if (/Refs$|^(warehouses|partners|managers|departments|items)$/.test(name) && type === "array")
    return [OTHER];
  if (type === "number" || type === "integer") return 7;
  if (type === "boolean") return !(s.default ?? false);
  if (type === "array") return [valueOf(s.items ?? {}, name)];
  if (type === "object")
    return Object.fromEntries((s.required ?? []).map((n) => [n, valueOf(s.properties?.[n] ?? {}, n)]));
  // Склад — ссылкой: по названию подделка находит тот же единственный.
  if (name === "warehouse") return OTHER;
  return /date|from|to$|asOf/i.test(name) ? "2026-08-15" : "Зонд";
}

const SKIP = ["database", "confirm", "operationId", "offset", "snapshot", "limit"];
const create = Object.fromEntries(CREATE_CASES);

async function run(schema: FakeSchema, name: string, args: Record<string, unknown>) {
  const fake = fake1C({ READ_ONLY: "true" }, { schema });
  const inner = globalThis.fetch;
  const urls: string[] = [];
  vi.stubGlobal("fetch", (url: string | URL, init?: RequestInit) => {
    urls.push(String(url));
    return inner(url, init);
  });
  const r = await callServer(fake.ctx, name, args);
  const sc = { ...r.structuredContent };
  for (const k of ["operationId", "scan", "view"]) delete sc[k];
  const same = JSON.stringify([sc, name.startsWith("read.") ? urls.sort() : []])
    .replace(/T\d\d:\d\d:\d\d|\d\d:\d\d/g, "")
    .replace(/[0-9a-f]{8}-[0-9a-f]{4}-1[0-9a-f]{3}-[0-9a-f-]{17}/g, "");
  return { error: !!r.isError, same, text: r.content?.[0]?.text?.slice(0, 200) };
}

afterEach(() => vi.unstubAllGlobals());

describe.each(["bp30", "ut11", "ka26", "rtl30"] as const)(
  "ни один параметр не теряется молча: %s",
  (schema) => {
    it.each(manifest.tools.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
      const trade = schema === "ut11" || schema === "ka26" ? TRADE_CASES[name] : undefined;
      const base = { ...(trade ?? create[name] ?? argsFor(tool)) };
      // TRADE_CASES обязаны доходить до предпросмотра: иначе проверка пуста.
      const plain = await run(schema, name, base);
      if (plain.error) {
        expect(trade, `${name}: до предпросмотра не дошёл — ${plain.text}`).toBeUndefined();
        return; // этой конфигурации инструмент не подходит или данных мало
      }
      const lost: string[] = [];
      for (const [param, s] of Object.entries(tool.inputSchema.properties ?? {})) {
        if (param in base || SKIP.includes(param) || allowed(name, param)) continue;
        const r = await run(schema, name, { ...base, [param]: valueOf(s as Schema, param) });
        if (!r.error && r.same === plain.same) lost.push(param);
      }
      expect(lost, "приняты, не применены и не названы").toEqual([]);
    });
  },
);

it("tracked: непрочитанное — в шапке и в строках, заданное undefined не считается", () => {
  const t = tracked({
    a: 1,
    b: 2,
    c: undefined,
    lines: [
      { x: 1, y: 2 },
      { x: 1, z: 3 },
    ],
  });
  expect(t.input.a).toBe(1);
  for (const l of t.input.lines) expect(l.x).toBe(1);
  expect(t.unused()).toEqual(["b", "lines[].y", "lines[].z"]);
});
