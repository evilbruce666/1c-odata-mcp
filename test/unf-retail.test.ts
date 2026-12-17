import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { createServer } from "../src/mcp/server.js";
import { tradeWithoutAccounting, unfRetail } from "../src/odata/configuration.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/**
 * 1С:Розница 3.0 и УНФ (живая база rtl, 16.12.2026): объекты называются как в УТ и БП, но устроены иначе. Признак УНФ
 * — по объектам только УНФ; бухгалтерские инструменты отказывают по замыслу с адресом замены, запись — отказ до
 * предпросмотра, пока у инструментов записи нет ветки УНФ.
 */

type Tools = Record<
  string,
  {
    inputSchema?: { parse: (v: unknown) => unknown };
    handler: (a: unknown, e: unknown) => Promise<{ isError?: boolean; content?: { text: string }[] }>;
  }
>;
const setup = (schema: FakeSchema, env: Record<string, string> = {}) => {
  const fake = fake1C(env, { schema });
  const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
  const call = async (name: string, args: Record<string, unknown>) => {
    const t = tools[name]!;
    const r = await t.handler(t.inputSchema ? t.inputSchema.parse(args) : args, {});
    return { r, text: r.content?.map((c) => c.text).join("") ?? "" };
  };
  return { fake, call };
};

describe("признак Розницы/УНФ", () => {
  it.each([
    ["rtl30", true, false],
    ["ut11", false, true],
    ["bp30", false, false],
  ] as const)("%s: УНФ %s, УТ %s", async (schema, unf, trade) => {
    const { fake } = setup(schema);
    expect(await unfRetail(fake.conn)).toBe(unf);
    expect(await tradeWithoutAccounting(fake.conn)).toBe(trade);
  });
});

describe("Розница: бухгалтерские инструменты — отказ по замыслу с заменой", () => {
  it.each([
    ["read.accounting.get_account_card", { account: "62", from: "2022-01-01", to: "2022-01-31" }],
    ["read.accounting.get_account_turnover", { account: "62", from: "2022-01-01", to: "2022-01-31" }],
    ["read.accounting.check_month_close", { month: "2022-05" }],
  ] as const)("%s", async (name, args) => {
    const { call } = setup("rtl30");
    const { r, text } = await call(name, args);
    expect(r.isError).toBe(true);
    expect(text).toContain("Розница");
    expect(text).toContain("get_partner_settlements");
    expect(text).not.toMatch(/опубликуйте/i);
  });
});

describe("Розница: запись — отказ до предпросмотра", () => {
  it.each([
    ["write.counterparty.create_counterparty", { name: "ZZ-TEST", inn: "7707083893" }],
    [
      "write.money.create_cash_receipt",
      { operationKind: "ОплатаПокупателя", amount: 1, counterpartyRef: id },
    ],
  ] as const)("%s", async (name, args) => {
    const { fake, call } = setup("rtl30", {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-unf-")),
    });
    const { r, text } = await call(name, { ...args, confirm: false });
    expect(r.isError).toBe(true);
    expect(text).toContain("Розница");
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});
