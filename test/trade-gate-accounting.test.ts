import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { createServer } from "../src/mcp/server.js";
import { SALES_DOCS, tradeSalesSet } from "../src/tools/trade-sales.js";
import { MONEY_DOCS, tradeMoneySet } from "../src/tools/trade-money.js";
import { STOCK_DOCS, tradeStockSet } from "../src/tools/trade-warehouse.js";
import { fake1C } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as ID } from "./helpers/metadata-snapshot.js";

/**
 * Бухгалтерия, где регистр бухгалтерии не опубликован: защита записи обязана отказать, а не принять документ
 * Бухгалтерии за документ УТ. Ревью выпуска 5: сигнатура счёта-фактуры выданного УТ совпала со схемой БП 3.0, и
 * create_issued_invoice, update_entity, post_document и mark_for_deletion уходили в 1С.
 */
function noAccounting(data?: Parameters<typeof fake1C>[1]) {
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-gate-")),
    },
    data,
  );
  const available = fake.conn.available.bind(fake.conn);
  vi.spyOn(fake.conn, "available").mockImplementation(
    async () => new Set([...(await available())].filter((s) => !s.startsWith("AccountingRegister_"))),
  );
  return fake;
}
afterEach(() => vi.restoreAllMocks());

describe("Бухгалтерия без регистра бухгалтерии: документы Бухгалтерии не принимаются за документы УТ", () => {
  it("ни одна сигнатура склада, денег, продаж и закупок УТ не совпадает со схемой БП 3.0", async () => {
    const fake = noAccounting();
    const hits: string[] = [];
    for (const k of Object.keys(SALES_DOCS) as (keyof typeof SALES_DOCS)[])
      if (await tradeSalesSet(fake.conn, k)) hits.push(SALES_DOCS[k]);
    for (const k of Object.keys(MONEY_DOCS) as (keyof typeof MONEY_DOCS)[])
      if (await tradeMoneySet(fake.conn, k)) hits.push(MONEY_DOCS[k]);
    for (const k of Object.keys(STOCK_DOCS) as (keyof typeof STOCK_DOCS)[])
      if (await tradeStockSet(fake.conn, k)) hits.push(STOCK_DOCS[k]);
    expect(hits).toEqual([]);
  });

  it.each([
    ["write.sales.create_issued_invoice", { baseDocumentRef: ID }],
    [
      "write.entity.update_entity",
      { entitySet: "Document_СчетФактураВыданный", ref: ID, fields: { Комментарий: "x" } },
    ],
    ["write.document.post_document", { entitySet: "Document_СчетФактураВыданный", ref: ID, post: true }],
    ["write.entity.mark_for_deletion", { entitySet: "Document_СчетФактураВыданный", ref: ID, mark: true }],
  ] as const)("%s — отказ, ни одной записи", async (name, args) => {
    const fake = noAccounting({
      data: (q) =>
        q.base === "Document_РеализацияТоваровУслуг" && !q.fn
          ? [
              {
                Ref_Key: ID,
                Posted: true,
                Организация_Key: ID,
                Контрагент_Key: ID,
                ДоговорКонтрагента_Key: ID,
              },
            ]
          : undefined,
    });
    const tool = (
      createServer(fake.ctx) as unknown as {
        _registeredTools: Record<
          string,
          {
            inputSchema: { parse: (v: unknown) => Record<string, unknown> };
            handler: (a: unknown, e: unknown) => Promise<{ isError?: boolean; content?: { text: string }[] }>;
          }
        >;
      }
    )._registeredTools[name]!;
    const parsed = tool.inputSchema.parse(args);
    let r = (await tool.handler(parsed, {})) as {
      isError?: boolean;
      content?: { text: string }[];
      structuredContent?: { operationId?: string };
    };
    if (!r.isError)
      r = await tool.handler({ ...parsed, confirm: true, operationId: r.structuredContent?.operationId }, {});
    expect(r.isError).toBe(true);
    expect(r.content?.map((c) => c.text).join("")).toContain("только для Бухгалтерии");
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});

/** #77, УТ 11.6: заказ создан, а счёт отвечал «только для Бухгалтерии» — документ просто не был опубликован. */
describe("торговая база: документ инструмента не опубликован", () => {
  const INVOICE = "Document_СчетНаОплатуКлиенту";
  const LINE = { nomenclatureRef: ID, quantity: 1, price: 100 };
  const setup = (schema: "ut11" | "ka26", hidden: readonly string[]) => {
    const fake = fake1C(
      {
        READ_ONLY: "false",
        ODATA_WRITABLE: "true",
        ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-gate-")),
      },
      { schema, hidden },
    );
    const tools = (
      createServer(fake.ctx) as unknown as {
        _registeredTools: Record<
          string,
          {
            inputSchema: { parse: (v: unknown) => Record<string, unknown> };
            handler: (
              a: Record<string, unknown>,
              e: unknown,
            ) => Promise<{ isError?: boolean; content: Array<{ text: string }> }>;
          }
        >;
      }
    )._registeredTools;
    const call = async (name: string, args: Record<string, unknown>) => {
      const t = tools[name]!;
      const r = await t.handler(t.inputSchema.parse(args), {});
      return { isError: r.isError, text: r.content[0]!.text };
    };
    return { fake, call };
  };

  it.each([
    [
      "ut11",
      "write.sales.create_invoice",
      { counterpartyRef: ID, lines: [LINE] },
      INVOICE,
      "Счет на оплату клиенту",
    ],
    [
      "ka26",
      "write.sales.create_invoice",
      { counterpartyRef: ID, lines: [LINE] },
      INVOICE,
      "Счет на оплату клиенту",
    ],
    [
      "ut11",
      "write.document.post_document",
      { entitySet: INVOICE, ref: ID, post: true },
      INVOICE,
      "Счет на оплату клиенту",
    ],
    [
      "ut11",
      "write.money.create_payment_request",
      { operationKind: "ОплатаПоставщику", amount: 1, payForm: "cash" },
      "Document_ЗаявкаНаРасходованиеДенежныхСредств",
      "Document_ЗаявкаНаРасходованиеДенежныхСредств",
    ],
  ] as const)(
    "%s, %s: отказ называет документ и «Состав», а не Бухгалтерию",
    async (schema, name, args, doc, title) => {
      const { call } = setup(schema, [doc]);
      const r = await call(name, args);
      expect(r.isError).toBe(true);
      expect(r.text).toContain(title);
      expect(r.text).toContain(doc);
      expect(r.text).toContain("Состав");
      expect(r.text).toContain("Ничего не записано");
      expect(r.text).not.toContain("только для Бухгалтерии");
      expect(r.text).not.toContain("Хозрасчётный");
    },
  );

  it("документ опубликовали после чтения схемы — инструмент работает без перезапуска", async () => {
    const { fake, call } = setup("ut11", []);
    const available = fake.conn.available.bind(fake.conn);
    let published = false;
    vi.spyOn(fake.conn, "available").mockImplementation(
      async () => new Set([...(await available())].filter((s) => published || s !== INVOICE)),
    );
    vi.spyOn(fake.conn.client, "refreshIfOlderThan").mockImplementation(async () => (published = true));
    const r = await call("write.sales.create_invoice", { counterpartyRef: ID, lines: [LINE] });
    expect(r.text).not.toContain("отсутствуют в доступной OData-схеме");
    expect(r.text).not.toContain("только для Бухгалтерии");
  });

  it("появившийся документ устроен не как в УТ — отказ, в 1С ничего не ушло", async () => {
    const { fake, call } = setup("ut11", []);
    const available = fake.conn.available.bind(fake.conn);
    const metadata = fake.conn.getMetadata.bind(fake.conn);
    let published = false;
    vi.spyOn(fake.conn, "available").mockImplementation(
      async () => new Set([...(await available())].filter((s) => published || s !== INVOICE)),
    );
    vi.spyOn(fake.conn, "getMetadata").mockImplementation(async () => {
      const meta = await metadata();
      const entities = new Map(meta.entities);
      const doc = entities.get(INVOICE)!;
      entities.set(INVOICE, { ...doc, properties: doc.properties.filter((p) => p.name !== "Партнер_Key") });
      return { ...meta, entities };
    });
    vi.spyOn(fake.conn.client, "refreshIfOlderThan").mockImplementation(async () => (published = true));
    const r = await call("write.sales.create_invoice", { counterpartyRef: ID, lines: [LINE] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Ничего не записано");
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});
