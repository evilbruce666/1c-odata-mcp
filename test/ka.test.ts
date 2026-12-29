import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { CallToolResult } from "@modelcontextprotocol/server";
import { createServer } from "../src/mcp/server.js";
import { erpBase, tradeWithAccounting, tradeWithoutAccounting } from "../src/odata/configuration.js";
import { MONEY_DOCS, tradeMoneySet, type MoneyKind } from "../src/tools/trade-money.js";
import { SALES_DOCS, tradeSalesSet, type SalesKind } from "../src/tools/trade-sales.js";
import { STOCK_DOCS, tradeStockSet, type StockKind } from "../src/tools/trade-warehouse.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as ID } from "./helpers/metadata-snapshot.js";

/**
 * Комплексная автоматизация 2.6 на схеме живой базы (test/fixtures/metadata/ka26.xml): документы — по правилам УТ,
 * деньги, запасы, продажи и закупки — из оперативных регистров, бухучёт — по проводкам. Критерий: ни один инструмент
 * не собирает в КА документ по полям Бухгалтерии, а БП, УТ и Розница за КА не принимаются.
 */
type Tool = {
  inputSchema: { safeParse: (v: unknown) => { success: boolean; data?: object; error?: unknown } };
  handler: (
    a: object,
    e: object,
  ) => Promise<CallToolResult & { structuredContent?: Record<string, unknown> }>;
};
function base(schema: FakeSchema = "ka26", options: Parameters<typeof fake1C>[1] = {}) {
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-ka-")),
    },
    { schema, ...options },
  );
  const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Record<string, Tool> })
    ._registeredTools;
  const call = async (name: string, args: object) => {
    const p = tools[name]!.inputSchema.safeParse(args);
    if (!p.success) throw new Error(`${name}: ${JSON.stringify(p.error)}`);
    const r = await tools[name]!.handler(p.data!, {});
    return { ...r, text: r.content.map((c) => ("text" in c ? c.text : "")).join("") };
  };
  return { fake, tools, call };
}
const writes = (f: ReturnType<typeof fake1C>) =>
  f.requests.filter((r) => r.method === "POST" || r.method === "PATCH");

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

/** База без документов, где договор есть: пустая история — не чужая ссылка. */
const onlyContract = (q: { base: string }) => (q.base.startsWith("Catalog_Договоры") ? undefined : []);

describe("признак КА 2 / ERP 2", () => {
  it.each([
    ["ka26", true],
    ["bp30", false],
    ["ut11", false],
    ["rtl30", false],
  ] as const)("%s → %s", async (schema, want) => {
    const { fake } = base(schema);
    expect(await tradeWithAccounting(fake.conn)).toBe(want);
    if (schema === "ka26") expect(await tradeWithoutAccounting(fake.conn)).toBe(false);
  });

  it("неполный состав: хватает одного документа с партнёром; ERP узнаётся по документам производства", async () => {
    const { fake } = base();
    const meta = await fake.conn.getMetadata();
    const keep = new Set(["AccountingRegister_Хозрасчетный", "Document_ЗаказКлиента"]);
    vi.spyOn(fake.conn.client, "getMetadata").mockResolvedValue({
      ...meta,
      entities: new Map([...meta.entities].filter(([k]) => keep.has(k))),
    });
    expect(await tradeWithAccounting(fake.conn)).toBe(true);
    expect(await erpBase(fake.conn)).toBe(false);
    vi.spyOn(fake.conn, "available").mockResolvedValue(new Set([...keep, "Document_ЭтапПроизводства2_2"]));
    expect(await erpBase(fake.conn)).toBe(true);
  });
});

describe("границы признака", () => {
  it("доработанная Бухгалтерия с полем «Партнёр» за КА не принимается", async () => {
    const { fake } = base("bp30");
    const meta = await fake.conn.getMetadata();
    const cp = meta.entities.get("Catalog_Контрагенты")!;
    const partner = { name: "Партнер_Key", type: "Edm.Guid", nullable: true };
    vi.spyOn(fake.conn.client, "getMetadata").mockResolvedValue({
      ...meta,
      entities: new Map([
        ...meta.entities,
        ["Catalog_Контрагенты", { ...cp, properties: [...cp.properties, partner] }],
      ]),
    });
    expect(await tradeWithAccounting(fake.conn)).toBe(false);
  });

  it("Розница: пустая история договора — без подсказки про объект расчётов УТ", async () => {
    const { call } = base("rtl30", { data: onlyContract });
    const r = await call("read.analytics.get_deal_history", { contractRef: ID });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.text).not.toContain("объект расчётов");
  });

  it("созданную характеристику можно пометить на удаление", async () => {
    const { call } = base();
    const r = await call("write.entity.mark_for_deletion", {
      entitySet: "Catalog_ХарактеристикиНоменклатуры",
      ref: ID,
      mark: true,
    });
    expect(r.isError, r.text).toBeFalsy();
  });
});

describe("запись в КА", () => {
  it("все документы УТ, которые есть в составе, идут сборщиками УТ", async () => {
    const { fake } = base();
    const available = await fake.conn.available();
    const missed: string[] = [];
    for (const k of Object.keys(SALES_DOCS) as SalesKind[])
      if (!(await tradeSalesSet(fake.conn, k))) missed.push(SALES_DOCS[k]);
    for (const k of Object.keys(MONEY_DOCS) as MoneyKind[])
      if (!(await tradeMoneySet(fake.conn, k))) missed.push(MONEY_DOCS[k]);
    for (const k of Object.keys(STOCK_DOCS) as StockKind[])
      if (!(await tradeStockSet(fake.conn, k))) missed.push(STOCK_DOCS[k]);
    expect(missed.filter((s) => available.has(s))).toEqual([]);
    expect(missed).toEqual([]);
  });

  it.each([
    ["write.entity.update_entity", { entitySet: "Document_ЧекККМ", ref: ID, fields: { Комментарий: "x" } }],
    ["write.document.copy_document", { entitySet: "Document_ЧекККМ", ref: ID }],
    ["write.document.post_document", { entitySet: "Document_ЧекККМ", ref: ID, post: true }],
    ["write.entity.mark_for_deletion", { entitySet: "Document_ЧекККМ", ref: ID, mark: true }],
  ])("%s по документу вне списка — отказ, ни одной записи", async (name, args) => {
    const { fake, call } = base();
    const r = await call(name, args);
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Комплексная автоматизация 2 или ERP 2");
    expect(writes(fake)).toEqual([]);
  });

  it("проведённый документ УТ общей правкой не меняется: действуют правила УТ, а не прямой PATCH", async () => {
    const { fake, call } = base("ka26", {
      data: (q) =>
        q.base === "Document_РеализацияТоваровУслуг"
          ? [{ Ref_Key: ID, Posted: true, Товары: [] }]
          : undefined,
    });
    const r = await call("write.entity.update_entity", {
      entitySet: "Document_РеализацияТоваровУслуг",
      ref: ID,
      fields: { СуммаДокумента: 1 },
      confirm: true,
    });
    expect(r.isError).toBe(true);
    expect(writes(fake)).toEqual([]);
  });
});

describe("чтение в КА: оперативные регистры", () => {
  it.each([
    ["read.analytics.get_purchases_report", "AccumulationRegister_Закупки"],
    ["read.analytics.get_sales_report", "AccumulationRegister_ВыручкаИСебестоимостьПродаж"],
    ["read.analytics.get_inventory", "AccumulationRegister_СебестоимостьТоваров"],
    ["read.analytics.get_cash_balance", "AccumulationRegister_ДенежныеСредства"],
  ])("%s читает %s, а не проводки", async (name, register) => {
    const { fake, call } = base();
    const r = await call(name, {
      from: "2026-12-01",
      to: "2026-12-23",
      groupBy: name.endsWith("get_inventory") ? "item" : ["item"],
    });
    expect(r.isError, r.text).toBeFalsy();
    const asked = fake.requests.map((q) => q.resource);
    expect(asked.some((q) => q.startsWith(register))).toBe(true);
    expect(asked.some((q) => q.startsWith("AccountingRegister_"))).toBe(false);
    expect(fake.violations).toEqual([]);
  });

  it("закупки: возврат поставщику вычитается, комитенту — только количество; последняя цена возврат не берёт", async () => {
    const T = (op: string, n: number, sum: number) => ({
      ХозяйственнаяОперация: op,
      КоличествоTurnover: n,
      СуммаTurnover: sum,
      СуммаБезНДСTurnover: sum,
      СуммаСкидкиTurnover: 0,
    });
    const rec = (op: string, day: string, sum: number) => ({
      Period: `2026-12-${day}T00:00:00`,
      Recorder: ID,
      Recorder_Type: "StandardODATA.Document_ПриобретениеТоваровУслуг",
      LineNumber: "1",
      ХозяйственнаяОперация: op,
      АналитикаУчетаНоменклатуры: { Номенклатура_Key: ID },
      Количество: 1,
      Сумма: sum,
      СуммаБезНДС: sum,
      Сторно: false,
    });
    const { fake, call } = base("ka26", {
      data: (q) =>
        q.base === "AccumulationRegister_Закупки" && q.fn === "Turnovers"
          ? [
              T("ЗакупкаУПоставщика", 10, 1000),
              T("ВозвратТоваровПоставщику", 2, 200),
              T("ПриемНаКомиссию", 5, 0),
              T("ВозвратТоваровКомитенту", 1, 70),
            ]
          : q.base === "AccumulationRegister_Закупки_RecordType"
            ? [rec("ВозвратТоваровПоставщику", "20", 999), rec("ЗакупкаУПоставщика", "10", 100)]
            : undefined,
    });
    const r = await call("read.analytics.get_purchases_report", {
      from: "2026-12-01",
      to: "2026-12-31",
      groupBy: ["operation"],
    });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent).toMatchObject({ quantity: 12, amount: 800 });
    const p = await call("read.analytics.get_last_purchase_prices", { items: [ID] });
    expect(p.isError, p.text).toBeFalsy();
    expect((p.structuredContent!["items"] as Array<{ price: number }>)[0]!.price).toBe(100);
    expect(fake.violations).toEqual([]);
  });

  it("заказы поставщикам: составное измерение регистра на настоящей схеме", async () => {
    const { fake, call } = base();
    const r = await call("read.analytics.get_open_supplier_orders", {});
    expect(r.isError, r.text).toBeFalsy();
    expect(fake.violations).toEqual([]);
  });

  it("заказы поставщикам: в регистре КА нет суммы — берётся из строки заказа по остатку", async () => {
    const { fake, call } = base("ka26", {
      data: (q) =>
        q.fn === "Balance" && q.base === "AccumulationRegister_ЗаказыПоставщикам"
          ? [
              {
                ЗаказПоставщику: ID,
                ЗаказПоставщику_Type: "StandardODATA.Document_ЗаказПоставщику",
                КодСтроки: 1,
                ЗаказаноBalance: 7,
                КОформлениюBalance: 3,
                СуммаBalance: 0,
              },
            ]
          : q.base === "Document_ЗаказПоставщику"
            ? [
                {
                  Ref_Key: ID,
                  Number: "1",
                  Date: "2026-12-01T00:00:00",
                  Товары: [{ КодСтроки: "1", Количество: 7, СуммаСНДС: 854 }],
                },
              ]
            : undefined,
    });
    const r = await call("read.analytics.get_open_supplier_orders", {});
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent).toMatchObject({ totalNotReceived: 3, totalAmount: 366 });
    expect(fake.violations).toEqual([]);
  });

  it.each([
    ["read.analytics.get_debtors", {}],
    ["read.analytics.get_creditors", {}],
    ["read.accounting.get_account_turnover", { account: "62", from: "2026-12-01", to: "2026-12-31" }],
    ["read.accounting.check_month_close", { month: "2026-12" }],
  ])("%s: отчёт по проводкам предупреждает, что они отстают; в БП приписки нет", async (name, args) => {
    const ka = await base().call(name, args);
    expect(ka.isError, ka.text).toBeFalsy();
    expect(String(ka.structuredContent!["note"])).toContain("get_partner_settlements");
    vi.unstubAllGlobals();
    const bp = await base("bp30").call(name, args);
    expect(String(bp.structuredContent!["note"] ?? "")).not.toContain("регламентированном учёте");
  });

  it.each([
    ["3", "Ждут отражения в регламентированном учёте: 3 док."],
    ["0", "проводки полны"],
    ["", "свежих документов здесь может не быть"],
  ])("число документов без проводок — из регистра отражения: «%s»", async (count, want) => {
    const { fake, call } = base();
    const getText = fake.conn.client.getText.bind(fake.conn.client);
    vi.spyOn(fake.conn.client, "getText").mockImplementation(async (path: string) =>
      path.includes("/$count") ? count : getText(path),
    );
    const r = await call("read.analytics.get_debtors", {});
    expect(String(r.structuredContent!["note"])).toContain(want);
  });

  it("check_month_close: закрытие не проверено — общий итог не «ok»", async () => {
    const r = await base().call("read.accounting.check_month_close", { month: "2026-12" });
    expect(r.structuredContent!["status"]).not.toBe("ok");
  });

  it("get_deal_history по договору: пустой ответ объясняет, где искать оплаты", async () => {
    const { call } = base("ka26", { data: onlyContract });
    const r = await call("read.analytics.get_deal_history", { contractRef: ID });
    expect(r.isError, r.text).toBeFalsy();
    expect(String(r.structuredContent!["note"])).toContain("объект расчётов");
  });

  it.each(["read.analytics.get_unpaid_invoices", "read.accounting.get_tax_calendar"])(
    "%s — отказ с заменой, а не совет опубликовать объекты Бухгалтерии",
    async (name) => {
      const { call } = base();
      const r = await call(name, {});
      expect(r.isError).toBe(true);
      expect(r.text).toContain("Комплексная автоматизация 2 или ERP 2");
      expect(r.text).not.toContain("Настройка стандартного интерфейса OData");
    },
  );
});
