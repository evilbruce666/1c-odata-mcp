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
 * — по объектам только УНФ; бухгалтерские инструменты отказывают по замыслу с адресом замены. Запись открыта
 * поимённо (UNF_WRITE в server.ts): инструменты без ветки УНФ отказывают до предпросмотра, объекты Бухгалтерии и УТ,
 * которых в Рознице нет по устройству, — отказ с заменой.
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

describe("Розница: запись без ветки УНФ — отказ до предпросмотра", () => {
  it.each([
    ["write.entity.mark_for_deletion", { entitySet: "Document_ЧекККМ", ref: id }],
    ["write.document.copy_document", { entitySet: "Document_ЧекККМ", ref: id }],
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

describe("Розница: объекта нет по устройству — отказ по замыслу с заменой", () => {
  it.each([
    [
      "write.money.create_payout_order",
      { counterpartyRef: id, amount: 1, number: "ZZ-1", purposeText: "ZZ" },
      "create_bank_writeoff",
    ],
    [
      "write.money.create_payment_request",
      { operationKind: "ОплатаПоставщику", amount: 1, counterpartyRef: id, payForm: "bank" },
      "create_bank_writeoff",
    ],
    [
      "write.sales.create_act",
      { counterpartyRef: id, lines: [{ nomenclatureRef: id, quantity: 1, price: 1 }] },
      "create_shipment",
    ],
  ] as const)("%s", async (name, args, replacement) => {
    const { fake, call } = setup("rtl30", {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-unf-")),
    });
    const { r, text } = await call(name, { ...args, confirm: false });
    expect(r.isError).toBe(true);
    expect(text).toContain("Рознице");
    expect(text).toContain(replacement);
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});

describe("Розница: договоры контрагента — владелец составной (Owner + Owner_Type)", () => {
  it("list_contracts: отбор по Owner через cast, номер и дата из НомерДоговора и ДатаДоговора", async () => {
    const { fake, call } = setup("rtl30");
    const { r, text } = await call("read.counterparty.list_contracts", { counterpartyRef: id });
    expect(r.isError, text).toBeFalsy();
    expect(fake.violations).toEqual([]);
    const rows = (JSON.parse(text) as { rows: Array<Record<string, unknown>> }).rows;
    expect(rows.length).toBeGreaterThan(0);
    expect(rows[0]).toHaveProperty("kind");
  });
  it("find_counterparty: роли по договорам", async () => {
    const { fake, call } = setup("rtl30");
    const { r, text } = await call("read.counterparty.find_counterparty", { query: "Тест" });
    expect(r.isError, text).toBeFalsy();
    expect(fake.violations).toEqual([]);
    expect(text).toContain('"contracts"');
  });
});

describe("Розница: поиск документов, свежесть, история контрагента", () => {
  const typesOf = (text: string) =>
    new Set((JSON.parse(text) as { rows?: Array<{ type: string }> }).rows?.map((r) => r.type));
  const searchedOf = (text: string) =>
    (JSON.parse(text) as { searched: Array<{ entitySet: string }> }).searched.map((s) => s.entitySet);

  it("search_documents без вида — документы Розницы, чеки только по kind=sales", async () => {
    const { fake, call } = setup("rtl30");
    const all = await call("read.document.search_documents", { from: "2022-06-01", to: "2022-06-30" });
    expect(all.r.isError, all.text).toBeFalsy();
    const searched = searchedOf(all.text);
    expect(searched).toEqual(
      expect.arrayContaining([
        "Document_РасходнаяНакладная",
        "Document_ОтчетОРозничныхПродажах",
        "Document_ПриходнаяНакладная",
        "Document_ПоступлениеВКассу",
        "Document_РасходСоСчета",
        "Document_ПеремещениеЗапасов",
      ]),
    );
    expect(searched).not.toContain("Document_ЧекККМ");
    const sales = await call("read.document.search_documents", {
      kind: "sales",
      from: "2022-06-01",
      to: "2022-06-30",
    });
    expect(searchedOf(sales.text)).toEqual([
      "Document_РасходнаяНакладная",
      "Document_ОтчетОРозничныхПродажах",
      "Document_ЧекККМ",
      "Document_ЧекККМВозврат",
    ]);
    expect(fake.violations).toEqual([]);
  });

  it("data_freshness — виды документов Розницы", async () => {
    const { fake, call } = setup("rtl30");
    const { r, text } = await call("read.system.data_freshness", {});
    expect(r.isError, text).toBeFalsy();
    const sets = (JSON.parse(text) as { documents: Array<{ entitySet: string }> }).documents.map(
      (d) => d.entitySet,
    );
    expect(sets).toEqual(
      expect.arrayContaining(["Document_ОтчетОРозничныхПродажах", "Document_ПриходнаяНакладная"]),
    );
    expect(fake.violations).toEqual([]);
  });

  it("история покупателя и поставщика — накладные Розницы", async () => {
    const { fake, call } = setup("rtl30");
    const c = await call("read.counterparty.get_customer_history", { ref: id });
    expect(c.r.isError, c.text).toBeFalsy();
    expect(typesOf(c.text)).toContain("Document_РасходнаяНакладная");
    const s = await call("read.counterparty.get_supplier_history", { ref: id });
    expect(s.r.isError, s.text).toBeFalsy();
    expect(typesOf(s.text)).toEqual(new Set(["Document_ПриходнаяНакладная"]));
    expect(fake.violations).toEqual([]);
  });
});

describe("Розница: склады и остатки", () => {
  const W1 = "aaaaaaaa-0000-4000-8000-000000000001";
  const W2 = "aaaaaaaa-0000-4000-8000-000000000002";
  const DEP = "aaaaaaaa-0000-4000-8000-000000000003";
  const ITEM = "cccccccc-0000-4000-8000-000000000001";
  const UNITS = "StandardODATA.Catalog_СтруктурныеЕдиницы";
  const conditions: string[] = [];
  const stockSetup = () => {
    conditions.length = 0;
    const fake = fake1C(
      {},
      {
        schema: "rtl30",
        data: (q) => {
          if (q.base === "Catalog_СтруктурныеЕдиницы" && !q.fn)
            return [
              { Ref_Key: W1, Description: "Склад", ТипСтруктурнойЕдиницы: "Склад", Parent_Key: id },
              { Ref_Key: W2, Description: "Магазин", ТипСтруктурнойЕдиницы: "Розница", Parent_Key: id },
              { Ref_Key: DEP, Description: "Отдел", ТипСтруктурнойЕдиницы: "Подразделение", Parent_Key: id },
            ];
          if (q.fn !== "Balance") return undefined;
          if (q.args["Condition"]) conditions.push(`${q.base}: ${q.args["Condition"]}`);
          const row = { Номенклатура_Key: ITEM, Характеристика_Key: "00000000-0000-0000-0000-000000000000" };
          if (q.base === "AccumulationRegister_ЗапасыНаСкладах")
            return [
              { ...row, СтруктурнаяЕдиница_Key: W1, КоличествоBalance: 10 },
              { ...row, СтруктурнаяЕдиница_Key: W2, КоличествоBalance: 5 },
            ];
          if (q.base === "AccumulationRegister_ЗапасыКРасходуСоСкладов")
            return [{ ...row, СтруктурнаяЕдиница_Key: W1, КоличествоBalance: 2 }];
          if (q.base === "AccumulationRegister_ЗапасыКПоступлениюНаСклады")
            return [
              {
                ...row,
                СтруктурнаяЕдиница_Key: W2,
                ДокументОснование_Type: "StandardODATA.Document_ПеремещениеЗапасов",
                КоличествоBalance: 3,
              },
            ];
          if (q.base === "AccumulationRegister_ЗаказыПоставщикам")
            return [{ ...row, Склад_Key: W1, КоличествоBalance: 7 }];
          if (q.base === "AccumulationRegister_СуммовойУчетВРознице")
            return [{ СтруктурнаяЕдиница: W2, СтруктурнаяЕдиница_Type: UNITS, СуммаBalance: 50 }];
          if (q.base === "AccumulationRegister_Запасы" && q.params.get("$filter") === null)
            return [
              {
                ...row,
                СтруктурнаяЕдиница: W1,
                СтруктурнаяЕдиница_Type: UNITS,
                КоличествоBalance: 10,
                СуммаBalance: 1000,
              },
              {
                ...row,
                СтруктурнаяЕдиница: W2,
                СтруктурнаяЕдиница_Type: UNITS,
                КоличествоBalance: 5,
                СуммаBalance: 600,
              },
            ];
          if (q.base === "AccumulationRegister_Запасы")
            return [
              {
                ...row,
                СтруктурнаяЕдиница: W1,
                СтруктурнаяЕдиница_Type: UNITS,
                ЗаказПокупателя_Key: id,
                КоличествоBalance: 4,
              },
              {
                ...row,
                СтруктурнаяЕдиница: DEP,
                СтруктурнаяЕдиница_Type: "StandardODATA.Catalog_ПодразделенияОрганизаций",
                ЗаказПокупателя_Key: id,
                КоличествоBalance: 100,
              },
            ];
          return [];
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const call = async (name: string, args: Record<string, unknown>) => {
      const t = tools[name]!;
      const r = await t.handler(t.inputSchema ? t.inputSchema.parse(args) : args, {});
      return { r, text: r.content?.map((c) => c.text).join("") ?? "" };
    };
    return { fake, call };
  };

  it("list_warehouses — структурные единицы без подразделений, тип — ТипСтруктурнойЕдиницы", async () => {
    const { fake, call } = stockSetup();
    const { r, text } = await call("read.catalog.list_warehouses", {});
    expect(r.isError, text).toBeFalsy();
    const items = (JSON.parse(text) as { items: Array<{ name: string; type?: string }> }).items;
    expect(items.map((i) => [i.name, i.type])).toEqual([
      ["Магазин", "Розница"],
      ["Склад", "Склад"],
    ]);
    const all = await call("read.catalog.list_warehouses", { kind: "all" });
    expect((JSON.parse(all.text) as { items: unknown[] }).items).toHaveLength(3);
    expect(fake.violations).toEqual([]);
  });

  it("get_warehouse_stock — в наличии, к отгрузке, поступит (в пути и заказано), резерв по складам", async () => {
    const { fake, call } = stockSetup();
    const { r, text } = await call("read.analytics.get_warehouse_stock", {
      groupBy: "warehouse",
      includeExpected: true,
    });
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as Record<string, number>;
    expect(out).toMatchObject({
      totalInStock: 15,
      totalToShip: 2,
      totalExpected: 10,
      totalInTransit: 3,
      totalOnOrder: 7,
      totalReserved: 4,
      totalAvailable: 11,
    });
    expect(fake.violations).toEqual([]);
  });

  it("get_warehouse_stock — отбор по складу через СтруктурнаяЕдиница_Key", async () => {
    const { fake, call } = stockSetup();
    const { r, text } = await call("read.analytics.get_warehouse_stock", { warehouses: [W2] });
    expect(r.isError, text).toBeFalsy();
    expect(conditions).toEqual([
      `AccumulationRegister_ЗапасыНаСкладах: СтруктурнаяЕдиница_Key eq guid'${W2}'`,
    ]);
    // «К отгрузке» отбирается в коде: строка склада W1 в ответ по W2 не попадает.
    expect(JSON.parse(text)).toMatchObject({ totalToShip: 0 });
    expect(fake.violations).toEqual([]);
  });

  it("get_inventory — количество и сумма из «Запасов и затрат», суммовой учёт магазина — без номенклатуры", async () => {
    const { fake, call } = stockSetup();
    const { r, text } = await call("read.analytics.get_inventory", { groupBy: "warehouse" });
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as {
      totalAmount: number;
      withoutNomenclature?: { amount: number };
      note: string;
    };
    expect(out.totalAmount).toBe(1650);
    expect(out.withoutNomenclature?.amount).toBe(50);
    expect(out.note).toContain("Запасы и затраты");
    expect(fake.violations).toEqual([]);
  });
});

describe("Розница: остатки денег", () => {
  it("кассы и счета из одного регистра, кассы ККМ, эквайринг — в пути; суммы управленческие", async () => {
    const BANK = "bbbbbbbb-0000-4000-8000-000000000001";
    const CASH = "bbbbbbbb-0000-4000-8000-000000000002";
    const fake = fake1C(
      {},
      {
        schema: "rtl30",
        data: (q) => {
          if (q.fn !== "Balance") return undefined;
          if (q.base === "AccumulationRegister_ДенежныеСредства")
            return [
              {
                ТипДенежныхСредств: "Безналичные",
                БанковскийСчетКасса: BANK,
                БанковскийСчетКасса_Type: "StandardODATA.Catalog_БанковскиеСчета",
                Валюта_Key: id,
                СуммаBalance: 1000,
                СуммаВалBalance: 1000,
              },
              {
                ТипДенежныхСредств: "Наличные",
                БанковскийСчетКасса: CASH,
                БанковскийСчетКасса_Type: "StandardODATA.Catalog_Кассы",
                Валюта_Key: id,
                СуммаBalance: 200,
                СуммаВалBalance: 200,
              },
            ];
          if (q.base === "AccumulationRegister_ДенежныеСредстваВКассахККМ")
            return [{ КассаККМ_Key: id, СуммаBalance: 30, СуммаВалBalance: 30 }];
          if (q.base === "AccumulationRegister_РасчетыПоЭквайрингу")
            return [{ ЭквайринговыйТерминал_Key: id, СуммаBalance: 7, СуммаВалBalance: 7 }];
          return [];
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const r = await tools["read.analytics.get_cash_balance"]!.handler({}, {});
    const text = r.content?.map((c) => c.text).join("") ?? "";
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as {
      available: number;
      inTransit: number;
      balances: Array<{ kind: string }>;
    };
    expect(out.available).toBe(1230);
    expect(out.inTransit).toBe(7);
    expect(out.balances.map((b) => b.kind)).toEqual(["bank", "cash", "pos", "transit"]);
    expect(fake.violations).toEqual([]);
  });
});

describe("Розница: движение денег, платежи, сделка, налоги", () => {
  const filters: Array<[string, string]> = [];
  const moneySetup = () => {
    filters.length = 0;
    const CTR = "dddddddd-0000-4000-8000-000000000001";
    const fake = fake1C(
      {},
      {
        schema: "rtl30",
        data: (q) => {
          if (q.fn) return undefined;
          const f = q.params.get("$filter") ?? "";
          if (/^Document_(ПоступлениеНаСчет|ПоступлениеВКассу|РасходСоСчета|РасходИзКассы)$/.test(q.base)) {
            filters.push([q.base, f]);
            return [
              {
                Ref_Key: id,
                Date: "2022-03-01T00:00:00",
                Number: "1",
                Posted: true,
                Организация_Key: id,
                СуммаДокумента: 100,
                Статья_Key: id,
                ВидОперации: q.base.startsWith("Document_Расход") ? "Налоги" : "ОтПокупателя",
                РасшифровкаПлатежа: [
                  { Договор_Key: CTR, СуммаПлатежа: 60 },
                  { Договор_Key: id, СуммаПлатежа: 40 },
                ],
              },
            ];
          }
          return undefined;
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const call = async (name: string, args: Record<string, unknown>) => {
      const t = tools[name]!;
      const r = await t.handler(t.inputSchema ? t.inputSchema.parse(args) : args, {});
      return { r, text: r.content?.map((c) => c.text).join("") ?? "" };
    };
    return { fake, call, CTR };
  };
  const period = { from: "2022-01-01", to: "2022-06-30" };

  it("get_cashflow — поступления и расходы на счёт и в кассу", async () => {
    const { fake, call } = moneySetup();
    const { r, text } = await call("read.analytics.get_cashflow", period);
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as {
      inflow: number;
      outflow: number;
      byDocument: Record<string, number>;
      note: string;
    };
    expect(out.inflow).toBe(200);
    expect(out.outflow).toBe(200);
    expect(Object.keys(out.byDocument)).toHaveLength(4);
    expect(out.note).toContain("кассе ККМ");
    expect(fake.violations).toEqual([]);
  });

  it("get_payments_breakdown — статья ДДС из Статья_Key, отбор по статье на сервере", async () => {
    const { fake, call } = moneySetup();
    const { r, text } = await call("read.analytics.get_payments_breakdown", {
      ...period,
      groupBy: "cashflowItem",
    });
    expect(r.isError, text).toBeFalsy();
    expect((JSON.parse(text) as { inflow: number }).inflow).toBe(200);
    expect(fake.violations).toEqual([]);
  });

  it("get_deal_history по договору — отбор по строкам any() один, сумма — строки этого договора", async () => {
    const { fake, call, CTR } = moneySetup();
    const { r, text } = await call("read.analytics.get_deal_history", { contractRef: CTR, ...period });
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as { inflow: number; outflow: number };
    expect(out).toMatchObject({ inflow: 120, outflow: 120 });
    for (const [, f] of filters) expect(f).toBe(`РасшифровкаПлатежа/any(d: d/Договор_Key eq guid'${CTR}')`);
    expect(fake.violations).toEqual([]);
  });

  it("get_taxes_paid — расход со счёта и из кассы с операцией «Налоги»", async () => {
    const { fake, call } = moneySetup();
    const { r, text } = await call("read.analytics.get_taxes_paid", period);
    expect(r.isError, text).toBeFalsy();
    expect((JSON.parse(text) as { total: number }).total).toBe(200);
    expect(filters.map(([b]) => b).sort()).toEqual(["Document_РасходИзКассы", "Document_РасходСоСчета"]);
    expect(filters.every(([, f]) => f.includes("ВидОперации eq 'Налоги'"))).toBe(true);
    expect(fake.violations).toEqual([]);
  });
});

describe("Розница: регистр продаж", () => {
  it("get_sales_register — выручка с НДС и без, менеджер — пользователь по физлицу, подразделение — структурная единица", async () => {
    const ITEM = "cccccccc-0000-4000-8000-000000000001";
    const SHOP = "aaaaaaaa-0000-4000-8000-000000000002";
    const DEP = "aaaaaaaa-0000-4000-8000-000000000003";
    const EMP = "eeeeeeee-0000-4000-8000-000000000001";
    const USER = "eeeeeeee-0000-4000-8000-000000000002";
    const PERSON = "eeeeeeee-0000-4000-8000-000000000003";
    const dims: string[] = [];
    const fake = fake1C(
      {},
      {
        schema: "rtl30",
        data: (q) => {
          if (q.base === "AccumulationRegister_Продажи" && q.fn === "Turnovers") {
            dims.push(String(q.args["Dimensions"] ?? ""));
            return [
              {
                Номенклатура_Key: ITEM,
                Характеристика_Key: "00000000-0000-0000-0000-000000000000",
                Склад_Key: SHOP,
                Ответственный_Key: EMP,
                Подразделение_Key: DEP,
                КоличествоTurnover: 2,
                СуммаTurnover: 120,
                СуммаНДСTurnover: 20,
                СебестоимостьTurnover: 60,
              },
            ];
          }
          if (q.fn) return undefined;
          if (q.base === "Catalog_Сотрудники")
            return [{ Ref_Key: EMP, Description: "Сотрудник", Физлицо_Key: PERSON }];
          if (q.base === "Catalog_Пользователи")
            return [{ Ref_Key: USER, Description: "Пользователь", ФизическоеЛицо_Key: PERSON }];
          if (q.base === "Catalog_КассыККМ") return [{ Ref_Key: id, СтруктурнаяЕдиница_Key: SHOP }];
          if (q.base === "Catalog_СтруктурныеЕдиницы")
            return [
              { Ref_Key: SHOP, Description: "Магазин", ТипСтруктурнойЕдиницы: "Склад" },
              { Ref_Key: DEP, Description: "Отдел", ТипСтруктурнойЕдиницы: "Подразделение" },
            ];
          return undefined;
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const t = tools["read.analytics.get_sales_register"]!;
    const r = await t.handler(
      t.inputSchema!.parse({
        from: "2022-01-01",
        to: "2022-06-30",
        byManager: true,
        byDepartment: true,
        managers: [USER],
      }),
      {},
    );
    const text = r.content?.map((c) => c.text).join("") ?? "";
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as Record<string, unknown> & {
      byManager: Array<{ manager: string; managerRef: string }>;
      byDepartment: Array<{ department: string }>;
      retailReports?: { warehouses: number };
    };
    expect(out).toMatchObject({ revenue: 120, revenueExVat: 100, cost: 60, margin: 60, sold: 2 });
    // Ревью Розницы 1.1: СебестоимостьБезНДС в регистре заполнена не везде (живая rtl) — без НДС маржи нет нигде.
    expect(text).not.toMatch(/"costExVat"|"marginExVat"/);
    expect(String(out["note"])).toMatch(/без НДС в этом регистре заполнена не во всех строках/);
    // Ревью Розницы 1.2: свёртка в 1С, а не обороты по всем измерениям (на rtl 3960 строк против 484).
    expect(dims).toEqual(["Номенклатура,Характеристика,Склад,Ответственный,Подразделение"]);
    expect(out.byManager).toEqual([expect.objectContaining({ manager: "Пользователь", managerRef: USER })]);
    expect(out.byDepartment).toEqual([expect.objectContaining({ department: "Отдел" })]);
    expect(out.retailReports?.warehouses).toBe(1);
    expect(fake.violations).toEqual([]);
  });
});

describe("Розница: продажи и закупки — итог, разрезы, документы", () => {
  const DOC = "ffffffff-0000-4000-8000-000000000009";
  const SUP = "eeeeeeee-0000-4000-8000-00000000000a";
  const turnovers: string[] = [];
  const filters: Array<[string, string]> = [];
  const setupReports = () => {
    turnovers.length = 0;
    filters.length = 0;
    const fake = fake1C(
      {},
      {
        schema: "rtl30",
        data: (q) => {
          if (q.fn === "Turnovers") {
            turnovers.push(`${q.base}: ${q.args["Dimensions"] ?? ""}`);
            // 2021 год — пустой: проверка итогов пустого периода.
            if (String(q.args["StartPeriod"] ?? "").includes("2021-")) return [];
            if (q.base === "AccumulationRegister_Продажи")
              return [
                {
                  Номенклатура_Key: id,
                  Склад_Key: id,
                  Контрагент_Key: id,
                  Подразделение_Key: id,
                  Организация_Key: id,
                  КоличествоTurnover: 1,
                  СуммаTurnover: 120,
                  СуммаНДСTurnover: 20,
                  СебестоимостьTurnover: 50,
                  СебестоимостьБезНДСTurnover: 40,
                  СуммаБезСкидкиTurnover: 130,
                },
              ];
            if (q.base === "AccumulationRegister_Закупки")
              return [
                {
                  Номенклатура_Key: id,
                  Документ: DOC,
                  Документ_Type: "StandardODATA.Document_ПриходнаяНакладная",
                  КоличествоTurnover: 3,
                  СуммаTurnover: 300,
                  СуммаНДСTurnover: 50,
                },
              ];
            return [];
          }
          if (q.fn) return undefined;
          if (q.base === "Document_ПриходнаяНакладная" && (q.params.get("$filter") ?? "").includes(DOC))
            return [{ Ref_Key: DOC, Контрагент_Key: SUP }];
          if (/^Document_(РасходнаяНакладная|ПриходнаяНакладная)$/.test(q.base)) {
            filters.push([q.base, q.params.get("$filter") ?? ""]);
            return [
              {
                Ref_Key: id,
                Date: "2022-03-01T00:00:00",
                Posted: true,
                СуммаДокумента: 70,
                Контрагент_Key: id,
              },
            ];
          }
          return undefined;
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const call = async (name: string, args: Record<string, unknown>) => {
      const t = tools[name]!;
      const r = await t.handler(t.inputSchema ? t.inputSchema.parse(args) : args, {});
      return { r, text: r.content?.map((c) => c.text).join("") ?? "" };
    };
    return { fake, call };
  };
  const period = { from: "2022-01-01", to: "2022-06-30" };

  it("get_sales — итог регистра «Продажи» одной строкой (Dimensions)", async () => {
    const { fake, call } = setupReports();
    const { r, text } = await call("read.analytics.get_sales", period);
    expect(r.isError, text).toBeFalsy();
    expect((JSON.parse(text) as { total: number }).total).toBe(120);
    expect(turnovers).toEqual(["AccumulationRegister_Продажи: Организация"]);
    expect(fake.violations).toEqual([]);
  });

  it("get_sales_report — склад, выручка без НДС, себестоимость, скидка", async () => {
    const { fake, call } = setupReports();
    const { r, text } = await call("read.analytics.get_sales_report", { ...period, groupBy: ["warehouse"] });
    expect(r.isError, text).toBeFalsy();
    expect(JSON.parse(text)).toMatchObject({ revenue: 120, revenueExVat: 100, cost: 50, discount: 10 });
    expect(text).not.toMatch(/"costExVat"|"marginExVat"/);
    expect(turnovers).toEqual(["AccumulationRegister_Продажи: Склад"]);
    expect(fake.violations).toEqual([]);
  });

  it("папки товаров работают и в Рознице: отбор и свёртка — по справочнику «Номенклатура»", async () => {
    const { call, fake } = setupReports();
    const r = await call("read.analytics.get_sales_report", {
      ...period,
      groupBy: ["itemGroup"],
      itemGroupLevel: 1,
    });
    expect(r.r.isError, r.text).toBeFalsy();
    expect(JSON.parse(r.text)).toMatchObject({ revenue: 120, count: 1 });
    expect(fake.violations).toEqual([]);
  });

  it("подразделения с подчинёнными — по «Структурным единицам»", async () => {
    const { call, fake } = setupReports();
    const r = await call("read.analytics.get_sales_report", {
      ...period,
      groupBy: ["department"],
      departments: [id],
      includeSubdepartments: true,
    });
    expect(r.r.isError, r.text).toBeFalsy();
    expect(JSON.parse(r.text)).toMatchObject({ revenue: 120 });
    expect(fake.violations).toEqual([]);
  });

  it("исключения: склад и покупатель в продажах; у закупок склада нет — отказ, поставщик — можно", async () => {
    const { call } = setupReports();
    const other = "99999999-0000-4000-8000-000000000001";
    const rep = "read.analytics.get_sales_report";
    const all = await call(rep, { ...period, groupBy: ["item"], excludePartners: [other] });
    expect(JSON.parse(all.text)).toMatchObject({ revenue: 120, excluded: { revenue: 0 } });
    const none = await call(rep, { ...period, groupBy: ["item"], excludeWarehouses: [id] });
    expect(JSON.parse(none.text)).toMatchObject({ revenue: 0, count: 0, excluded: { revenue: 120 } });
    const buy = "read.analytics.get_purchases_report";
    const refused = await call(buy, { ...period, groupBy: ["item"], excludeWarehouses: [id] });
    expect(refused.r.isError).toBe(true);
    expect(refused.text).toContain("исключения недоступны");
    const sup = await call(buy, { ...period, groupBy: ["item"], excludePartners: [SUP] });
    expect(JSON.parse(sup.text)).toMatchObject({ amount: 0, excluded: { amount: 300 } });
  });

  it("get_sales_report — пустой период: себестоимости без НДС нет и в итоге, не ноль (ревью Розницы 1.1, раунд 2)", async () => {
    const { fake, call } = setupReports();
    const empty = await call("read.analytics.get_sales_report", {
      from: "2021-01-01",
      to: "2021-06-30",
      groupBy: ["warehouse"],
    });
    expect(empty.r.isError, empty.text).toBeFalsy();
    expect(empty.text).not.toMatch(/"costExVat"|"marginExVat"/);
    const cmp = await call("read.analytics.get_sales_report", {
      ...period,
      groupBy: ["warehouse"],
      compareWith: "previousYear",
    });
    expect(cmp.r.isError, cmp.text).toBeFalsy();
    expect(cmp.text).not.toMatch(/"costExVat"|"marginExVat"/);
    expect((JSON.parse(cmp.text) as { compare: Record<string, unknown> }).compare).toMatchObject({
      revenue: 0,
    });
    expect(fake.violations).toEqual([]);
  });

  it("get_purchases_report — поставщик из документа; склад — отказ", async () => {
    const { fake, call } = setupReports();
    const { r, text } = await call("read.analytics.get_purchases_report", {
      ...period,
      groupBy: ["partner"],
    });
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as {
      amount: number;
      amountExVat: number;
      items: Array<{ partnerRef: string }>;
    };
    expect(out).toMatchObject({ amount: 300, amountExVat: 250 });
    expect(out.items[0]!.partnerRef).toBe(SUP);
    const bad = await call("read.analytics.get_purchases_report", { ...period, groupBy: ["warehouse"] });
    expect(bad.r.isError).toBe(true);
    expect(bad.text).toContain("нет склада");
    expect(fake.violations).toEqual([]);
  });

  it("get_sales_breakdown / get_purchases_breakdown — накладные только своей операции", async () => {
    const { fake, call } = setupReports();
    const s = await call("read.analytics.get_sales_breakdown", { ...period, groupBy: "total" });
    expect(s.r.isError, s.text).toBeFalsy();
    const p = await call("read.analytics.get_purchases_breakdown", { ...period, groupBy: "total" });
    expect(p.r.isError, p.text).toBeFalsy();
    expect(filters.find(([b]) => b === "Document_РасходнаяНакладная")?.[1]).toContain(
      "ВидОперации eq 'ПродажаПокупателю'",
    );
    expect(filters.find(([b]) => b === "Document_ПриходнаяНакладная")?.[1]).toContain(
      "ВидОперации eq 'ПоступлениеОтПоставщика'",
    );
    expect(fake.violations).toEqual([]);
  });
});

describe("Розница: цены", () => {
  it("get_prices — срез последних независимого регистра, снятые цены не показываются, mechanism=unf", async () => {
    const KIND = "99999999-0000-4000-8000-000000000001";
    const OLD = "cccccccc-0000-4000-8000-000000000002";
    const fake = fake1C(
      {},
      {
        schema: "rtl30",
        data: (q) => {
          if (q.base === "InformationRegister_ЦеныНоменклатуры" && q.fn === "SliceLast")
            return [
              {
                Period: "2022-06-20T00:00:00",
                ВидЦен_Key: KIND,
                Номенклатура_Key: id,
                Цена: 120,
                Актуальность: true,
              },
              {
                Period: "2022-06-21T00:00:00",
                ВидЦен_Key: KIND,
                Номенклатура_Key: OLD,
                Цена: 99,
                Актуальность: false,
              },
            ];
          if (q.base === "Catalog_ВидыЦен" && !q.fn) return [{ Ref_Key: KIND, Description: "Розничная" }];
          return undefined;
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const t = tools["read.analytics.get_prices"]!;
    const r = await t.handler(t.inputSchema!.parse({}), {});
    const text = r.content?.map((c) => c.text).join("") ?? "";
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as { mechanism: string; items: Array<{ ref: string; price: number }> };
    expect(out.mechanism).toBe("unf");
    expect(out.items.map((i) => [i.ref, i.price])).toEqual([[id, 120]]);
    expect(fake.violations).toEqual([]);
  });

  it("установка цен: строки «Запасы», вид цен и валюта в строке; ответственного нет — отказ; без записи", async () => {
    const KIND = "99999999-0000-4000-8000-000000000001";
    const CUR = "99999999-0000-4000-8000-000000000002";
    const fake = fake1C(
      {
        READ_ONLY: "false",
        ODATA_WRITABLE: "true",
        ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-unf-")),
      },
      {
        schema: "rtl30",
        data: (q) => {
          if (q.base === "Catalog_ВидыЦен" && !q.fn)
            return [{ Ref_Key: KIND, Description: "Розничная", ВалютаЦены_Key: CUR }];
          if (q.base === "InformationRegister_ЦеныНоменклатуры") return [];
          return undefined;
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const t = tools["write.pricing.create_price_setting"]!;
    const r = await t.handler(
      t.inputSchema!.parse({
        priceKind: "Розничная",
        lines: [{ itemRef: id, price: 799 }],
        date: "2026-12-17T10:00:00",
      }),
      {},
    );
    const text = r.content?.map((c) => c.text).join("") ?? "";
    expect(r.isError, text.slice(0, 400)).toBeFalsy();
    const out = JSON.parse(text) as { mechanism: string; view: { tables: Record<string, unknown[]> } };
    expect(out.mechanism).toBe("unf");
    expect(out.view.tables["Запасы"]).toHaveLength(1);
    const withResp = await t.handler(
      t.inputSchema!.parse({
        priceKind: "Розничная",
        lines: [{ itemRef: id, price: 1 }],
        responsibleRef: id,
      }),
      {},
    );
    expect(withResp.isError).toBe(true);
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
    expect(fake.violations).toEqual([]);
  });
});

describe("Розница: закупки — последние цены и заказы поставщикам", () => {
  const ORDER = "ffffffff-0000-4000-8000-00000000000b";
  const REC = "ffffffff-0000-4000-8000-00000000000c";
  const SUP = "eeeeeeee-0000-4000-8000-00000000000d";
  const setupPurchases = () => {
    const fake = fake1C(
      {},
      {
        schema: "rtl30",
        data: (q) => {
          if (q.base === "AccumulationRegister_ЗаказыПоставщикам" && q.fn === "Balance")
            return [
              { ЗаказПоставщику_Key: ORDER, Номенклатура_Key: id, Склад_Key: id, КоличествоBalance: 2 },
            ];
          if (q.base === "AccumulationRegister_Закупки_RecordType")
            return [
              {
                Period: "2022-02-09T00:00:00",
                Recorder: REC,
                Recorder_Type: "StandardODATA.Document_ПриходнаяНакладная",
                LineNumber: "1",
                Номенклатура_Key: id,
                Количество: 10,
                Сумма: 120,
                СуммаНДС: 20,
              },
              {
                Period: "2022-03-01T00:00:00",
                Recorder: REC,
                Recorder_Type: "StandardODATA.Document_ПриходнаяНакладная",
                LineNumber: "2",
                Номенклатура_Key: id,
                Количество: -1,
                Сумма: -12,
                СуммаНДС: -2,
              },
            ];
          if (q.fn) return undefined;
          if (q.base === "Document_ЗаказПоставщику")
            return [
              {
                Ref_Key: ORDER,
                Number: "З-1",
                Date: "2022-01-10T00:00:00",
                Контрагент_Key: SUP,
                ДатаПоступления: "2022-01-20T00:00:00",
                Запасы: [
                  {
                    Номенклатура_Key: id,
                    Характеристика_Key: "00000000-0000-0000-0000-000000000000",
                    Количество: 5,
                    Всего: 600,
                  },
                ],
              },
            ];
          if (q.base === "Document_ПриходнаяНакладная") return [{ Ref_Key: REC, Контрагент_Key: SUP }];
          return undefined;
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const call = async (name: string, args: Record<string, unknown>) => {
      const t = tools[name]!;
      const r = await t.handler(t.inputSchema ? t.inputSchema.parse(args) : args, {});
      return { r, text: r.content?.map((c) => c.text).join("") ?? "" };
    };
    return { fake, call };
  };

  it("get_last_purchase_prices — цена из записи «Закупок», возврат не цена, поставщик из документа", async () => {
    const { fake, call } = setupPurchases();
    const { r, text } = await call("read.analytics.get_last_purchase_prices", {
      items: [id],
      from: "2022-01-01",
    });
    expect(r.isError, text).toBeFalsy();
    const item = (JSON.parse(text) as { items: Array<Record<string, unknown>> }).items[0]!;
    expect(item).toMatchObject({ price: 12, priceExVat: 10, quantity: 10, partnerRef: SUP });
    expect(fake.violations).toEqual([]);
  });

  it("get_open_supplier_orders — остаток из регистра, заказано и сумма из строк заказа", async () => {
    const { fake, call } = setupPurchases();
    const { r, text } = await call("read.analytics.get_open_supplier_orders", {});
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as { items: Array<Record<string, unknown>> };
    expect(out.items[0]).toMatchObject({
      orderNumber: "З-1",
      partnerRef: SUP,
      ordered: 5,
      notReceived: 2,
      amount: 240,
      expectedDate: "2022-01-20",
    });
    expect(fake.violations).toEqual([]);
  });
});

describe("Розница: расчёты и неоплаченные счета", () => {
  const CP = "eeeeeeee-0000-4000-8000-00000000000e";
  const CTR = "dddddddd-0000-4000-8000-00000000000f";
  const DOC = "ffffffff-0000-4000-8000-000000000010";
  const INV = "ffffffff-0000-4000-8000-000000000011";
  const setupDebts = () => {
    const fake = fake1C(
      {},
      {
        schema: "rtl30",
        data: (q) => {
          if (q.base === "AccumulationRegister_РасчетыСПокупателями" && q.fn === "Balance")
            return [
              {
                ТипРасчетов: "Долг",
                Контрагент_Key: CP,
                Договор_Key: CTR,
                Документ: DOC,
                Документ_Type: "StandardODATA.Document_РасходнаяНакладная",
                СуммаBalance: 1000,
              },
              { ТипРасчетов: "Аванс", Контрагент_Key: CP, Договор_Key: CTR, СуммаBalance: -300 },
            ];
          if (q.base === "AccumulationRegister_ОплатаСчетовИЗаказов_RecordType")
            return [
              {
                СчетНаОплату: INV,
                СчетНаОплату_Type: "StandardODATA.Document_СчетНаОплату",
                СуммаАванса: 100,
                СуммаОплаты: 50,
              },
              {
                СчетНаОплату: INV,
                СчетНаОплату_Type: "StandardODATA.Document_ЗаказПокупателя",
                СуммаАванса: 999,
                СуммаОплаты: 0,
              },
            ];
          if (q.fn) return undefined;
          if (q.base === "Document_РасходнаяНакладная")
            return [{ Ref_Key: DOC, Date: "2022-01-10T00:00:00" }];
          if (q.base === "Catalog_ДоговорыКонтрагентов") return [{ Ref_Key: CTR, СрокОплатыПокупателя: 10 }];
          if (q.base === "Document_СчетНаОплату")
            return [
              {
                Ref_Key: INV,
                Number: "С-1",
                Date: "2022-03-01T00:00:00",
                Контрагент_Key: CP,
                СуммаДокумента: 400,
                DeletionMark: false,
              },
            ];
          return undefined;
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const call = async (name: string, args: Record<string, unknown>) => {
      const t = tools[name]!;
      const r = await t.handler(t.inputSchema ? t.inputSchema.parse(args) : args, {});
      return { r, text: r.content?.map((c) => c.text).join("") ?? "" };
    };
    return { fake, call };
  };

  it("get_partner_settlements — долг и аванс по контрагенту, плановая дата = документ + срок договора", async () => {
    const { fake, call } = setupDebts();
    const { r, text } = await call("read.analytics.get_partner_settlements", {
      side: "clients",
      asOf: "2022-02-01",
    });
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as Record<string, unknown> & { aging: Record<string, number> };
    expect(out).toMatchObject({ debt: 1000, prepayment: 300, net: 700, overdue: 1000 });
    expect(out.aging.days1to30).toBe(1000);
    const mgr = await call("read.analytics.get_partner_settlements", { side: "clients", byManager: true });
    expect(mgr.r.isError).toBe(true);
    expect(fake.violations).toEqual([]);
  });

  it("get_unpaid_invoices — оплата = аванс + оплата платежей со ссылкой на счёт (заказы не в счёт)", async () => {
    const { fake, call } = setupDebts();
    const { r, text } = await call("read.analytics.get_unpaid_invoices", {
      from: "2022-01-01",
      to: "2022-06-30",
    });
    expect(r.isError, text).toBeFalsy();
    expect(JSON.parse(text)).toMatchObject({ count: 1, totalAmount: 400, totalPaid: 150, totalUnpaid: 250 });
    expect(fake.violations).toEqual([]);
  });

  it("get_debtors — отказ по замыслу со ссылкой на get_partner_settlements", async () => {
    const { call } = setupDebts();
    const { r, text } = await call("read.analytics.get_debtors", {});
    expect(r.isError).toBe(true);
    expect(text).toContain("get_partner_settlements");
  });
});

describe("Розница: история документа", () => {
  it("ответственный — из «Сотрудников», про проводки — что бухучёта нет", async () => {
    const EMP = "eeeeeeee-0000-4000-8000-000000000012";
    const fake = fake1C(
      {},
      {
        schema: "rtl30",
        data: (q) => {
          if (q.fn) return undefined;
          if (q.base === "Document_РасходнаяНакладная")
            return [{ Ref_Key: id, Number: "1", Posted: true, Ответственный_Key: EMP }];
          if (q.base === "Catalog_Сотрудники") return [{ Ref_Key: EMP, Description: "Кассир" }];
          return undefined;
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const t = tools["read.audit.get_document_history"]!;
    const r = await t.handler(
      t.inputSchema!.parse({ documentEntity: "Document_РасходнаяНакладная", documentRef: id }),
      {},
    );
    const text = r.content?.map((c) => c.text).join("") ?? "";
    expect(r.isError, text).toBeFalsy();
    const out = JSON.parse(text) as {
      responsible: { name?: string };
      accountingMovements: { detail: string };
    };
    expect(out.responsible.name).toBe("Кассир");
    expect(out.accountingMovements.detail).toContain("Рознице");
    expect(fake.violations).toEqual([]);
  });
});

describe("Розница: поиск по ответственному", () => {
  const setupResp = (person: string) => {
    const USER = "eeeeeeee-0000-4000-8000-000000000020";
    const EMP = "eeeeeeee-0000-4000-8000-000000000021";
    const PERSON = "eeeeeeee-0000-4000-8000-000000000022";
    const filters: string[] = [];
    const fake = fake1C(
      {},
      {
        schema: "rtl30",
        data: (q) => {
          if (q.fn) return undefined;
          const f = q.params.get("$filter") ?? "";
          if (q.base === "Catalog_Сотрудники")
            return f.includes(USER) ? [] : [{ Ref_Key: EMP, Description: "Кассир", Физлицо_Key: PERSON }];
          if (q.base === "Catalog_Пользователи") return [{ Ref_Key: USER, ФизическоеЛицо_Key: person }];
          if (q.base === "Document_ЧекККМ") filters.push(f);
          return undefined;
        },
      },
    );
    const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
    const t = tools["read.document.search_documents"]!;
    const run = () =>
      t.handler(
        t.inputSchema!.parse({ kind: "sales", responsibleRef: USER, from: "2022-01-01", to: "2022-01-31" }),
        {},
      );
    return { run, filters, EMP, PERSON, fake };
  };
  it("пользователь → сотрудник того же физлица: отбор по сотруднику", async () => {
    const PERSON = "eeeeeeee-0000-4000-8000-000000000022";
    const s = setupResp(PERSON);
    const r = await s.run();
    expect(r.isError, r.content?.[0]?.text).toBeFalsy();
    expect(s.filters.join(" ")).toContain(`Ответственный_Key eq guid'${s.EMP}'`);
    expect(s.fake.violations).toEqual([]);
  });
  it("у пользователя нет физлица — отказ с подсказкой, а не тихий ноль", async () => {
    const s = setupResp("00000000-0000-0000-0000-000000000000");
    const r = await s.run();
    expect(r.isError).toBe(true);
    expect(r.content?.[0]?.text).toContain("Ref_Key сотрудника");
  });
});
