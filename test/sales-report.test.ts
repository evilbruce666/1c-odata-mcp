import { describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { aggregate, buckets, minusYear, previousPeriod, readTradeReport } from "../src/odata/sales-report.js";
import { withToolCall } from "../src/odata/call-context.js";
import { findUncostedSales, uncostedBudget } from "../src/odata/uncosted-sales.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";
import { PROMPTS } from "../src/mcp/prompts.js";

/**
 * 1.1: продажи в разрезах (get_sales_report). Итоги — с ручным расчётом рядом с данными; УТ — обороты регистра продаж
 * со свёрткой Dimensions, Бухгалтерия — обороты счетов 90. Данные выдуманы, схемы — снимки УТ 11.5 и БП 3.0.
 */
const g = (k: string, n: number) => `${k.repeat(8)}-0000-4000-8000-${String(n).padStart(12, "0")}`;
const D1 = g("d", 1);
const D2 = g("d", 2);
const M1 = g("e", 1);
const W1 = g("f", 1);
const I1 = g("a", 1);
const I2 = g("a", 2);
const P1 = g("b", 1);

describe("части периода и сравнение", () => {
  it("месяцы, недели с понедельника, кварталы; края обрезаны по периоду", () => {
    expect(buckets("2026-09-15", "2026-11-02", "month").map((b) => [b.label, b.from, b.to])).toEqual([
      ["2026-09", "2026-09-15", "2026-09-30"],
      ["2026-10", "2026-10-01", "2026-10-31"],
      ["2026-11", "2026-11-01", "2026-11-02"],
    ]);
    expect(buckets("2026-11-04", "2026-11-12", "week").map((b) => [b.from, b.to])).toEqual([
      ["2026-11-04", "2026-11-08"],
      ["2026-11-09", "2026-11-12"],
    ]);
    expect(buckets("2026-01-01", "2026-12-31", "quarter").map((b) => b.label)).toEqual([
      "2026-Q1",
      "2026-Q2",
      "2026-Q3",
      "2026-Q4",
    ]);
    expect(() => buckets("2026-01-01", "2026-12-31", "day")).toThrow(/Слишком много частей/);
    expect(() => buckets("2026-02-01", "2026-01-01", "month")).toThrow(/позже конца/);
  });

  it("прошлый период: целые месяцы — столько же месяцев назад, иначе столько же дней; год назад — 29.02 → 28.02", () => {
    expect(previousPeriod("2026-10-01", "2026-10-31")).toEqual({ from: "2026-09-01", to: "2026-09-30" });
    expect(previousPeriod("2026-10-01", "2026-12-31")).toEqual({ from: "2026-07-01", to: "2026-09-30" });
    expect(previousPeriod("2026-03-01", "2026-03-31")).toEqual({ from: "2026-02-01", to: "2026-02-28" });
    expect(previousPeriod("2026-11-10", "2026-11-16")).toEqual({ from: "2026-11-03", to: "2026-11-09" });
    // Ревью 1.1: текущий месяц «по сегодня» — те же числа прошлого месяца, а не столько же дней перед периодом.
    expect(previousPeriod("2026-11-01", "2026-11-22")).toEqual({ from: "2026-10-01", to: "2026-10-22" });
    expect(previousPeriod("2026-03-01", "2026-03-30")).toEqual({ from: "2026-02-01", to: "2026-02-28" });
    expect(minusYear("2024-02-29")).toBe("2023-02-28");
    expect(minusYear("2026-10-31")).toBe("2025-10-31");
    // Ревью 1.1: конец периода 28.02 в году после високосного — 29.02 год назад, а не потерянный день.
    expect(minusYear("2025-02-28", true)).toBe("2024-02-29");
    expect(minusYear("2025-02-28")).toBe("2024-02-28");
    expect(minusYear("2026-02-28", true)).toBe("2025-02-28");
  });

  it("свёртка: метрика, которую нельзя разделить (undefined), не превращается в ноль", () => {
    const rows = aggregate(
      [
        {
          dims: { department: D1 },
          quantity: 1,
          revenueCents: 100,
          revenueExVatCents: 80,
          costCents: 50,
          costExVatCents: 40,
        },
        {
          dims: { department: D1 },
          quantity: 2,
          revenueCents: 200,
          revenueExVatCents: undefined,
          costCents: 60,
          costExVatCents: 50,
        },
      ],
      ["department"],
    );
    expect(rows).toEqual([
      expect.objectContaining({
        quantity: 3,
        revenueCents: 300,
        revenueExVatCents: undefined,
        costCents: 110,
      }),
    ]);
  });
});

// ─── Управление торговлей ───

const sale = (o: {
  dep: string;
  mgr?: string;
  item: string;
  q: number;
  rev: number;
  cost: number;
  partner?: string;
  wh?: string;
}) => ({
  Подразделение_Key: o.dep,
  Менеджер_Key: o.mgr ?? M1,
  Склад: o.wh ?? W1,
  Склад_Type: "StandardODATA.Catalog_Склады",
  ХозяйственнаяОперация: "РеализацияКлиенту",
  АналитикаУчетаНоменклатуры: { Номенклатура_Key: o.item },
  АналитикаУчетаПоПартнерам: { Партнер_Key: o.partner ?? P1, Организация_Key: g("c", 1) },
  КоличествоTurnover: o.q,
  СуммаВыручкиTurnover: o.rev,
  СуммаВыручкиБезНДСTurnover: Math.round((o.rev / 1.2) * 100) / 100,
  СтоимостьTurnover: o.cost,
  СтоимостьБезНДСTurnover: Math.round((o.cost / 1.2) * 100) / 100,
  ДопРасходыTurnover: 0,
  ДопРасходыБезНДСTurnover: 0,
});
// Октябрь: D1 — 2 строки (выручка 300), D2 — 1 строка (выручка 50). Сентябрь: D1 — 100, D2 — 100.
const OCT = [
  sale({ dep: D1, item: I1, q: 2, rev: 200, cost: 120 }),
  sale({ dep: D1, item: I2, q: 1, rev: 100, cost: 70 }),
  sale({ dep: D2, item: I1, q: 1, rev: 50, cost: 40 }),
];
const SEP = [
  sale({ dep: D1, item: I1, q: 1, rev: 100, cost: 60 }),
  sale({ dep: D2, item: I2, q: 1, rev: 100, cost: 60 }),
];

async function tradeSetup(
  schema: FakeSchema = "ut11",
  byStart?: (start: string) => Record<string, unknown>[],
  env: Record<string, string> = {},
) {
  const seen: FakeQuery[] = [];
  const fake = fake1C(
    { READ_ONLY: "true", ...env },
    {
      schema,
      data: (q) => {
        seen.push(q);
        if (q.base === "AccumulationRegister_ВыручкаИСебестоимостьПродаж" && q.fn === "Turnovers" && byStart)
          return byStart(String(q.args["StartPeriod"]));
        if (q.base === "AccumulationRegister_ВыручкаИСебестоимостьПродаж" && q.fn === "Turnovers")
          return String(q.args["StartPeriod"]).includes("2026-10")
            ? OCT
            : String(q.args["StartPeriod"]).includes("2026-09")
              ? SEP
              : [];
        return undefined;
      },
    },
  );
  const [a, b] = InMemoryTransport.createLinkedPair();
  await createServer(fake.ctx).connect(a);
  const client = new Client({ name: "t", version: "1" });
  await client.connect(b);
  const call = async (args: object) => {
    const r = (await client.callTool({
      name: "read.analytics.get_sales_report",
      arguments: { from: "2026-10-01", to: "2026-10-31", ...args },
    })) as {
      isError?: boolean;
      structuredContent: Record<string, unknown> & { items: Array<Record<string, unknown>> };
      content: { text: string }[];
    };
    return { ...r, text: r.content.map((c) => c.text).join("") };
  };
  return { call, fake, seen };
}

describe("get_sales_report в Управлении торговлей", () => {
  it("по подразделениям: выручка, себестоимость и маржа совпадают с ручным расчётом; свёртка Dimensions на стороне 1С", async () => {
    const { call, fake, seen } = await tradeSetup();
    const r = await call({ groupBy: ["department"] });
    expect(r.isError, r.text).toBeFalsy();
    const s = r.structuredContent;
    expect(s["configuration"]).toBe("trade");
    expect([s["revenue"], s["cost"], s["margin"], s["quantity"]]).toEqual([350, 230, 120, 4]);
    expect(r.structuredContent.items.map((i) => [i["departmentRef"], i["revenue"], i["margin"]])).toEqual([
      [D1, 300, 110],
      [D2, 50, 10],
    ]);
    // Первым идёт свёрнутый вопрос, есть ли в базе труд и накладные.
    const dims = seen.filter((x) => x.fn === "Turnovers").map((x) => x.args["Dimensions"]);
    // Последним — товары последнего дня: есть ли у них себестоимость (uncostedSales).
    expect(dims).toEqual(["ХозяйственнаяОперация", "Подразделение", "АналитикаУчетаНоменклатуры"]);
    expect(s["uncostedSales"]).toBeUndefined();
    expect(fake.violations).toEqual([]);
  });

  it("подразделение × месяц и сравнение с прошлым периодом: prev и рост выручки по строке", async () => {
    const { call } = await tradeSetup();
    const r = await call({
      groupBy: ["department", "period"],
      period: "month",
      compareWith: "previousPeriod",
    });
    expect(r.isError, r.text).toBeFalsy();
    const rows = r.structuredContent.items.map((i) => [
      i["departmentRef"],
      i["period"],
      i["revenue"],
      (i["prev"] as { revenue: number } | null)?.revenue ?? null,
      i["growth"],
    ]);
    expect(rows).toEqual([
      [D1, "2026-10", 300, 100, 200],
      [D2, "2026-10", 50, 100, -50],
    ]);
    expect(r.structuredContent["compare"]).toMatchObject({
      from: "2026-09-01",
      to: "2026-09-30",
      revenue: 200,
    });
  });

  it("sortBy margin и abc; отбор departments; неподдерживаемое сочетание — отказ схемы", async () => {
    const { call } = await tradeSetup();
    const r = await call({ groupBy: ["item"], sortBy: "margin", abc: true });
    const items = r.structuredContent.items;
    // I1: 250 − 160 = 90; I2: 100 − 70 = 30. Класс — по накопленной доле с самой позицией: I1 — 75 % → A, I2 — 100 % → C.
    expect(items.map((i) => [i["itemRef"], i["margin"], i["abcClass"]])).toEqual([
      [I1, 90, "A"],
      [I2, 30, "C"],
    ]);
    const only = await call({ groupBy: ["item"], departments: [D2] });
    expect(only.structuredContent["revenue"]).toBe(50);
  });

  // Ревью 1.1: у марта 6 недельных частей, у апреля 5. Лишняя мартовская часть «2026-03-30 (неделя)» сохраняла метку,
  // совпадавшую с меткой первой апрельской части, и prev строки складывал 1 марта и 30–31 марта. Старые тесты
  // сравнивали месяц с месяцем — частей поровну, лишней не бывало.
  it("сравнение по неделям: лишняя часть прошлого периода не складывается с чужой строкой — она в «ушедших»", async () => {
    const { call } = await tradeSetup("ut11", (start) =>
      start.includes("2026-03-01")
        ? [sale({ dep: D1, item: I1, q: 1, rev: 1, cost: 0 })]
        : start.includes("2026-03-30")
          ? [sale({ dep: D1, item: I1, q: 1, rev: 61, cost: 0 })]
          : start.includes("2026-04-01")
            ? [sale({ dep: D1, item: I1, q: 1, rev: 10, cost: 0 })]
            : [],
    );
    const r = await call({
      from: "2026-04-01",
      to: "2026-04-30",
      groupBy: ["period"],
      period: "week",
      compareWith: "previousPeriod",
    });
    expect(r.isError, r.text).toBeFalsy();
    const first = r.structuredContent.items.find((i) => i["period"] === "2026-03-30 (неделя)")!;
    expect((first["prev"] as { revenue: number }).revenue).toBe(1);
    expect(r.structuredContent["compare"]).toMatchObject({ revenue: 62 });
    expect(String(r.structuredContent["note"])).toContain("только в прошлом периоде");
  });

  // Ревью 1.1: неполные недели сравниваются по номеру (1–4 октября против 1–6 сентября) — без слова об этом.
  it("сравнение неполных частей разной длины — названо в note; целые месяцы — без заметки", async () => {
    const { call } = await tradeSetup();
    const w = await call({ groupBy: ["period"], period: "week", compareWith: "previousPeriod" });
    expect(w.isError, w.text).toBeFalsy();
    const note = String(w.structuredContent["note"]);
    expect(note).toContain("2026-10-01…2026-10-04 (4 дн.) против 2026-09-01…2026-09-06 (6 дн.)");
    const m = await call({ groupBy: ["period"], period: "month", compareWith: "previousPeriod" });
    expect(String(m.structuredContent["note"])).not.toContain("Неполные части");
  });

  // Ревью 1.1: при переполнении общая подсказка советовала «добавьте фильтр», а отборы отчёта применяются после чтения.
  it("переполнение: подсказка про разрезы и шаг, тип ошибки прежний (overflow)", async () => {
    const many = Array.from({ length: 1001 }, (_, i) =>
      sale({
        dep: D1,
        item: `${"0".repeat(8)}-0000-0000-0000-${String(i).padStart(12, "0")}`,
        q: 1,
        rev: 1,
        cost: 0,
      }),
    );
    const { call } = await tradeSetup("ut11", () => many, { ODATA_ANALYTICS_MAX_ROWS: "1000" });
    const r = await call({ groupBy: ["item"] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("отборы отчёта число строк из 1С не уменьшают");
    expect(r.text).not.toContain("добавьте фильтр");
    expect(JSON.stringify((r as { _meta?: unknown })._meta)).toContain("overflow");
  });
});

describe("продажи без себестоимости в конце периода (УТ)", () => {
  const SERVICE = g("a", 9);
  /** Продажи по дням; справочник отдаёт услуги; остальное — синтетика. */
  async function days(
    byDay: Record<string, Array<ReturnType<typeof sale>>>,
    o: { services?: () => Record<string, unknown>[]; hidden?: string[]; env?: Record<string, string> } = {},
  ) {
    const seen: FakeQuery[] = [];
    const fake = fake1C(
      { READ_ONLY: "true", ...o.env },
      {
        schema: "ut11",
        ...(o.hidden ? { hidden: o.hidden } : {}),
        data: (q) => {
          seen.push(q);
          if (
            q.base === "Catalog_Номенклатура" &&
            String(q.params.get("$filter")).includes("ТипНоменклатуры")
          )
            return o.services ? o.services() : [{ Ref_Key: SERVICE }];
          if (q.base !== "AccumulationRegister_ВыручкаИСебестоимостьПродаж" || q.fn !== "Turnovers")
            return undefined;
          const day = (k: string) => /\d{4}-\d{2}-\d{2}/.exec(String(q.args[k]))![0];
          const [from, to] = [day("StartPeriod"), day("EndPeriod")];
          return Object.entries(byDay)
            .filter(([d]) => d >= from && d <= to)
            .flatMap(([, r]) => r);
        },
      },
    );
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const call = async (args: object = {}) => {
      const r = (await client.callTool({
        name: "read.analytics.get_sales_report",
        arguments: { from: "2026-10-01", to: "2026-10-31", groupBy: ["department"], ...args },
      })) as { isError?: boolean; structuredContent: Record<string, unknown>; content: { text: string }[] };
      return { ...r, text: r.content.map((c) => c.text).join("") };
    };
    return { call, fake, seen };
  }
  const costed = sale({ dep: D1, item: I1, q: 1, rev: 1000, cost: 700 });
  const bare = (rev: number, over: Partial<Parameters<typeof sale>[0]> = {}) =>
    sale({ dep: D1, item: I2, q: 1, rev, cost: 0, ...over });

  it("хвост 30–31: первый день, сумма и доли; рассчитанные дни раньше не входят", async () => {
    const { call, fake } = await days({
      "2026-10-28": [bare(500)], // пробел раньше рассчитанного дня — не хвост
      "2026-10-29": [costed, bare(20)], // 2 % — одиночный товар рассчитанного дня
      "2026-10-30": [sale({ dep: D1, item: I1, q: 1, rev: 300, cost: 200 }), bare(100)], // посчитан частично
      "2026-10-31": [bare(400)],
    });
    const r = await call();
    expect(r.isError, r.text).toBeFalsy();
    // 500 из 800 выручки товаров за два дня; выручка отчёта 500+1020+400+400 = 2320.
    expect(r.structuredContent["uncostedSales"]).toEqual({
      from: "2026-10-30",
      to: "2026-10-31",
      revenue: 500,
      sharePercent: 62.5,
      reportSharePercent: 21.6,
      complete: true,
    });
    expect(String(r.structuredContent["note"])).toContain("маржа завышена. С 2026-10-30");
    expect(fake.violations).toEqual([]);
  });

  it("рассчитанный период: предупреждения нет — ни из-за услуг, ни из-за возвратов, ни из-за мелочи", async () => {
    const { call } = await days({
      "2026-10-31": [costed, bare(900, { item: SERVICE }), bare(-500, { item: g("a", 3) }), bare(30)],
    });
    const r = await call();
    expect(r.structuredContent["uncostedSales"]).toBeUndefined();
    expect(r.text).not.toContain("завышена");
  });

  it("дни без продаж товаров пропускаются: в последний день только услуги, хвост виден", async () => {
    const { call } = await days({
      "2026-10-25": [costed],
      "2026-10-28": [bare(400)],
      "2026-10-31": [bare(900, { item: SERVICE })],
    });
    expect((await call()).structuredContent["uncostedSales"]).toMatchObject({
      from: "2026-10-28",
      revenue: 400,
      sharePercent: 100,
    });
  });

  it("отборы отчёта действуют и на проверку; товар за день складывается по складам и клиентам", async () => {
    const rows = {
      "2026-10-31": [
        bare(400, { dep: D2 }),
        // Один товар, два склада: себестоимость есть у одной строки — у товара она есть.
        sale({ dep: D1, item: I1, q: 1, rev: 300, cost: 0 }),
        sale({ dep: D1, item: I1, q: 1, rev: 300, cost: 500, wh: g("f", 2) }),
      ],
    };
    const { call } = await days(rows);
    expect((await call({ departments: [D1] })).structuredContent["uncostedSales"]).toBeUndefined();
    expect((await call({ departments: [D2] })).structuredContent["uncostedSales"]).toMatchObject({
      revenue: 400,
      sharePercent: 100,
    });
  });

  it("глубина ограничена 32 днями: рассчитанного дня нет — сказано, complete=false", async () => {
    const all: Record<string, Array<ReturnType<typeof sale>>> = {};
    for (let i = 0; i < 61; i++)
      all[new Date(Date.UTC(2026, 8, 1 + i)).toISOString().slice(0, 10)] = [bare(10)];
    const { call, seen } = await days(all);
    const r = await call({ from: "2026-09-01" });
    expect(r.structuredContent["uncostedSales"]).toMatchObject({
      from: "2026-09-30",
      revenue: 320,
      complete: false,
    });
    expect(String(r.structuredContent["note"])).toContain("могут быть и раньше 2026-09-30");
    expect(seen.filter((q) => q.args["Dimensions"] === "АналитикаУчетаНоменклатуры")).toHaveLength(32);
  });

  it("период по будущую дату: проверка начинается с сегодняшнего дня", async () => {
    const now = new Date();
    const p = (n: number) => String(n).padStart(2, "0");
    const today = `${now.getFullYear()}-${p(now.getMonth() + 1)}-${p(now.getDate())}`;
    const { call, seen } = await days({ [today]: [costed] });
    const r = await call({ from: today, to: `${now.getFullYear() + 1}-12-31` });
    expect(r.isError, r.text).toBeFalsy();
    const checks = seen.filter((q) => q.args["Dimensions"] === "АналитикаУчетаНоменклатуры");
    expect(checks.map((q) => q.args["StartPeriod"])).toEqual([`datetime'${today}T00:00:00'`]);
  });

  /** Запросы проверки (товары за день) отвечают с задержкой и прерываются, как настоящие. */
  function slowCheck(ms: number) {
    const fast = globalThis.fetch;
    vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
      if (decodeURIComponent(String(input)).includes("Dimensions='АналитикаУчетаНоменклатуры'"))
        await new Promise<void>((resolve, reject) => {
          const t = setTimeout(resolve, ms);
          init?.signal?.addEventListener("abort", () => {
            clearTimeout(t);
            reject(init.signal!.reason as Error);
          });
        });
      return fast(input, init);
    });
  }
  const DECEMBER_LIKE = Object.fromEntries(
    Array.from({ length: 31 }, (_, i) => [`2026-10-${String(i + 1).padStart(2, "0")}`, [bare(10)]]),
  );

  // Ревью 31.12.2026: до 32 запросов проверки не укладывались в лимит, и готовый отчёт пропадал. Прежние тесты
  // отвечали мгновенно и времени не видели.
  it("медленная 1С: проверка укладывается в остаток лимита вызова, отчёт приходит с найденным", async () => {
    const { call } = await days(DECEMBER_LIKE, { env: { ODATA_TOOL_DEADLINE_MS: "4000" } });
    await call({ to: "2026-10-01" }); // схема уже прочитана
    slowCheck(300);
    const r = await call();
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent["revenue"]).toBe(310);
    expect(r.structuredContent["uncostedSales"]).toMatchObject({ to: "2026-10-31", complete: false });
    expect(String(r.structuredContent["note"])).toContain("Рассчитанный день не найден");
  });

  it("один долгий запрос проверки прерывается сам, отчёт цел и пробел назван", async () => {
    const { call } = await days(DECEMBER_LIKE, { env: { ODATA_TOOL_DEADLINE_MS: "3000" } });
    await call({ to: "2026-10-01" });
    slowCheck(60_000);
    const r = await call();
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent["revenue"]).toBe(310);
    expect(r.structuredContent["uncostedSales"]).toBeUndefined();
    expect(String(r.structuredContent["note"])).toContain("проверить не успели");
  });

  it("отмена самого вызова — отмена, а не «проверить не удалось»", async () => {
    const { fake } = await days(DECEMBER_LIKE);
    slowCheck(60_000);
    const cancel = new AbortController();
    const conn = fake.ctx.db();
    const readDay = async (day: string) =>
      (await readTradeReport(conn, ["item"], [{ label: day, from: day, to: day }], {})).rows;
    const pending = withToolCall({ signal: cancel.signal, deadlineMs: 0 }, () =>
      findUncostedSales(fake.ctx.db(), { from: "2026-10-01", to: "2026-10-31" }, readDay, 30_000),
    );
    setTimeout(() => cancel.abort(), 300);
    await expect(pending).rejects.toThrow(/отменён клиентом/);
  });

  it("бюджет проверки: не больше 10 с, до 45-й секунды вызова и до 70 % лимита", () => {
    expect(uncostedBudget(1000, 0)).toBe(10_000);
    expect(uncostedBudget(40_000, 0)).toBe(5000);
    expect(uncostedBudget(48_500, 0)).toBeLessThan(0);
    expect(uncostedBudget(5000, 15_000)).toBe(5500);
  });

  it("32 дня без продаж товаров: ранние дни не проверялись — сказано", async () => {
    const { call } = await days({ "2026-09-05": [bare(400)] });
    const r = await call({ from: "2026-09-01" });
    expect(r.structuredContent["uncostedSales"]).toBeUndefined();
    expect(String(r.structuredContent["note"])).toContain("более ранние дни не проверялись");
  });

  it("крупный возврат: доля от выручки отчёта больше 100 % не показывается", async () => {
    const { call } = await days({ "2026-10-31": [bare(400), bare(-300, { item: g("a", 3) })] });
    const u = (await call()).structuredContent["uncostedSales"] as Record<string, unknown>;
    expect(u).toMatchObject({ revenue: 400, sharePercent: 100 });
    expect(u).not.toHaveProperty("reportSharePercent");
  });

  it("сбой проверки отчёт не отменяет, но назван; справочник не опубликован — тоже", async () => {
    const broken = await days(
      { "2026-10-31": [bare(400)] },
      {
        services: () => {
          throw new Error("сбой справочника");
        },
      },
    );
    for (const { call } of [
      broken,
      await days({ "2026-10-31": [bare(400)] }, { hidden: ["Catalog_Номенклатура"] }),
    ]) {
      const r = await call();
      expect(r.isError, r.text).toBeFalsy();
      expect(r.structuredContent["revenue"]).toBe(400);
      expect(r.structuredContent["uncostedSales"]).toBeUndefined();
      expect(String(r.structuredContent["note"])).toContain("Не удалось проверить");
    }
  });
});

// ─── Бухгалтерия ───

const A = { r: g("1", 1), v: g("1", 2), c: g("1", 3) };
const NG = g("2", 1);
const BP_ROWS = [
  {
    Account_Key: A.r,
    ExtDimension1: NG,
    ExtDimension1_Type: "StandardODATA.Catalog_НоменклатурныеГруппы",
    ExtDimension3: I1,
    ExtDimension3_Type: "StandardODATA.Catalog_Номенклатура",
    СуммаTurnoverCr: 1200,
    СуммаTurnoverDr: 0,
    КоличествоTurnoverCr: 3,
  },
  // Реформация баланса в конце года: Дт 90.01 — не вычитается из выручки.
  {
    Account_Key: A.r,
    ExtDimension1: NG,
    ExtDimension1_Type: "StandardODATA.Catalog_НоменклатурныеГруппы",
    СуммаTurnoverCr: 0,
    СуммаTurnoverDr: 1200,
  },
  {
    Account_Key: A.v,
    ExtDimension1: NG,
    ExtDimension1_Type: "StandardODATA.Catalog_НоменклатурныеГруппы",
    СуммаTurnoverDr: 200,
    СуммаTurnoverCr: 0,
  },
  {
    Account_Key: A.c,
    ExtDimension1: NG,
    ExtDimension1_Type: "StandardODATA.Catalog_НоменклатурныеГруппы",
    СуммаTurnoverDr: 700,
    СуммаTurnoverCr: 0,
  },
];
async function bpSetup(rows: object[] = BP_ROWS, departments: object[] = []) {
  const fake = fake1C(
    { READ_ONLY: "true" },
    {
      schema: "bp30",
      data: (q) =>
        q.base === "ChartOfAccounts_Хозрасчетный" && !q.fn
          ? [
              {
                Ref_Key: A.r,
                Code: "90.01.1",
                Description: "Выручка",
                ЗапретитьИспользоватьВПроводках: false,
              },
              { Ref_Key: A.v, Code: "90.03", Description: "НДС", ЗапретитьИспользоватьВПроводках: false },
              {
                Ref_Key: A.c,
                Code: "90.02.1",
                Description: "Себестоимость",
                ЗапретитьИспользоватьВПроводках: false,
              },
            ]
          : q.fn === "BalanceAndTurnovers"
            ? rows.map((r) => ({
                СуммаOpeningBalanceDr: 0,
                СуммаOpeningBalanceCr: 0,
                СуммаClosingBalanceDr: 0,
                СуммаClosingBalanceCr: 0,
                ...r,
              }))
            : q.base === "Catalog_НоменклатурныеГруппы"
              ? [{ Ref_Key: NG, Description: "Товары" }]
              : q.base === "Catalog_ПодразделенияОрганизаций" && departments.length
                ? (departments as Record<string, unknown>[])
                : undefined,
    },
  );
  const [a, b] = InMemoryTransport.createLinkedPair();
  await createServer(fake.ctx).connect(a);
  const client = new Client({ name: "t", version: "1" });
  await client.connect(b);
  return async (args: object) => {
    const r = (await client.callTool({
      name: "read.analytics.get_sales_report",
      arguments: { from: "2026-10-01", to: "2026-10-31", ...args },
    })) as {
      isError?: boolean;
      structuredContent: Record<string, unknown> & { items: Array<Record<string, unknown>> };
      content: { text: string }[];
    };
    return { ...r, text: r.content.map((c) => c.text).join("") };
  };
}

describe("get_sales_report в Бухгалтерии — счёт 90", () => {
  it("по номенклатурной группе: Кт 90.01, НДС Дт 90.03, себестоимость Дт 90.02; реформация не обнуляет выручку", async () => {
    const call = await bpSetup();
    const r = await call({ groupBy: ["itemGroup"] });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent.items).toEqual([
      expect.objectContaining({
        itemGroup: "Товары",
        itemGroupRef: NG,
        revenue: 1200,
        revenueExVat: 1000,
        cost: 700,
        margin: 500,
        marginExVat: 300,
        quantity: 3,
      }),
    ]);
  });

  it("по номенклатуре: НДС и себестоимость без номенклатуры не делятся — не выводятся, сказано в note", async () => {
    const call = await bpSetup();
    const r = await call({ groupBy: ["item"] });
    expect(r.isError, r.text).toBeFalsy();
    const it0 = r.structuredContent.items.find((i) => i["itemRef"] === I1)!;
    expect(it0["revenue"]).toBe(1200);
    expect(it0).not.toHaveProperty("margin");
    expect(it0).not.toHaveProperty("revenueExVat");
    expect(String(r.structuredContent["note"])).toContain("без нужного субконто");
  });

  // Ревью 1.1: у метрики без субконто разреза все строки сортировались нулями — порядок по ключу, класс C у всех, без
  // отказа и заметки. Старые тесты Бухгалтерии не задавали sortBy, а в УТ все метрики есть.
  it("sortBy по метрике, которой в разрезе нет (маржа по номенклатуре), — отказ, а не нули и класс C", async () => {
    const call = await bpSetup();
    for (const sortBy of ["margin", "marginExVat", "revenueExVat"]) {
      const r = await call({ groupBy: ["item"], sortBy, abc: true });
      expect(r.isError, sortBy).toBe(true);
      expect(r.text).toContain("этой метрики в выбранном разрезе нет");
    }
    const ok = await call({ groupBy: ["itemGroup"], sortBy: "margin", abc: true });
    expect(ok.isError, ok.text).toBeFalsy();
    expect(ok.structuredContent.items[0]).toMatchObject({ margin: 500, abcClass: "A" });
  });

  // Ревью 1.1, второй раунд: отказ на discount называл причиной НДС и себестоимость, а скидок в Бухгалтерии нет вовсе;
  // в итоге пустого результата стояло discount: 0.
  it("discount в Бухгалтерии: отказ с верной причиной; в итоге пустого результата скидки нет", async () => {
    const call = await bpSetup();
    const r = await call({ groupBy: ["item"], sortBy: "discount" });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("не считается по этому регистру");
    expect(r.text).not.toContain("90.03");
    const empty = await call({ from: "2026-05-01", to: "2026-05-31", groupBy: ["itemGroup"] });
    expect(empty.isError, empty.text).toBeFalsy();
    expect(empty.structuredContent).not.toHaveProperty("discount");
  });

  // Ревью 1.1: в незакрытом месяце 90.02 пуст — маржа равна выручке (100 %), а note говорил только общее.
  it("месяц без себестоимости по 90.02 — названо в note, цифры не прячутся", async () => {
    const noCost = BP_ROWS.filter((r) => r.Account_Key !== A.c);
    const call = await bpSetup(noCost);
    const r = await call({ groupBy: ["itemGroup"] });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent).toMatchObject({ revenue: 1200, margin: 1200 });
    expect(String(r.structuredContent["note"])).toContain("по 90.02 нет себестоимости");
    const closed = await (await bpSetup())({ groupBy: ["itemGroup"] });
    expect(String(closed.structuredContent["note"])).not.toContain("по 90.02 нет себестоимости");
  });

  it("разрезы УТ в Бухгалтерии — отказ с подсказкой get_sales_breakdown", async () => {
    const call = await bpSetup();
    const r = await call({ groupBy: ["partner"] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("get_sales_breakdown");
  });
});

describe("get_purchases_report — закупки в разрезах (УТ)", () => {
  const S1 = g("5", 1);
  const S2 = g("5", 2);
  const buy = (partner: string, item: string, q: number, sum: number, disc = 0) => ({
    Партнер_Key: partner,
    Организация_Key: g("c", 1),
    АналитикаУчетаНоменклатуры: { Номенклатура_Key: item },
    Склад: W1,
    Склад_Type: "StandardODATA.Catalog_Склады",
    КоличествоTurnover: q,
    СуммаTurnover: sum,
    СуммаБезНДСTurnover: Math.round((sum / 1.2) * 100) / 100,
    СуммаСкидкиTurnover: disc,
  });
  const OCT_BUY = [buy(S1, I1, 5, 600, 10), buy(S1, I2, 1, 100), buy(S2, I1, 2, 300, 5)];
  async function setup() {
    const seen: FakeQuery[] = [];
    const fake = fake1C(
      { READ_ONLY: "true" },
      {
        schema: "ut11",
        data: (q) => {
          seen.push(q);
          if (q.base === "AccumulationRegister_Закупки" && q.fn === "Turnovers")
            return String(q.args["StartPeriod"]).includes("2026-10") ? OCT_BUY : [];
          return undefined;
        },
      },
    );
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const call = async (args: object) => {
      const r = (await client.callTool({
        name: "read.analytics.get_purchases_report",
        arguments: { from: "2026-10-01", to: "2026-10-31", ...args },
      })) as {
        isError?: boolean;
        structuredContent: Record<string, unknown> & { items: Array<Record<string, unknown>> };
        content: { text: string }[];
      };
      return { ...r, text: r.content.map((c) => c.text).join("") };
    };
    return { call, fake, seen };
  }

  it("по поставщикам: сумма, количество и скидка; поставщик — прямое измерение регистра", async () => {
    const { call, fake, seen } = await setup();
    const r = await call({ groupBy: ["partner"] });
    expect(r.isError, r.text).toBeFalsy();
    expect([
      r.structuredContent["amount"],
      r.structuredContent["quantity"],
      r.structuredContent["discount"],
    ]).toEqual([1000, 8, 15]);
    expect(r.structuredContent.items.map((i) => [i["partnerRef"], i["amount"], i["discount"]])).toEqual([
      [S1, 700, 10],
      [S2, 300, 5],
    ]);
    expect(r.structuredContent).not.toHaveProperty("margin");
    expect(seen.find((q) => q.fn === "Turnovers")!.args["Dimensions"]).toBe("Партнер,ХозяйственнаяОперация");
    expect(fake.violations).toEqual([]);
  });

  it("папка товаров и свёртка работают и в закупках", async () => {
    // Синтетический справочник: одна папка в корне, товары закупок в ней не лежат — под отбор не подходит ничего.
    const { call, fake } = await setup();
    const all = await call({ groupBy: ["itemGroup"], itemGroupLevel: 1 });
    expect(all.isError, all.text).toBeFalsy();
    expect(all.structuredContent["amount"]).toBe(1000);
    const folder = await call({ groupBy: ["item"], group: "Synthetic" });
    expect(folder.isError, folder.text).toBeFalsy();
    expect(folder.structuredContent).toMatchObject({ amount: 0, count: 0, itemGroup: { name: "Synthetic" } });
    expect(fake.violations).toEqual([]);
  });

  it("excludePartners — закупки, кроме поставщика; сумма исключённого — в метриках закупок", async () => {
    const { call } = await setup();
    const r = await call({ groupBy: ["item"], excludePartners: [S2] });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent).toMatchObject({ amount: 700, excluded: { amount: 300 } });
    expect(r.structuredContent["excluded"]).not.toHaveProperty("revenue");
  });

  it("sortBy amount и abc; в Бухгалтерии — отказ с подсказкой get_purchases_breakdown", async () => {
    const { call } = await setup();
    const r = await call({ groupBy: ["item"], sortBy: "amount", abc: true });
    expect(r.structuredContent.items.map((i) => [i["itemRef"], i["amount"], i["abcClass"]])).toEqual([
      [I1, 900, "A"],
      [I2, 100, "C"],
    ]);
    const bp = fake1C({ READ_ONLY: "true" }, { schema: "bp30" });
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(bp.ctx).connect(a);
    const c = new Client({ name: "t", version: "1" });
    await c.connect(b);
    const x = (await c.callTool({
      name: "read.analytics.get_purchases_report",
      arguments: { from: "2026-10-01", to: "2026-10-31", groupBy: ["partner"] },
    })) as { isError?: boolean; content: { text: string }[] };
    expect(x.isError).toBe(true);
    expect(x.content[0]!.text).toContain("get_purchases_breakdown");
  });
});

describe("скидки в разрезах продаж (УТ)", () => {
  it("discount — ручная и автоматическая скидка из регистра продаж; sortBy discount", async () => {
    const withDisc = OCT.map((r, i) => ({
      ...r,
      СуммаРучнойСкидкиTurnover: i + 1,
      СуммаАвтоматическойСкидкиTurnover: 1,
    }));
    const fake = fake1C(
      { READ_ONLY: "true" },
      {
        schema: "ut11",
        data: (q) =>
          q.base === "AccumulationRegister_ВыручкаИСебестоимостьПродаж" && q.fn === "Turnovers"
            ? withDisc
            : undefined,
      },
    );
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const c = new Client({ name: "t", version: "1" });
    await c.connect(b);
    const r = (await c.callTool({
      name: "read.analytics.get_sales_report",
      arguments: { from: "2026-10-01", to: "2026-10-31", groupBy: ["department"], sortBy: "discount" },
    })) as { structuredContent: Record<string, unknown> & { items: Array<Record<string, unknown>> } };
    // Скидки: строки 1+1, 2+1, 3+1 → D1 (строки 1, 2) = 5, D2 (строка 3) = 4; итог 9.
    expect(r.structuredContent["discount"]).toBe(9);
    expect(r.structuredContent.items.map((i) => [i["departmentRef"], i["discount"]])).toEqual([
      [D1, 5],
      [D2, 4],
    ]);
  });
});

describe("исключения в отборах", () => {
  const P2 = g("b", 2);
  const W2 = g("f", 2);
  const M2 = g("e", 2);
  const NONE = "00000000-0000-0000-0000-000000000000";
  const ROWS = [
    sale({ dep: D1, item: I1, q: 2, rev: 200.1, cost: 120 }),
    sale({ dep: D1, item: I2, q: 1, rev: 100.2, cost: 70, partner: P2, mgr: M2 }),
    sale({ dep: D2, item: I1, q: 1, rev: 50.3, cost: 40, partner: P2, wh: W2 }),
    // Розница без клиента, менеджера и подразделения.
    sale({ dep: NONE, item: I2, q: 1, rev: 10.4, cost: 5, partner: NONE, mgr: NONE }),
  ];
  type Items = Array<Record<string, unknown>>;
  const cents = (v: unknown) => Math.round(Number(v ?? 0) * 100);

  it.each([
    ["partners", "excludePartners", P2],
    ["warehouses", "excludeWarehouses", W2],
    ["managers", "excludeManagers", M2],
    ["departments", "excludeDepartments", D2],
  ])("%s: исключение = всё минус включение, по итогу и по каждой строке", async (only, except, ref) => {
    const { call, fake } = await tradeSetup("ut11", () => ROWS);
    for (const groupBy of [["item"], ["department", "item"], ["partner"]]) {
      const all = await call({ groupBy });
      const inc = await call({ groupBy, [only]: [ref] });
      const exc = await call({ groupBy, [except]: [`{${ref.toUpperCase()}}`] });
      expect(exc.isError, exc.text).toBeFalsy();
      const key = (r: Record<string, unknown>) => groupBy.map((d) => String(r[`${d}Ref`] ?? "")).join("|");
      const by = (rows: Items) => new Map(rows.map((r) => [key(r), r]));
      for (const m of ["quantity", "revenue", "revenueExVat", "cost", "margin"]) {
        expect(cents(exc.structuredContent[m])).toBe(
          cents(all.structuredContent[m]) - cents(inc.structuredContent[m]),
        );
        expect((exc.structuredContent["excluded"] as Record<string, unknown>)[m]).toBe(
          inc.structuredContent[m],
        );
        for (const [k, r] of by(all.structuredContent.items))
          expect(cents(by(exc.structuredContent.items).get(k)?.[m])).toBe(
            cents(r[m]) - cents(by(inc.structuredContent.items).get(k)?.[m]),
          );
      }
      expect(all.structuredContent).not.toHaveProperty("excluded");
      expect(inc.structuredContent).not.toHaveProperty("excluded");
    }
    expect(fake.violations).toEqual([]);
  });

  it("строка без клиента при исключении остаётся; действует и на прошлый период", async () => {
    const { call } = await tradeSetup("ut11", () => ROWS);
    const r = await call({ groupBy: ["partner"], excludePartners: [P2], compareWith: "previousPeriod" });
    expect(r.structuredContent.items.map((i) => [i["partnerRef"] ?? null, i["revenue"]])).toEqual([
      [P1, 200.1],
      [null, 10.4],
    ]);
    expect(r.structuredContent["compare"]).toMatchObject({
      revenue: 210.5,
      excluded: { revenue: 150.5 },
    });
  });

  it("включение и исключение вместе: подразделение D1, кроме клиента P2; исключённое — внутри отбора", async () => {
    const { call } = await tradeSetup("ut11", () => ROWS);
    const r = await call({ groupBy: ["item"], departments: [D1], excludePartners: [P2] });
    expect(r.structuredContent).toMatchObject({ revenue: 200.1, excluded: { revenue: 100.2 } });
  });

  it("под исключение ничего не попало — сказано: контрагента вместо партнёра иначе не заметить", async () => {
    const { call } = await tradeSetup("ut11", () => ROWS);
    const r = await call({ groupBy: ["item"], excludePartners: [g("b", 77)] });
    expect(r.structuredContent).toMatchObject({ revenue: 361, excluded: { revenue: 0 } });
    expect(String(r.structuredContent["note"])).toContain("не попала ни одна строка");
    const hit = await call({ groupBy: ["item"], excludePartners: [P2] });
    expect(String(hit.structuredContent["note"])).not.toContain("не попала ни одна строка");
  });

  it("одна ссылка и в отборе, и в исключении — отказ с именем отбора", async () => {
    const { call } = await tradeSetup();
    const r = await call({ groupBy: ["item"], partners: [P1, P2], excludePartners: [P2.toUpperCase()] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("в отборе partners, и в исключении");
  });

  it("переполнение: назван отбор, который добавил разрез", async () => {
    const many = Array.from({ length: 1001 }, () => sale({ dep: D1, item: I1, q: 1, rev: 1, cost: 0 }));
    const { call } = await tradeSetup("ut11", () => many, { ODATA_ANALYTICS_MAX_ROWS: "1000" });
    const r = await call({ groupBy: ["department"], excludePartners: [P2] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("отборы и исключения по partner добавили эти разрезы");
    expect((await call({ groupBy: ["department"] })).text).not.toContain("добавили эти разрезы");
  });

  it("Бухгалтерия: подразделения исключаются, клиент — отказ; чужая себестоимость не отнимает маржу", async () => {
    const row = (dep: string, over: object) => ({
      Подразделение_Key: dep,
      ExtDimension1: NG,
      ExtDimension1_Type: "StandardODATA.Catalog_НоменклатурныеГруппы",
      ...over,
    });
    const call = await bpSetup([
      row(D1, { Account_Key: A.r, СуммаTurnoverCr: 1200, СуммаTurnoverDr: 0, КоличествоTurnoverCr: 3 }),
      row(D1, { Account_Key: A.c, СуммаTurnoverDr: 700, СуммаTurnoverCr: 0 }),
      row(D2, { Account_Key: A.r, СуммаTurnoverCr: 100, СуммаTurnoverDr: 0, КоличествоTurnoverCr: 1 }),
      // Себестоимость D2 без номенклатурной группы: в отчёте без D2 она не мешает делить маржу по группам.
      { Подразделение_Key: D2, Account_Key: A.c, СуммаTurnoverDr: 60, СуммаTurnoverCr: 0 },
    ]);
    const r = await call({ groupBy: ["itemGroup"], excludeDepartments: [D2] });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent).toMatchObject({
      revenue: 1200,
      margin: 500,
      excluded: { revenue: 100, cost: 60, margin: 40 },
    });
    // Подчинённые — по «Подразделениям организаций»: D2 подчинено D1.
    const tree = await bpSetup(
      [row(D2, { Account_Key: A.r, СуммаTurnoverCr: 100, СуммаTurnoverDr: 0, КоличествоTurnoverCr: 1 })],
      [
        { Ref_Key: D1, Description: "Цех", Parent_Key: "00000000-0000-0000-0000-000000000000" },
        { Ref_Key: D2, Description: "Участок", Parent_Key: D1 },
      ],
    );
    const deep = await tree({ groupBy: ["itemGroup"], departments: [D1], includeSubdepartments: true });
    expect(deep.structuredContent, deep.text).toMatchObject({ revenue: 100 });
    const p = await call({ groupBy: ["itemGroup"], excludePartners: [P1] });
    expect(p.isError).toBe(true);
    expect(p.text).toContain("для Управления торговлей");
  });
});

describe("папки товаров: отбор с подпапками и свёртка по уровням", () => {
  const F = (n: number) => g("7", n);
  const NONE = "00000000-0000-0000-0000-000000000000";
  // Техника ─ Телефоны ─ Смартфоны (помечена на удаление); Чехлы — корневая; Петля А ↔ Петля Б — цикл в данных.
  const FOLDERS = [
    { Ref_Key: F(1), Description: "Техника", Parent_Key: NONE },
    { Ref_Key: F(2), Description: "Телефоны", Parent_Key: F(1) },
    { Ref_Key: F(3), Description: "Смартфоны", Parent_Key: F(2), DeletionMark: true },
    { Ref_Key: F(4), Description: "Чехлы", Parent_Key: NONE },
    { Ref_Key: F(5), Description: "Петля А", Parent_Key: F(6) },
    { Ref_Key: F(6), Description: "Петля Б", Parent_Key: F(5) },
  ];
  // Товар n лежит в папке PLACE[n]; седьмой — без папки.
  const PLACE = [F(1), F(2), F(3), F(3), F(4), F(5), NONE];
  const ITEMS = PLACE.map((parent, n) => ({
    Ref_Key: g("a", n + 1),
    Description: `Товар ${n + 1}`,
    Parent_Key: parent,
    IsFolder: false,
  }));
  const ROWS = PLACE.map((_, n) =>
    sale({ dep: D1, item: g("a", n + 1), q: 1, rev: 10 ** n / 100, cost: 0.01 }),
  );
  async function setup() {
    const fake = fake1C(
      { READ_ONLY: "true" },
      {
        schema: "ut11",
        data: (q) => {
          if (q.base === "AccumulationRegister_ВыручкаИСебестоимостьПродаж" && q.fn === "Turnovers")
            return ROWS;
          if (q.base !== "Catalog_Номенклатура") return undefined;
          const f = String(q.params.get("$filter"));
          if (f.includes("ТипНоменклатуры")) return [];
          if (f.includes("IsFolder eq true")) return FOLDERS;
          const parents = [...f.matchAll(/Parent_Key eq guid'([^']+)'/g)].map((m) => m[1]);
          return parents.length ? ITEMS.filter((x) => parents.includes(x.Parent_Key)) : ITEMS;
        },
      },
    );
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const call = async (args: object) => {
      const r = (await client.callTool({
        name: "read.analytics.get_sales_report",
        arguments: { from: "2026-10-01", to: "2026-10-31", ...args },
      })) as {
        isError?: boolean;
        structuredContent: Record<string, unknown> & { items: Array<Record<string, unknown>> };
        content: { text: string }[];
      };
      return { ...r, text: r.content.map((c) => c.text).join("") };
    };
    return { call, fake };
  }
  // Выручка товара n — 10^(n-1) копеек: цифры суммы показывают, какие товары в неё вошли.
  const digits = (v: unknown) =>
    Math.round(Number(v) * 100)
      .toString()
      .padStart(7, "0");

  it("group — с подпапками любой глубины, вместе с помеченными; разрез может быть любым", async () => {
    const { call, fake } = await setup();
    const r = await call({ groupBy: ["department"], group: "Техника" });
    expect(r.isError, r.text).toBeFalsy();
    expect(digits(r.structuredContent["revenue"])).toBe("0001111");
    expect(r.structuredContent["itemGroup"]).toEqual({ name: "Техника", ref: F(1), includesSubgroups: true });
    const byPath = await call({ groupBy: ["item"], group: "Техника/Телефоны" });
    expect(digits(byPath.structuredContent["revenue"])).toBe("0001110");
    expect(fake.violations).toEqual([]);
  });

  it("groups — пересекающиеся папки не задваивают итог; group и groups вместе — отказ", async () => {
    const { call } = await setup();
    const r = await call({ groupBy: ["item"], groups: ["Техника", F(3), "Чехлы"] });
    expect(digits(r.structuredContent["revenue"])).toBe("0011111");
    expect(r.structuredContent["itemGroups"]).toMatchObject([
      { name: "Техника", path: "Техника" },
      { name: "Смартфоны", path: "Техника/Телефоны/Смартфоны" },
      { name: "Чехлы" },
    ]);
    const both = await call({ groupBy: ["item"], group: "Чехлы", groups: ["Техника"] });
    expect(both.isError).toBe(true);
  });

  it("itemGroupLevel: корневые, второй уровень, глубже дерева; сумма всегда равна итогу, товар без папки остаётся", async () => {
    const { call } = await setup();
    const plain = await call({ groupBy: ["itemGroup"] });
    const at = async (itemGroupLevel: number) => {
      const r = await call({ groupBy: ["itemGroup"], itemGroupLevel });
      expect(r.isError, r.text).toBeFalsy();
      const sum = r.structuredContent.items.reduce((t, i) => t + Math.round(Number(i["revenue"]) * 100), 0);
      expect(sum).toBe(1111111);
      expect(r.structuredContent["revenue"]).toBe(plain.structuredContent["revenue"]);
      return Object.fromEntries(
        r.structuredContent.items.map((i) => [
          String(i["itemGroupPath"] ?? i["itemGroup"]),
          digits(i["revenue"]),
        ]),
      );
    };
    const one = await at(1);
    expect(one).toMatchObject({ Техника: "0001111", Чехлы: "0010000", null: "1000000" });
    expect(await at(2)).toMatchObject({
      Техника: "0000001",
      "Техника/Телефоны": "0001110",
      Чехлы: "0010000",
    });
    expect(await at(20)).toMatchObject({
      "Техника/Телефоны": "0000010",
      "Техника/Телефоны/Смартфоны": "0001100",
    });
    // Цикл в дереве запрос не вешает, товар не теряется.
    expect(Object.values(one)).toContain("0100000");
    // Без новых параметров пути в ответе нет.
    expect(plain.text).not.toContain("itemGroupPath");
  });

  it("свёртка вместе с отбором и сравнением: prev свёрнут так же", async () => {
    const { call } = await setup();
    const r = await call({
      groupBy: ["itemGroup"],
      group: "Техника",
      itemGroupLevel: 1,
      compareWith: "previousPeriod",
    });
    expect(r.structuredContent.items).toHaveLength(1);
    expect(r.structuredContent.items[0]).toMatchObject({
      itemGroupRef: F(1),
      revenue: 11.11,
      prev: { revenue: 11.11 },
      growth: 0,
    });
  });

  it("itemGroupLevel без itemGroup и папки в Бухгалтерии — отказ с объяснением", async () => {
    const { call } = await setup();
    const r = await call({ groupBy: ["item"], itemGroupLevel: 1 });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("добавьте itemGroup");
    const bp = await bpSetup();
    for (const args of [{ group: "Техника" }, { groups: ["Техника"] }, { itemGroupLevel: 1 }]) {
      const x = await bp({ groupBy: ["itemGroup"], ...args });
      expect(x.isError).toBe(true);
      expect(x.text).toContain("номенклатурная группа");
    }
  });
});

describe("подразделения вместе с подчинёнными", () => {
  const NONE = "00000000-0000-0000-0000-000000000000";
  const Z = (n: number) => g("d", n);
  // Розница 10 ─ Город 11 ─ точки 12 и 13 (помечена); Опт 14 отдельно. Плюс 60 точек под 15 — больше предела входа.
  const TREE = [
    { Ref_Key: Z(10), Description: "Розница", Parent_Key: NONE },
    { Ref_Key: Z(11), Description: "Город", Parent_Key: Z(10) },
    { Ref_Key: Z(12), Description: "Точка 1", Parent_Key: Z(11) },
    { Ref_Key: Z(13), Description: "Точка 2", Parent_Key: Z(11), DeletionMark: true },
    { Ref_Key: Z(14), Description: "Опт", Parent_Key: NONE },
    { Ref_Key: Z(15), Description: "Сеть", Parent_Key: NONE },
    ...Array.from({ length: 60 }, (_, n) => ({
      Ref_Key: Z(100 + n),
      Description: `Точка сети ${n}`,
      Parent_Key: Z(15),
    })),
  ];
  const rows = [
    [10, 1],
    [11, 10],
    [12, 100],
    [13, 1000],
    [14, 10000],
    ...Array.from({ length: 60 }, (_, n) => [100 + n, 100000]),
  ].map(([d, rev]) => sale({ dep: Z(d!), item: I1, q: 1, rev: rev!, cost: 1 }));
  async function setup(hidden: string[] = []) {
    const fake = fake1C(
      { READ_ONLY: "true" },
      {
        schema: "ut11",
        hidden,
        data: (q) =>
          q.fn === "Turnovers"
            ? rows
            : q.base === "Catalog_СтруктураПредприятия" && !q.params.get("$filter")
              ? TREE
              : undefined,
      },
    );
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const call = async (args: object) => {
      const r = (await client.callTool({
        name: "read.analytics.get_sales_report",
        arguments: { from: "2026-10-01", to: "2026-10-31", groupBy: ["department"], ...args },
      })) as { isError?: boolean; structuredContent: Record<string, unknown>; content: { text: string }[] };
      return { ...r, text: r.content.map((c) => c.text).join("") };
    };
    return { call, fake };
  }
  const deep = { includeSubdepartments: true };

  it("папка = она сама и все подчинённые, в том числе помеченные; без признака — только она", async () => {
    const { call, fake } = await setup();
    const r = await call({ departments: [`{${Z(10).toUpperCase()}}`], ...deep });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent["revenue"]).toBe(1111);
    expect(String(r.structuredContent["note"])).toContain("в отборе 4 (из них помечены на удаление 1)");
    expect((await call({ departments: [Z(10)] })).structuredContent["revenue"]).toBe(1);
    expect(fake.violations).toEqual([]);
  });

  it("папка, кроме одной точки; исключение ветки; предел 50 — на вход, а не на раскрытый список", async () => {
    const { call } = await setup();
    const but = await call({ departments: [Z(10)], excludeDepartments: [Z(12)], ...deep });
    expect(but.structuredContent).toMatchObject({ revenue: 1011, excluded: { revenue: 100 } });
    const branch = await call({ departments: [Z(10)], excludeDepartments: [Z(11)], ...deep });
    expect(branch.structuredContent).toMatchObject({ revenue: 1, excluded: { revenue: 1110 } });
    const net = await call({ departments: [Z(15)], ...deep });
    expect(net.structuredContent).toMatchObject({ revenue: 6000000, count: 60 });
  });

  it("чужая ссылка, признак без отбора, неопубликованный справочник — отказ с причиной", async () => {
    const { call } = await setup();
    const alien = await call({ departments: [Z(999)], ...deep });
    expect(alien.isError).toBe(true);
    expect(alien.text).toContain("не найдено в справочнике");
    const bare = await call(deep);
    expect(bare.isError).toBe(true);
    expect(bare.text).toContain("укажите подразделение");
    const closed = await (
      await setup(["Catalog_СтруктураПредприятия"])
    ).call({ departments: [Z(10)], ...deep });
    expect(closed.isError).toBe(true);
    expect(closed.text).toContain("не опубликован");
  });
});

// ─── Сценарий «Разбор продаж за месяц» (sales_review) ───

describe("сценарий sales_review: его вызовы работают в обеих конфигурациях", () => {
  const prompt = PROMPTS.find((p) => p.name === "sales_review")!;
  const month = { from: "2026-10-01", to: "2026-10-31" };
  const common = [
    { groupBy: ["organization"], compareWith: "previousYear" },
    { groupBy: ["organization"], compareWith: "previousPeriod" },
  ];
  const trade = [
    ...common,
    { groupBy: ["warehouse"], compareWith: "previousPeriod", sortBy: "revenue", limit: 10 },
    { groupBy: ["manager"], compareWith: "previousPeriod", sortBy: "revenue", limit: 10 },
    { groupBy: ["item"], sortBy: "margin", abc: true, limit: 10 },
  ];
  const accounting = [
    ...common,
    { groupBy: ["itemGroup"], compareWith: "previousPeriod", sortBy: "revenue", limit: 10 },
    { groupBy: ["item"], sortBy: "revenue", abc: true, limit: 10 },
  ];

  it("текст называет ровно эти разрезы и сортировки", () => {
    for (const s of [
      'groupBy=["organization"]',
      'groupBy=["warehouse"]',
      'groupBy=["manager"]',
      'groupBy=["itemGroup"]',
      'groupBy=["item"], sortBy="margin"',
      'groupBy=["item"], sortBy="revenue"',
      'compareWith="previousYear"',
      'compareWith="previousPeriod"',
      'sortBy="revenue", limit=10',
      "abc=true, limit=10",
      "compare.from",
      "по 90.02 нет себестоимости",
    ])
      expect(prompt.text).toContain(s);
  });

  it("Управление торговлей: все вызовы без отказа, маржа есть", async () => {
    const { call } = await tradeSetup();
    for (const args of trade) {
      const r = await call({ ...month, ...args });
      expect(r.isError, `${JSON.stringify(args)}: ${r.text}`).toBeFalsy();
      expect(r.structuredContent["configuration"]).toBe("trade");
      expect(r.structuredContent).toHaveProperty("margin");
    }
  });

  it("Бухгалтерия: все вызовы без отказа (маржа по номенклатуре не запрашивается)", async () => {
    const call = await bpSetup();
    for (const args of accounting) {
      const r = await call({ ...month, ...args });
      expect(r.isError, `${JSON.stringify(args)}: ${r.text}`).toBeFalsy();
      expect(r.structuredContent["configuration"]).toBe("accounting");
    }
  });
});
