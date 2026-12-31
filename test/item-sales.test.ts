import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { aggregateSales, turnoversPath } from "../src/odata/item-sales.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Продажи УТ по регистру «Выручка и себестоимость продаж» на синтетическом корпусе. Метрика приёмки: нетто, продано и
 * возвраты совпадают с ручным расчётом до штуки, исключённый склад не попадает в итог. Данные выдуманы, схема —
 * снимок УТ 11.5.
 */

beforeEach(() => {
  // Окно отчётов о рознице кончается не позже «сегодня»: тесты не зависят от дня запуска.
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(new Date("2026-11-15T12:00:00"));
});

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

const uuid = (kind: string, i: number) => `${kind}0000000-0000-4000-8000-${String(i).padStart(12, "0")}`;
const G = (i: number) => uuid("d", i);
const I = (i: number) => uuid("a", i);
const W = (i: number) => uuid("b", i);
const C = (i: number) => uuid("c", i);
const EMPTY = "00000000-0000-0000-0000-000000000000";

const GROUPS = [
  { Ref_Key: G(1), Description: "Телефоны", Parent_Key: EMPTY },
  { Ref_Key: G(2), Description: "Смартфоны", Parent_Key: G(1) },
  { Ref_Key: G(3), Description: "01. Apple", Parent_Key: G(2) },
  { Ref_Key: G(4), Description: "Аксессуары", Parent_Key: EMPTY },
  { Ref_Key: G(5), Description: "01. Apple", Parent_Key: G(4) },
  { Ref_Key: G(9), Description: "Старые модели", Parent_Key: G(3) },
].map((g) => ({ ...g, IsFolder: true }));

const ITEMS = [
  { Ref_Key: I(1), Description: "Смартфон Тест 11", Артикул: "T11", Parent_Key: G(3) },
  { Ref_Key: I(2), Description: "Смартфон Тест 12", Артикул: "T12", Parent_Key: G(3) },
  { Ref_Key: I(3), Description: "Чехол Тест", Артикул: "CASE", Parent_Key: G(5) },
  { Ref_Key: I(4), Description: "Настройка телефона", Артикул: "SRV", Parent_Key: G(4) },
  { Ref_Key: I(5), Description: "Смартфон Тест 8", Артикул: "T8", Parent_Key: G(9) },
].map((i) => ({ ...i, IsFolder: false }));

const WAREHOUSES = [
  { Ref_Key: W(1), Description: "Магазин 1_основной", ТипСклада: "РозничныйМагазин", IsFolder: false },
  { Ref_Key: W(2), Description: "Магазин 1_подменный фонд", ТипСклада: "РозничныйМагазин", IsFolder: false },
  { Ref_Key: W(4), Description: "Офис основной", ТипСклада: "ОптовыйСклад", IsFolder: false },
];

const WH_TYPE = "StandardODATA.Catalog_Склады";
const sale = (item: string, wh: string | null, operation: string, quantity: number, ch = EMPTY) => ({
  АналитикаУчетаНоменклатуры_Key: uuid("e", Math.abs(quantity * 1000) + item.charCodeAt(30)),
  АналитикаУчетаНоменклатуры: { Номенклатура_Key: item, Характеристика_Key: ch },
  Склад: wh ?? "",
  Склад_Type: wh ? WH_TYPE : "StandardODATA.Undefined",
  ХозяйственнаяОперация: operation,
  КоличествоTurnover: quantity,
  // Цена 100,10 за штуку с НДС 20 %: возврат уменьшает выручку так же, как количество.
  СуммаВыручкиTurnover: Math.round(quantity * 100.1 * 100) / 100,
  СуммаВыручкиБезНДСTurnover: Math.round((quantity * 100.1 * 100) / 1.2) / 100,
});

// Ручной расчёт рядом с данными.
const SALES = [
  sale(I(1), W(1), "РеализацияВРозницу", 5),
  sale(I(1), W(2), "РеализацияВРозницу", 2), // подменный фонд
  sale(I(1), W(1), "ВозвратТоваровОтКлиентаПрошлыхПериодов", -1),
  sale(I(1), W(4), "РеализацияКлиенту", 3),
  sale(I(1), W(4), "СторноРеализации", -1),
  sale(I(2), W(1), "РеализацияВРозницу", 4, C(1)),
  sale(I(2), W(1), "РеализацияВРозницу", 1, C(2)),
  sale(I(3), W(1), "РеализацияКомиссионногоТовара", 2),
  sale(I(4), null, "РеализацияКлиенту", 1), // услуга без склада
  sale(I(5), W(1), "РеализацияВРозницу", 1),
  sale(I(5), W(1), "ВозвратТоваровОтКлиентаПрошлыхПериодов", -1), // нетто 0, но движение было
];
// Продано 5+2+3+4+1+2+1+1 = 19; возвращено 1+1+1 = 3; нетто 16.

const REPORTS = [
  { Ref_Key: uuid("f", 1), Склад_Key: W(1), Date: "2026-10-29T22:10:00" },
  { Ref_Key: uuid("f", 2), Склад_Key: W(1), Date: "2026-10-30T23:59:59" },
];

const guidsIn = (text: string) =>
  [...text.matchAll(/guid'([0-9a-f-]{36})'/gi)].map((m) => m[1]!.toLowerCase());

function data(seen: FakeQuery[], reports = REPORTS, sales = SALES) {
  return (q: FakeQuery) => {
    seen.push(q);
    const filter = q.params.get("$filter") ?? "";
    if (q.fn === "Turnovers") {
      const condition = q.args["Condition"];
      if (!condition) return sales;
      const allowed = new Set(guidsIn(condition));
      return sales.filter((r) => allowed.has(String(r.Склад).toLowerCase()));
    }
    if (q.base === "Catalog_Организации") return ORGS;
    if (q.base === "Catalog_Контрагенты") {
      const inns = [...filter.matchAll(/ИНН eq '([^']+)'/g)].map((m) => m[1]);
      return BUYERS.filter((c) => inns.includes(c.ИНН));
    }
    if (q.base === "Document_ОтчетОРозничныхПродажах") {
      const wh = guidsIn(filter);
      const ge = /Date ge datetime'([^']+)'/.exec(filter)?.[1] ?? "";
      const le = /Date le datetime'([^']+)'/.exec(filter)?.[1] ?? "9999";
      return reports
        .filter((r) => (!wh.length || wh.includes(r.Склад_Key)) && r.Date >= ge && r.Date <= le)
        .sort((a, b) => b.Date.localeCompare(a.Date));
    }
    if (q.base === "Catalog_Склады") {
      const refs = new Set(guidsIn(filter));
      return WAREHOUSES.filter((w) => refs.has(w.Ref_Key.toLowerCase()));
    }
    if (q.base === "Catalog_Номенклатура") {
      if (filter.includes("IsFolder eq true")) return GROUPS;
      // Услуги справочника: «Настройка телефона».
      if (filter.includes("ТипНоменклатуры")) return ITEMS.filter((i) => i.Ref_Key === I(4));
      const refs = new Set(guidsIn(filter));
      if (filter.includes("Parent_Key eq")) return ITEMS.filter((i) => refs.has(i.Parent_Key.toLowerCase()));
      if (filter.includes("Ref_Key eq"))
        return [...ITEMS, ...GROUPS].filter((i) => refs.has(i.Ref_Key.toLowerCase()));
      if (filter.includes("IsFolder eq false")) return ITEMS;
    }
    return undefined;
  };
}

interface SalesItem {
  ref: string;
  characteristicRef?: string;
  warehouseRef?: string;
  quantity: number;
  sold: number;
  returns: number;
}
interface Sales {
  totalQuantity: number;
  sold: number;
  returns: number;
  count: number;
  items: SalesItem[];
  byOperation?: { operation: string; quantity: number; sold: number; returns: number }[];
  byWarehouse?: { warehouse: string | null; warehouseRef?: string; quantity: number; positions: number }[];
  retailReports?: {
    warehouses: number;
    latest: string | null;
    completeThrough: string | null;
    unknown?: number;
  };
  warehouseFilter?: { ref: string; type?: string }[];
  note?: string;
  nextOffset?: number;
}

async function setup(
  schema: FakeSchema = "ut11",
  {
    reports = REPORTS,
    sales = SALES,
    env = {},
  }: { reports?: typeof REPORTS; sales?: typeof SALES; env?: Record<string, string> } = {},
) {
  const seen: FakeQuery[] = [];
  const fake = fake1C({ READ_ONLY: "true", ...env }, { schema, data: data(seen, reports, sales) });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await createServer(fake.ctx).connect(a);
  const client = new Client({ name: "t", version: "1" });
  await client.connect(b);
  const call = async (args: object = {}) => {
    const r = (await client.callTool({
      name: "read.analytics.get_sales_register",
      arguments: { from: "2026-10-01", to: "2026-10-31", ...args },
    })) as { isError?: boolean; structuredContent: Sales; content: { text: string }[] };
    return { ...r, text: r.content.map((c) => c.text).join("") };
  };
  return { call, fake, seen };
}

describe("get_sales_register: итоги совпадают с ручным расчётом", () => {
  it("все склады: нетто, продано и возвраты; возвраты и сторно вычитаются", async () => {
    const { call, fake } = await setup();
    const r = await call();
    expect(r.isError, r.text).toBeFalsy();
    const s = r.structuredContent;
    expect([s.totalQuantity, s.sold, s.returns]).toEqual([16, 19, 3]);
    // Выручка нетто: 16 штук × 100,10 = 1601,60; без НДС — сумма строк, каждая округлена до копейки.
    const sx = s as Sales & { revenue: number; revenueExVat: number };
    expect(sx.revenue).toBe(1601.6);
    expect(sx.revenueExVat).toBe(
      SALES.reduce((t, r) => t + Math.round(r.СуммаВыручкиБезНДСTurnover * 100), 0) / 100,
    );
    const i1 = s.items.find((i) => i.ref === I(1))!;
    // 5 + 2 − 1 + 3 − 1.
    expect([i1.quantity, i1.sold, i1.returns]).toEqual([8, 10, 2]);
    // Характеристики — раздельно; нулевое нетто с движением показано.
    expect(s.items.filter((i) => i.ref === I(2)).map((i) => [i.characteristicRef, i.quantity])).toEqual([
      [C(1), 4],
      [C(2), 1],
    ]);
    expect(s.items.find((i) => i.ref === I(5))).toMatchObject({ quantity: 0, sold: 1, returns: 1 });
    expect(s.byOperation).toEqual([
      expect.objectContaining({
        operation: "РеализацияВРозницу",
        quantity: 13,
        sold: 13,
        returns: 0,
        revenue: 1301.3,
      }),
      expect.objectContaining({
        operation: "РеализацияКлиенту",
        quantity: 4,
        sold: 4,
        returns: 0,
        revenue: 400.4,
      }),
      expect.objectContaining({
        operation: "РеализацияКомиссионногоТовара",
        quantity: 2,
        sold: 2,
        returns: 0,
        revenue: 200.2,
      }),
      expect.objectContaining({
        operation: "СторноРеализации",
        quantity: -1,
        sold: 0,
        returns: 1,
        revenue: -100.1,
      }),
      expect.objectContaining({
        operation: "ВозвратТоваровОтКлиентаПрошлыхПериодов",
        quantity: -2,
        sold: 0,
        returns: 2,
        revenue: -200.2,
      }),
    ]);
    expect(fake.violations).toEqual([]);
  });

  it("период целиком: начало в 00:00:00, конец — сам день в 23:59:59, а не полночь следующего", async () => {
    const { call, seen } = await setup();
    await call({ from: "2026-10-01", to: "2026-10-31" });
    const q = seen.find((x) => x.fn === "Turnovers" && x.params.has("$expand"))!;
    expect(q.args["StartPeriod"]).toBe("datetime'2026-10-01T00:00:00'");
    expect(q.args["EndPeriod"]).toBe("datetime'2026-10-31T23:59:59'");
    expect(turnoversPath("R", "2026-12-31", "2026-12-31")).toContain(
      "EndPeriod=datetime'2026-12-31T23:59:59'",
    );
  });

  it("набор складов: исключённый склад и продажи без склада не попадают в итог, отбор — в 1С через cast", async () => {
    const { call, seen, fake } = await setup();
    const s = (await call({ warehouses: [W(1), W(4)], groupBy: "warehouse" })).structuredContent;
    // Основной: I1 5−1, I2 4+1, I3 2, I5 1−1 = 11; офис: 3−1 = 2. Подменный фонд (2) и услуга без склада (1) — нет.
    expect([s.totalQuantity, s.sold, s.returns]).toEqual([13, 16, 3]);
    expect(s.byWarehouse).toEqual([
      expect.objectContaining({ warehouseRef: W(1), quantity: 11, positions: 5 }),
      expect.objectContaining({ warehouseRef: W(4), quantity: 2, positions: 1 }),
    ]);
    expect(s.warehouseFilter?.map((w) => w.type)).toEqual(["РозничныйМагазин", "ОптовыйСклад"]);
    const condition = seen.find((x) => x.fn === "Turnovers" && x.params.has("$expand"))!.args["Condition"]!;
    expect(condition).toContain(`Склад eq cast(guid'${W(1)}', 'Catalog_Склады')`);
    expect(condition).not.toContain(W(2));
    expect(fake.violations).toEqual([]);
  });

  it("без отбора складов продажа без склада входит в итог и видна как warehouse: null", async () => {
    const { call } = await setup();
    const s = (await call({ groupBy: "warehouse" })).structuredContent;
    expect(s.byWarehouse?.find((w) => w.warehouse === null)?.quantity).toBe(1);
    expect(s.note).toContain("без склада");
  });

  it("группа по пути с подгруппами и итоги по операциям только по ней", async () => {
    const { call } = await setup();
    const s = (await call({ group: "Телефоны/Смартфоны/01. Apple" })).structuredContent;
    // I1 8, I2 5, I5 0 (подгруппа «Старые модели»); чехол и услуга не входят.
    expect([s.totalQuantity, s.sold, s.returns]).toEqual([13, 16, 3]);
    expect(s.byOperation?.find((o) => o.operation === "РеализацияКомиссионногоТовара")).toBeUndefined();
  });

  it("одноимённые группы — отказ со списком путей", async () => {
    const { call } = await setup();
    const r = await call({ group: "01. Apple" });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Телефоны/Смартфоны/01. Apple");
    expect(r.text).toContain("Аксессуары/01. Apple");
  });

  it("отчёты о рознице: только факты — число складов, самый свежий отчёт, дата полной розницы", async () => {
    const { call } = await setup();
    const s = (await call()).structuredContent;
    // Розница — на W(1) и W(2); отчёт есть только у W(1), последний 30.10; у W(2) отчётов нет — полной даты нет.
    expect(s.retailReports).toEqual({
      warehouses: 2,
      latest: "2026-10-30",
      completeThrough: null,
    });
  });

  it("период по сегодня и в будущем: склады, отчитавшиеся вчера, не отстают; лишних запросов нет (ревью)", async () => {
    // «Сегодня» — 15.11; оба склада отчитались по 14.11, сегодняшняя смена ещё не закрыта.
    const reports = [W(1), W(2)].map((w, i) => ({
      Ref_Key: uuid("f", 60 + i),
      Склад_Key: w,
      Date: "2026-11-14T22:00:00",
    }));
    const { call, seen } = await setup("ut11", { reports });
    for (const to of ["2026-11-15", "2026-11-30"]) {
      const before = seen.filter((q) => q.base === "Document_ОтчетОРозничныхПродажах").length;
      const s = (await call({ from: "2026-11-01", to })).structuredContent;
      expect(s.retailReports, to).toEqual({
        warehouses: 2,
        latest: "2026-11-14",
        completeThrough: "2026-11-14",
      });
      // Одно окно на неделю, без поиска по одному складу.
      expect(seen.filter((q) => q.base === "Document_ОтчетОРозничныхПродажах").length - before).toBe(1);
    }
  });

  it("все склады отчитались по конец периода — completeThrough = to, список отстающих пуст", async () => {
    const reports = [W(1), W(2)].map((w, i) => ({
      Ref_Key: uuid("f", 50 + i),
      Склад_Key: w,
      Date: "2026-10-31T22:00:00",
    }));
    const { call } = await setup("ut11", { reports });
    expect((await call()).structuredContent.retailReports).toEqual({
      warehouses: 2,
      latest: "2026-10-31",
      completeThrough: "2026-10-31",
    });
  });

  it("отчётов за год больше лимита строк — продажи всё равно считаются (ревью: вызов падал целиком)", async () => {
    // 400 отчётов за год по W(1), лимит строк 100: читается только последняя неделя и один запрос на отставший склад.
    // Отчёты за 2025 год, период в прошлом: окно — последняя неделя декабря, где отчётов нет.
    const reports = Array.from({ length: 400 }, (_, i) => {
      const d = new Date(Date.UTC(2025, 0, 1) + i * 19 * 3600_000).toISOString().slice(0, 19);
      return { Ref_Key: uuid("f", 1000 + i), Склад_Key: W(1), Date: d };
    });
    const { call } = await setup("ut11", { reports, env: { ODATA_ANALYTICS_MAX_ROWS: "100" } });
    const r = await call({ from: "2025-01-01", to: "2025-12-31" });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent.totalQuantity).toBe(16);
    const last = reports
      .map((x) => x.Date.slice(0, 10))
      .sort()
      .at(-1);
    expect(r.structuredContent.retailReports?.latest).toBe(last);
  });

  it("отчётов даже за неделю больше лимита — продажи с примечанием, а не отказ", async () => {
    const reports = Array.from({ length: 150 }, (_, i) => ({
      Ref_Key: uuid("f", 3000 + i),
      Склад_Key: W(1),
      Date: "2026-10-30T10:00:00",
    }));
    const { call } = await setup("ut11", { reports, env: { ODATA_ANALYTICS_MAX_ROWS: "100" } });
    const r = await call();
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent.totalQuantity).toBe(16);
    expect(r.structuredContent.retailReports).toMatchObject({ completeThrough: null, unknown: 2 });
    expect(r.structuredContent.note).toContain("узнать не удалось");
  });

  it("неизвестный склад, перевёрнутый период — отказ", async () => {
    const { call } = await setup();
    const unknown = await call({ warehouses: [W(77)] });
    expect(unknown.isError).toBe(true);
    expect(unknown.text).toContain(W(77));
    const swapped = await call({ from: "2026-10-31", to: "2026-10-01" });
    expect(swapped.isError).toBe(true);
    expect(swapped.text).toContain("позже конца");
  });
});

describe("get_sales_register: поле returned занято обёрткой страниц", () => {
  it("на короткой странице возвраты не затираются числом строк (на живой базе было 1 вместо 66)", async () => {
    const { call } = await setup();
    const s = (await call({ limit: 1 })).structuredContent as Sales & { returned?: number };
    expect([s.totalQuantity, s.sold, s.returns]).toEqual([16, 19, 3]);
    // Обёртка пишет в returned число строк этого ответа — поле не наше.
    expect(s.returned).toBe(1);
    expect(s.items).toHaveLength(1);
  });
});

// Покупатели: клиент и контрагент с ИНН своей организации (в УТ это обычная продажа клиенту).
const ORGS = [
  { Ref_Key: uuid("9", 1), ИНН: "7700000099" },
  { Ref_Key: uuid("9", 2), ИНН: "" }, // организация без ИНН — так не узнаётся
];
const BUYERS = [
  { Ref_Key: uuid("8", 1), Description: "Клиент", ИНН: "7711111111" },
  { Ref_Key: uuid("8", 2), Description: "Своя организация как контрагент", ИНН: "7700000099" },
];
const withBuyer = (row: ReturnType<typeof sale>, buyer: string) => ({
  ...row,
  АналитикаУчетаПоПартнерам_Key: uuid("7", buyer === BUYERS[0]!.Ref_Key ? 1 : 2),
  АналитикаУчетаПоПартнерам: { Контрагент: buyer, Контрагент_Type: "StandardODATA.Catalog_Контрагенты" },
});
const INTERCOMPANY = [
  withBuyer(sale(I(1), W(4), "РеализацияКлиенту", 5), BUYERS[0]!.Ref_Key), // клиенту
  withBuyer(sale(I(1), W(4), "РеализацияКлиенту", 3), BUYERS[1]!.Ref_Key), // своей организации
  withBuyer(sale(I(2), W(4), "ВозвратТоваровОтКлиентаПрошлыхПериодов", -1), BUYERS[0]!.Ref_Key), // возврат клиента
];

describe("get_sales_register: без продаж своим организациям", () => {
  it("флаг выключен — как раньше; включён — продажа своей организации исключена и названа", async () => {
    const { call, seen } = await setup("ut11", { sales: INTERCOMPANY as never });
    const base = (await call()).structuredContent as Sales & {
      revenue: number;
      excludedOwnOrganizations?: unknown;
    };
    // 5 + 3 − 1 = 7.
    expect([base.totalQuantity, base.sold, base.returns]).toEqual([7, 8, 1]);
    expect(base.excludedOwnOrganizations).toBeUndefined();
    // Без флага покупатель не запрашивается: лишнее измерение — лишние строки.
    expect(seen.find((q) => q.fn === "Turnovers" && q.params.has("$expand"))!.params.get("$expand")).toBe(
      "АналитикаУчетаНоменклатуры",
    );

    const s = (await call({ excludeOwnOrganizations: true })).structuredContent as Sales & {
      revenue: number;
      excludedOwnOrganizations: {
        quantity: number;
        revenue: number;
        revenueExVat: number;
        counterparties: { ref: string; inn: string }[];
        organizationsWithoutInn?: number;
      };
    };
    // Остаётся 5 − 1 = 4; исключено 3 штуки и 300,30 выручки.
    expect([s.totalQuantity, s.sold, s.returns]).toEqual([4, 5, 1]);
    expect(s.excludedOwnOrganizations).toMatchObject({
      quantity: 3,
      revenue: 300.3,
      counterparties: [{ ref: BUYERS[1]!.Ref_Key, inn: "7700000099" }],
      organizationsWithoutInn: 1,
    });
    expect(s.revenue + s.excludedOwnOrganizations.revenue).toBeCloseTo(base.revenue, 2);
    // Проверка себестоимости — без тех же покупателей: у строк её нет, и сумма меньше ровно на исключённое.
    const uncosted = async (excludeOwnOrganizations: boolean) =>
      (
        (await call({ from: "2026-10-31", excludeOwnOrganizations })).structuredContent as Sales & {
          uncostedSales: { revenue: number };
        }
      ).uncostedSales.revenue;
    expect((await uncosted(false)) - (await uncosted(true))).toBeCloseTo(300.3, 2);
    const ex = s.excludedOwnOrganizations;
    expect((s as unknown as { revenueExVat: number }).revenueExVat + ex.revenueExVat).toBeCloseTo(
      (base as unknown as { revenueExVat: number }).revenueExVat,
      2,
    );
  });
});

describe("get_sales_register: без справочников своих не узнать", () => {
  it.each(["Catalog_Контрагенты", "Catalog_Организации"])(
    "%s не опубликован — отказ, а не тихий прежний итог (ревью)",
    async (missing) => {
      const { call, fake } = await setup("ut11", { sales: INTERCOMPANY as never });
      const available = await fake.conn.available();
      vi.spyOn(fake.conn, "available").mockResolvedValue(
        new Set([...available].filter((s) => s !== missing)),
      );
      const r = await call({ excludeOwnOrganizations: true });
      expect(r.isError, r.text).toBe(true);
      expect(r.text).toContain(missing === "Catalog_Контрагенты" ? "Контрагенты" : "Организации");
    },
  );
});

describe("get_sales_register: каждый параметр меняет результат", () => {
  it("warehouses, group, query, groupBy, период", async () => {
    const { call } = await setup();
    const sig = (s: Sales) =>
      JSON.stringify([s.totalQuantity, s.count, s.items.map((i) => [i.ref, i.warehouseRef])]);
    const base = sig((await call()).structuredContent);
    for (const args of [
      { warehouses: [W(4)] },
      { group: "Аксессуары" },
      { query: "t12" },
      { groupBy: "warehouse" },
    ]) {
      expect(sig((await call(args)).structuredContent), JSON.stringify(args)).not.toBe(base);
    }
  });
});

describe("get_sales_register: страницы", () => {
  it("offset даёт все позиции ровно по разу, итоги — по всему отбору", async () => {
    const { call } = await setup();
    const seen: string[] = [];
    let offset = 0;
    for (let guard = 0; guard < 10; guard++) {
      const s = (await call({ limit: 2, offset })).structuredContent;
      expect(s.totalQuantity).toBe(16);
      seen.push(...s.items.map((i) => `${i.ref}|${i.characteristicRef ?? ""}`));
      if (s.nextOffset === undefined) break;
      offset = s.nextOffset;
    }
    expect(new Set(seen).size).toBe(seen.length);
    expect(seen).toHaveLength(6);
  });
});

describe("get_sales_register: неопубликованный регистр", () => {
  it("в Бухгалтерии — понятный отказ с именем регистра", async () => {
    const { call } = await setup("bp30");
    const r = await call();
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Выручка и себестоимость продаж");
  });
});

describe("aggregateSales", () => {
  it("строка с нулём продаж и возвратов не показывается, дробные количества без хвостов float", () => {
    const lines = aggregateSales(
      [
        {
          itemRef: I(1),
          operation: "x",
          quantity: 0.1,
          revenueCents: 10,
          revenueExVatCents: 8,
          costCents: 0,
          costExVatCents: 0,
        },
        {
          itemRef: I(1),
          operation: "x",
          quantity: 0.2,
          revenueCents: 20,
          revenueExVatCents: 17,
          costCents: 0,
          costExVatCents: 0,
        },
        {
          itemRef: I(2),
          operation: "x",
          quantity: 0,
          revenueCents: 0,
          revenueExVatCents: 0,
          costCents: 0,
          costExVatCents: 0,
        },
      ],
      false,
    );
    expect(lines).toEqual([
      {
        itemRef: I(1),
        quantity: 0.3,
        sold: 0.3,
        returns: 0,
        revenue: 0.3,
        revenueExVat: 0.25,
        cost: 0,
        costExVat: 0,
      },
    ]);
  });
});

describe("1.1: продажи по менеджерам (managers, byManager)", () => {
  const M1 = uuid("e", 1);
  const M2 = uuid("e", 2);
  // Менеджер — измерение регистра: продажи I(1) — у M1, I(2) — у M2, остальное без менеджера.
  const withManagers = SALES.map((r) => ({
    ...r,
    Менеджер_Key:
      r.АналитикаУчетаНоменклатуры.Номенклатура_Key === I(1)
        ? M1
        : r.АналитикаУчетаНоменклатуры.Номенклатура_Key === I(2)
          ? M2
          : "00000000-0000-0000-0000-000000000000",
  }));
  const sum = (f: (r: (typeof withManagers)[number]) => boolean) =>
    withManagers.filter(f).reduce((t, r) => t + Math.round(r.СуммаВыручкиTurnover * 100), 0) / 100;

  it("byManager: штуки и выручка каждого менеджера, без менеджера — отдельно; итог тот же", async () => {
    const { call, seen } = await setup("ut11", { sales: withManagers as typeof SALES });
    const r = await call({ byManager: true });
    expect(r.isError, r.text).toBeFalsy();
    const s = r.structuredContent as Sales & {
      byManager: { managerRef?: string; quantity: number; revenue: number }[];
      revenue: number;
    };
    const by = Object.fromEntries(s.byManager.map((m) => [m.managerRef ?? "-", [m.quantity, m.revenue]]));
    expect(by[M1]).toEqual([8, sum((x) => x.Менеджер_Key === M1)]);
    expect(by[M2]).toEqual([5, sum((x) => x.Менеджер_Key === M2)]);
    expect(by["-"]![0]).toBe(3);
    expect(s.byManager.reduce((t, m) => t + m.revenue, 0)).toBeCloseTo(s.revenue, 2);
    expect(
      seen.find((q) => q.fn === "Turnovers" && q.params.has("$expand"))!.params.get("$select"),
    ).toContain("Менеджер_Key");
  });

  it("managers: только продажи этих менеджеров; без параметров менеджер из регистра не читается", async () => {
    const { call, seen } = await setup("ut11", { sales: withManagers as typeof SALES });
    const r = await call({ managers: [M2.toUpperCase()] });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent.items.map((i) => i.ref)).toEqual([I(2), I(2)]);
    expect(r.structuredContent.totalQuantity).toBe(5);
    const plain = await setup("ut11", { sales: withManagers as typeof SALES });
    await plain.call();
    expect(
      plain.seen.find((q) => q.fn === "Turnovers" && q.params.has("$expand"))!.params.get("$select"),
    ).not.toContain("Менеджер_Key");
    void seen;
  });
});

describe("1.1: продажи по подразделениям (departments, byDepartment)", () => {
  const D1 = uuid("d", 91);
  const D2 = uuid("d", 92);
  const withDeps = SALES.map((r, i) => ({ ...r, Подразделение_Key: i % 2 ? D2 : D1 }));
  it("byDepartment сходится с итогом; departments — только продажи подразделения; без них поле не читается", async () => {
    const { call, seen } = await setup("ut11", { sales: withDeps as typeof SALES });
    const r = await call({ byDepartment: true });
    expect(r.isError, r.text).toBeFalsy();
    const s = r.structuredContent as Sales & {
      byDepartment: { departmentRef?: string; quantity: number; revenue: number }[];
      revenue: number;
    };
    const q = (d: string) =>
      withDeps.filter((x) => x.Подразделение_Key === d).reduce((t, x) => t + x.КоличествоTurnover, 0);
    const by = Object.fromEntries(s.byDepartment.map((d) => [d.departmentRef, d.quantity]));
    expect(by).toEqual({ [D1]: q(D1), [D2]: q(D2) });
    expect(s.byDepartment.reduce((t, d) => t + d.revenue, 0)).toBeCloseTo(s.revenue, 2);
    expect(
      seen.find((x) => x.fn === "Turnovers" && x.params.has("$expand"))!.params.get("$select"),
    ).toContain("Подразделение_Key");
    const only = await call({ departments: [D2] });
    expect(only.structuredContent.totalQuantity).toBe(q(D2));
    const plain = await setup("ut11", { sales: withDeps as typeof SALES });
    await plain.call();
    expect(
      plain.seen.find((x) => x.fn === "Turnovers" && x.params.has("$expand"))!.params.get("$select"),
    ).not.toContain("Подразделение_Key");
  });
});

describe("1.1: маржа — себестоимость и валовая прибыль из регистра продаж", () => {
  // Себестоимость строки: 60 за штуку с НДС, 50 без НДС, плюс 1 доп. расходов (без НДС — тоже 1).
  const withCost = SALES.map((r) => ({
    ...r,
    СтоимостьTurnover: r.КоличествоTurnover * 60,
    СтоимостьБезНДСTurnover: r.КоличествоTurnover * 50,
    ДопРасходыTurnover: r.КоличествоTurnover,
    ДопРасходыБезНДСTurnover: r.КоличествоTurnover,
  }));
  it("итог, позиция и итоги по операциям: margin = выручка − себестоимость, с НДС и без", async () => {
    const { call, seen } = await setup("ut11", { sales: withCost as typeof SALES });
    const r = await call();
    expect(r.isError, r.text).toBeFalsy();
    const s = r.structuredContent as Sales &
      Record<string, number> & {
        items: Array<SalesItem & Record<string, number>>;
        byOperation: Array<Record<string, number>>;
      };
    // Нетто 16 штук: себестоимость 16 × 61 = 976, без НДС 16 × 51 = 816.
    expect([s["cost"], s["costExVat"]]).toEqual([976, 816]);
    expect(s["margin"]).toBeCloseTo(s["revenue"]! - 976, 2);
    expect(s["marginExVat"]).toBeCloseTo(s["revenueExVat"]! - 816, 2);
    const i1 = s.items.find((i) => i.ref === I(1))! as SalesItem & Record<string, number>;
    expect([i1["cost"], i1["costExVat"]]).toEqual([8 * 61, 8 * 51]);
    expect(i1["margin"]).toBeCloseTo(i1["revenue"]! - 8 * 61, 2);
    const ops = s.byOperation as Array<NonNullable<Sales["byOperation"]>[number] & Record<string, number>>;
    expect(ops.reduce((t, o) => t + o["margin"]!, 0)).toBeCloseTo(s["margin"]!, 2);
    expect(String(s["note"])).toContain("cost и margin");
    // Ресурсы себестоимости — тем же запросом, без лишнего измерения.
    expect(
      seen.find((q) => q.fn === "Turnovers" && q.params.has("$expand"))!.params.get("$select"),
    ).toContain("СтоимостьБезНДСTurnover");
  });
});

describe("продажи без себестоимости в конце периода — как в get_sales_report", () => {
  const cost = (r: ReturnType<typeof sale>, c: number) => ({ ...r, СтоимостьTurnover: c });
  const M = uuid("7", 1);
  // 30-е рассчитано, 31-е — нет. Услуга I(4) без себестоимости всегда.
  const DAY30 = [
    cost(sale(I(1), W(1), "РеализацияВРозницу", 5), 300),
    sale(I(4), null, "РеализацияКлиенту", 1),
  ];
  const DAY31 = [
    { ...sale(I(1), W(1), "РеализацияВРозницу", 2), Менеджер_Key: M },
    sale(I(3), W(4), "РеализацияКлиенту", 1),
    sale(I(4), null, "РеализацияКлиенту", 1),
  ];
  async function run(args: object, fail = false) {
    const seen: FakeQuery[] = [];
    const base = data(seen);
    const fake = fake1C(
      { READ_ONLY: "true" },
      {
        schema: "ut11",
        data: (q) => {
          if (
            q.base === "Catalog_Номенклатура" &&
            String(q.params.get("$filter")).includes("ТипНоменклатуры")
          ) {
            if (fail) throw new Error("сбой справочника");
            return [{ Ref_Key: I(4) }];
          }
          if (q.fn !== "Turnovers") return base(q);
          seen.push(q);
          const day = (k: string) => String(q.args[k]).slice(9, 19);
          const rows = [
            ...(day("StartPeriod") <= "2026-10-30" ? DAY30 : []),
            ...(day("EndPeriod") >= "2026-10-31" ? DAY31 : []),
          ];
          const allowed = q.args["Condition"] ? new Set(guidsIn(q.args["Condition"])) : undefined;
          return allowed ? rows.filter((r) => allowed.has(String(r.Склад).toLowerCase())) : rows;
        },
      },
    );
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({
      name: "read.analytics.get_sales_register",
      arguments: { from: "2026-10-01", to: "2026-10-31", ...args },
    })) as { isError?: boolean; structuredContent: Record<string, unknown>; content: { text: string }[] };
    expect(r.isError, r.content[0]?.text).toBeFalsy();
    expect(fake.violations).toEqual([]);
    return { u: r.structuredContent["uncostedSales"], note: String(r.structuredContent["note"]), seen };
  }

  it("день, сумма и доля; склад, менеджер, папка и поиск действуют и на проверку", async () => {
    const all = await run({});
    expect(all.u).toMatchObject({ from: "2026-10-31", revenue: 300.3, sharePercent: 100, complete: true });
    expect(all.note).toContain("маржа завышена. С 2026-10-31");
    expect((await run({ warehouses: [W(4)] })).u).toMatchObject({ revenue: 100.1 });
    expect((await run({ managers: [M] })).u).toMatchObject({ revenue: 200.2 });
    expect((await run({ group: "Аксессуары" })).u).toMatchObject({ revenue: 100.1 });
    expect((await run({ query: "Тест 11" })).u).toMatchObject({ revenue: 200.2 });
  });

  it("рассчитанный период и отбор из одних услуг — без предупреждения; сбой проверки назван", async () => {
    expect((await run({ to: "2026-10-30" })).u).toBeUndefined();
    const services = await run({ query: "Настройка", from: "2026-10-30" });
    expect(services.u).toBeUndefined();
    expect(services.note).not.toContain("завышена");
    const failed = await run({}, true);
    expect(failed.u).toBeUndefined();
    expect(failed.note).toContain("Не удалось проверить");
  });
});
