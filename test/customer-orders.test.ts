import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { preliminaryCloseNote } from "../src/odata/trade-cost.js";
import { EMPTY, g, mini1C, type Row } from "./helpers/mini-1c.js";

/**
 * Незакрытые заказы клиентов. Метрика приёмки: остаток — «Заказано» минус «Отгружено» по строке заказа, каким бы
 * документом ни отгрузили. Устройство регистров — копия рабочей УТ 11.5 (78 заказов) и демо-Розница (228 остатков).
 */
beforeEach(() => {
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(new Date("2026-12-24T12:00:00"));
});
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});
const TOOL = "read.analytics.get_open_customer_orders";
const R = "AccumulationRegister_РаспоряженияНаОтгрузкуИВозврат";
const [P1, P2, I1, I2, W1, W2] = [g("f", 1), g("f", 2), g("c", 1), g("c", 2), g("a", 1), g("a", 2)];
const turn = (o: number, line: number, kind: string, q: number, s: number, extra: Row = {}): Row => ({
  Распоряжение: g("e", o),
  Распоряжение_Type: "StandardODATA.Document_ЗаказКлиента",
  КодСтроки: String(line),
  Номенклатура_Key: line === 1 ? I1 : I2,
  Характеристика_Key: EMPTY,
  Склад_Key: W1,
  Показатель: kind,
  КоличествоTurnover: q,
  СуммаTurnover: s,
  ...extra,
});
const order = (n: number, partner: string, date: string, extra: Row = {}): Row => ({
  Ref_Key: g("e", n),
  Number: `ЗК-${n}`,
  Date: "2026-12-01T10:00:00",
  Партнер_Key: partner,
  Контрагент_Key: g("d", 1),
  ДатаОтгрузки: date,
  Статус: "КОбеспечению",
  Posted: true,
  DeletionMark: false,
  ЭтоЗаказКакСчет: false,
  ...extra,
});
const base = (schema: "ut11" | "ka26", orders: Row[], rows: Row[]) =>
  mini1C(
    schema,
    {
      Document_ЗаказКлиента: orders,
      Catalog_Партнеры: [P1, P2].map((r, i) => ({ Ref_Key: r, Description: `Клиент ${i + 1}` })),
      Catalog_Номенклатура: [I1, I2].map((r, i) => ({ Ref_Key: r, Description: `Товар ${i + 1}` })),
      Catalog_Склады: [W1, W2].map((r) => ({ Ref_Key: r, Description: "Склад", IsFolder: false })),
    },
    { [`${R}/Turnovers`]: rows },
  );
const items = (sc: Row) =>
  (sc["items"] as Row[]).map((i) => [i["orderNumber"], i["notShipped"], i["amount"]]);

describe.each(["ut11", "ka26"] as const)("%s", (schema) => {
  const orders = [
    order(1, P1, "2026-12-20T00:00:00"),
    order(2, P2, "2026-12-30T00:00:00"),
    order(3, P1, "0001-01-01T00:00:00"),
    order(4, P1, "2026-12-01T00:00:00", { Статус: "Закрыт" }),
  ];
  const rows = [
    // Заказ 1: строка 1 отгружена частью с другого склада, строка 2 — полностью.
    turn(1, 1, "Заказано", 10, 1000),
    turn(1, 1, "Отгружено", 4, 380, { Склад_Key: W2 }),
    turn(1, 2, "Заказано", 1, 50),
    turn(1, 2, "Отгружено", 1, 50),
    turn(2, 1, "Заказано", 0.3, 100),
    turn(3, 1, "Заказано", 2, 0),
    turn(4, 1, "Заказано", 5, 500),
  ];
  it("остаток по строке, сумма — доля, закрытый заказ и отгруженная строка не входят, порядок по дате", async () => {
    const s = base(schema, orders, rows);
    const { sc, text } = await s.call(TOOL, {});
    expect(items(sc), text).toEqual([
      ["ЗК-1", 6, 600],
      ["ЗК-2", 0.3, 100],
      ["ЗК-3", 2, 0],
    ]);
    expect(sc).toMatchObject({
      count: 3,
      orders: 3,
      totalNotShipped: 8.3,
      totalAmount: 700,
      totalOverdue: 6,
    });
    expect((sc["items"] as Row[])[0]).toMatchObject({ partner: "Клиент 1", overdue: true, item: "Товар 1" });
    expect(sc["note"]).toBeUndefined();
    expect(s.fake.violations).toEqual([]);
  });
  it.each([
    [{ partners: [P2] }, ["ЗК-2"]],
    [{ overdueOnly: true }, ["ЗК-1"]],
    [{ warehouses: [W2] }, []],
    [{ warehouses: [W1.toUpperCase()] }, ["ЗК-1", "ЗК-2", "ЗК-3"]],
  ])("отбор %j", async (args, want) => {
    const { sc } = await base(schema, orders, rows).call(TOOL, args);
    expect(items(sc).map((i) => i[0])).toEqual(want);
  });
  it("перегруз и возврат без «Заказано» строк не дают и чужой остаток не уменьшают", async () => {
    const extra = [
      turn(2, 2, "Заказано", 1, 10),
      turn(2, 2, "Отгружено", 5, 50),
      turn(3, 2, "Отгружено", -2, -20),
    ];
    const { sc } = await base(schema, orders, [...rows, ...extra]).call(TOOL, {});
    expect(sc).toMatchObject({ count: 3, totalNotShipped: 8.3 });
  });
  it("from уходит в запрос началом периода; превышение потолка советует именно его", async () => {
    const s = base(schema, orders, rows);
    const urls: string[] = [];
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", (u: string | URL, i?: RequestInit) => {
      urls.push(decodeURIComponent(String(u)));
      return inner(u, i);
    });
    await s.call(TOOL, { from: "2026-12-01" });
    expect(urls.some((u) => u.includes("StartPeriod=datetime'2026-12-01T00:00:00'"))).toBe(true);
    expect(s.fake.violations).toEqual([]);
    s.fake.conn.behavior.analyticsMaxRows = 2;
    expect((await s.call(TOOL, { from: "2026-11-01" })).text).toContain("Укажите from");
  });
  it("заказы в режиме «как счёт» — сказано, что их здесь нет", async () => {
    const { sc, text } = await base(schema, [order(9, P1, "", { ЭтоЗаказКакСчет: true })], []).call(TOOL, {});
    expect(sc["count"], text).toBe(0);
    expect(String(sc["note"])).toContain("заказ как счёт");
  });
});

it("Розница: остаток регистра, заказано и сумма — из строки, где номенклатура без «_Key»", async () => {
  const s = mini1C(
    "rtl30",
    {
      Document_ЗаказПокупателя: [
        {
          Ref_Key: g("e", 1),
          Number: "РТ-1",
          Date: "2026-12-01T00:00:00",
          Контрагент_Key: P1,
          ДатаОтгрузки: "2026-12-05T00:00:00",
          Запасы: [{ Номенклатура: I1, Характеристика_Key: EMPTY, Количество: 4, Всего: 400 }],
        },
      ],
      Catalog_Контрагенты: [{ Ref_Key: P1, Description: "Покупатель" }],
      Catalog_Номенклатура: [{ Ref_Key: I1, Description: "Товар" }],
    },
    {
      "AccumulationRegister_ЗаказыПокупателей/Balance": [
        {
          ЗаказПокупателя_Key: g("e", 1),
          Номенклатура_Key: I1,
          Характеристика_Key: EMPTY,
          Склад_Key: EMPTY,
          КоличествоBalance: 3,
        },
      ],
    },
  );
  const { sc, text } = await s.call(TOOL, {});
  expect((sc["items"] as Row[])[0], text).toMatchObject({
    partner: "Покупатель",
    ordered: 4,
    notShipped: 3,
    amount: 300,
    expectedDate: "2026-12-05",
  });
  expect(s.fake.violations).toEqual([]);
});

it("Бухгалтерия: отказ с подсказкой", async () => {
  const r = await mini1C("bp30", {}).call(TOOL, {});
  expect(r.isError).toBe(true);
  expect(r.text).toContain("get_unpaid_invoices");
});

describe("предварительное закрытие месяца", () => {
  const calc = (day: string, mode: string): Row => ({
    Date: `${day}T23:59:59`,
    Posted: true,
    РежимЗакрытияМесяца: mode,
  });
  const note = (rows: Row[], from: string | undefined, to: string | undefined, org?: string) =>
    preliminaryCloseNote(
      mini1C("ka26", { Document_РасчетСебестоимостиТоваров: rows }).fake.conn,
      from,
      to,
      org,
    );
  it("отбор по организации: чужое предварительное закрытие не мешает, общее — видно", async () => {
    const [A, B] = [g("b", 1), g("b", 2)];
    const pre = { ...calc("2026-11-30", "ПредварительноеЗакрытие"), Организация_Key: B };
    const dates = ["2026-11-01", "2026-11-30"] as const;
    expect(await note([pre], ...dates, A)).toBeUndefined();
    expect(await note([pre], ...dates, B)).toContain("2026-11");
    const shared = { ...pre, Организации: [{ Организация_Key: B }, { Организация_Key: A }] };
    expect(await note([shared], ...dates, A)).toContain("2026-11");
  });
  it("документ датирован концом месяца — предупреждение и посреди месяца", async () => {
    const rows = [calc("2026-12-31", "ПредварительноеЗакрытие"), calc("2026-11-30", "ОкончательноеЗакрытие")];
    const n = await note(rows, "2026-12-01", "2026-12-24");
    expect(n).toContain("за 2026-12 выполнено только предварительное");
    expect(n).toContain("прибыль — завышенной");
  });
  it("окончательное закрытие, месяц позже периода и пустая база — без предупреждения", async () => {
    expect(
      await note([calc("2026-12-31", "ОкончательноеЗакрытие")], "2026-12-01", "2026-12-24"),
    ).toBeUndefined();
    expect(
      await note([calc("2026-12-31", "ПредварительноеЗакрытие")], "2026-11-01", "2026-11-30"),
    ).toBeUndefined();
    expect(await note([], undefined, undefined)).toBeUndefined();
  });
});
