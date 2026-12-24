import { afterEach, describe, expect, it, vi } from "vitest";
import type { Connection } from "../src/context.js";
import { hasProductionCost, readTradeCost } from "../src/odata/trade-cost.js";
import { g, mini1C, type Row } from "./helpers/mini-1c.js";

/**
 * Себестоимость своей продукции: материалы, труд и накладные лежат в регистрах отдельно. Числа — с живой КА 2.6
 * (24.12.2026): 1 200 металла, 3 250 труда с взносами, 1 500 аренды цеха; коннектор показывал 1 200 и завышал прибыль.
 */
afterEach(() => vi.unstubAllGlobals());

const [ITEM, ORG, WH, PARTNER] = [g("c", 1), g("b", 1), g("a", 1), g("f", 1)];
const parts = (suffix: string): Row =>
  Object.fromEntries(
    Object.entries({
      Стоимость: 1220,
      СтоимостьБезНДС: 1200,
      СтоимостьРегл: 1200,
      Трудозатраты: 3250,
      ТрудозатратыРегл: 3250,
      ПостатейныеПеременныеСНДС: 1100,
      ПостатейныеПеременныеБезНДС: 1000,
      ПостатейныеПеременныеРегл: 1000,
      ПостатейныеПостоянныеСНДС: 500,
      ПостатейныеПостоянныеБезНДС: 400,
      ПостатейныеПостоянныеРегл: 400,
      ДопРасходы: 100,
      ДопРасходыБезНДС: 90,
      ДопРасходыРегл: 90,
    }).map(([k, v]) => [k + suffix, v]),
  );
const [WITH_VAT, EX_VAT] = [1220 + 3250 + 1100 + 500 + 100, 1200 + 3250 + 1000 + 400 + 90];
const key = { Номенклатура_Key: ITEM, МестоХранения: WH, МестоХранения_Type: "StandardODATA.Catalog_Склады" };

/**
 * Настоящая 1С отдаёт только поля из $select, а подделка — строку целиком: забытое поле тест бы не заметил (ревью 24.12).
 * Обёртка обрезает ответ и запоминает адреса; probe подменяет ответ на свёрнутый запрос.
 */
const honest = (probe?: () => Response) => {
  const seen: string[] = [];
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (u: string | URL, i?: RequestInit) => {
    const url = String(u);
    const text = decodeURIComponent(url);
    if (!/\/(Turnovers|Balance)/.test(text)) return inner(u, i);
    seen.push(url);
    if (probe && !text.includes("$expand")) return probe();
    const res = await inner(u, i);
    const select = new URL(url).searchParams.get("$select");
    if (!select || !res.ok) return res;
    const keep = new Set(select.split(",").map((f) => f.split("/")[0]!));
    const body = (await res.json()) as { value: Row[] };
    const value = body.value.map((r) => Object.fromEntries(Object.entries(r).filter(([k]) => keep.has(k))));
    return new Response(JSON.stringify({ ...body, value }), {
      status: 200,
      headers: { "Content-Type": "application/json" },
    });
  });
  return seen;
};
const json = (status: number, body: unknown) =>
  new Response(JSON.stringify(body), { status, headers: { "Content-Type": "application/json" } });

describe.each(["ka26", "ut11"] as const)("себестоимость со всеми частями (%s)", (schema) => {
  const base = () =>
    mini1C(
      schema,
      { Catalog_Номенклатура: [{ Ref_Key: ITEM, Description: "Изделие" }] },
      {
        "AccumulationRegister_ВыручкаИСебестоимостьПродаж/Turnovers": [
          {
            АналитикаУчетаНоменклатуры: key,
            АналитикаУчетаПоПартнерам: { Партнер_Key: PARTNER, Организация_Key: ORG },
            Склад: WH,
            Склад_Type: "StandardODATA.Catalog_Склады",
            ХозяйственнаяОперация: "РеализацияКлиенту",
            КоличествоTurnover: 1,
            СуммаВыручкиTurnover: 10000,
            СуммаВыручкиБезНДСTurnover: 9000,
            ...parts("Turnover"),
          },
        ],
        "AccumulationRegister_СебестоимостьТоваров/Balance": [
          {
            Организация_Key: ORG,
            КоличествоBalance: 1,
            АналитикаУчетаНоменклатуры: key,
            ...parts("Balance"),
          },
        ],
      },
    );
  const period = { from: "2026-12-01", to: "2026-12-31" };

  it.each([
    ["read.analytics.get_sales_register", period],
    ["read.analytics.get_sales_report", { ...period, groupBy: ["item"] }],
  ])("%s", async (tool, args) => {
    const s = base();
    const seen = honest();
    const r = await s.call(tool, args);
    expect(r.isError, r.text).toBe(false);
    expect((r.sc["items"] as Row[])[0], r.text).toMatchObject({
      cost: WITH_VAT,
      costExVat: EX_VAT,
      margin: 10000 - WITH_VAT,
      marginExVat: 9000 - EX_VAT,
    });
    expect(s.fake.violations).toEqual([]);
    // Предел строки запроса IIS по умолчанию — 2048 знаков.
    for (const u of seen) expect(new URL(u).search.length, decodeURIComponent(u)).toBeLessThan(2048);
  });

  // Не узнали, есть ли труд, — читаем всё: заниженная себестоимость хуже лишних полей.
  it.each([
    ["ошибка", () => json(400, {})],
    ["пустой ответ", () => json(200, { value: [] })],
    ["ответ без строк", () => json(200, {})],
  ])("проба не удалась: %s", async (_, probe) => {
    const s = base();
    honest(probe);
    const r = await s.call("read.analytics.get_sales_register", period);
    expect((r.sc["items"] as Row[])[0], r.text).toMatchObject({ cost: WITH_VAT, costExVat: EX_VAT });
  });

  it("read.analytics.get_inventory — в регламентированном учёте", async () => {
    const s = base();
    honest();
    const r = await s.call("read.analytics.get_inventory", {});
    expect(r.sc["totalAmount"], r.text).toBe(EX_VAT);
    expect(s.fake.violations).toEqual([]);
  });
});

it("в старом релизе частей производства в регистре нет — проба не нужна", async () => {
  const conn = (names: string[]) =>
    ({
      getMetadata: async () => ({
        entities: new Map([["R_RecordType", { properties: names.map((name) => ({ name })) }]]),
      }),
      client: { getCollection: async () => ({ value: [{ ТрудозатратыTurnover: 5 }] }) },
    }) as unknown as Connection;
  const ask = (names: string[]) =>
    hasProductionCost(conn(names), "R", "R/Turnovers", ["withVat"], "Turnover");
  expect(await ask(["Стоимость", "ДопРасходы"])).toBe(false);
  expect(await ask(["Стоимость", "Трудозатраты"])).toBe(true);
});

it("труда и накладных в базе нет — лишние поля построчно не читаются, сумма та же", async () => {
  const row = {
    АналитикаУчетаНоменклатуры: key,
    КоличествоBalance: 1,
    СтоимостьРеглBalance: 70,
    ТрудозатратыРеглBalance: 0,
    ДопРасходыРеглBalance: 5,
  };
  const s = mini1C("ut11", {}, { "AccumulationRegister_СебестоимостьТоваров/Balance": [row] });
  const seen = honest();
  const r = await s.call("read.analytics.get_inventory", {});
  expect(r.sc["totalAmount"], r.text).toBe(75);
  const reads = seen
    .map((u) => decodeURIComponent(u))
    .filter((u) => u.includes("СебестоимостьТоваров/Balance"));
  expect(reads).toHaveLength(2);
  expect(reads[0]).toContain("Dimensions='РазделУчета'");
  expect(reads[1]).toContain("ДопРасходыРеглBalance");
  expect(reads[1]).not.toContain("Трудозатраты");
  expect(s.fake.violations).toEqual([]);
});

it("в регистре нет «ДопРасходыРегл» — остаток читается без него, а не падает", async () => {
  const row = {
    АналитикаУчетаНоменклатуры: key,
    КоличествоBalance: 1,
    СтоимостьРеглBalance: 70,
    ТрудозатратыРеглBalance: 0,
  };
  const s = mini1C("ut11", {}, { "AccumulationRegister_СебестоимостьТоваров/Balance": [row] });
  const conn = s.fake.ctx.db();
  const meta = await conn.getMetadata();
  const e = meta.entities.get("AccumulationRegister_СебестоимостьТоваров_RecordType")!;
  vi.spyOn(conn, "getMetadata").mockResolvedValue({
    ...meta,
    entities: new Map(meta.entities).set("AccumulationRegister_СебестоимостьТоваров_RecordType", {
      ...e,
      properties: e.properties.filter((p) => p.name !== "ДопРасходыРегл"),
    }),
  });
  const seen = honest();
  const r = await readTradeCost(conn, { byWarehouse: false });
  expect(r.lines[0]!.cents).toBe(7000);
  expect(seen.map((u) => decodeURIComponent(u)).join()).not.toContain("ДопРасходыРегл");
});
