import { afterEach, describe, expect, it, vi } from "vitest";
import type { Connection } from "../src/context.js";
import { costParts } from "../src/odata/trade-cost.js";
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
    const r = await s.call(tool, args);
    expect(r.isError, r.text).toBe(false);
    expect((r.sc["items"] as Row[])[0], r.text).toMatchObject({
      cost: WITH_VAT,
      costExVat: EX_VAT,
      margin: 10000 - WITH_VAT,
      marginExVat: 9000 - EX_VAT,
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("read.analytics.get_inventory — в регламентированном учёте", async () => {
    const s = base();
    const r = await s.call("read.analytics.get_inventory", {});
    expect(r.sc["totalAmount"], r.text).toBe(EX_VAT);
    expect(s.fake.violations).toEqual([]);
  });
});

it("частей, которых в регистре этого релиза нет, коннектор не запрашивает", async () => {
  const conn = {
    getMetadata: async () => ({
      entities: new Map([["R_RecordType", { properties: [{ name: "Стоимость" }, { name: "ДопРасходы" }] }]]),
    }),
  } as unknown as Connection;
  expect(await costParts(conn, "R", "withVat")).toEqual(["Стоимость", "ДопРасходы"]);
  expect(await costParts(conn, "Неизвестный", "withVat")).toHaveLength(5);
});

it("труда и накладных в базе нет — лишние поля построчно не читаются, сумма та же", async () => {
  const seen: string[] = [];
  const row = {
    АналитикаУчетаНоменклатуры: key,
    КоличествоBalance: 1,
    СтоимостьРеглBalance: 70,
    ДопРасходыРеглBalance: 5,
  };
  const s = mini1C("ut11", {}, { "AccumulationRegister_СебестоимостьТоваров/Balance": [row] });
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", (u: string | URL, i?: RequestInit) => {
    seen.push(decodeURIComponent(String(u)));
    return inner(u, i);
  });
  const r = await s.call("read.analytics.get_inventory", {});
  expect(r.sc["totalAmount"], r.text).toBe(75);
  const reads = seen.filter((u) => u.includes("СебестоимостьТоваров/Balance"));
  expect(reads).toHaveLength(2);
  expect(reads[0]).toContain("Dimensions='РазделУчета'");
  expect(reads[1]).toContain("ДопРасходыРеглBalance");
  expect(reads[1]).not.toContain("Трудозатраты");
  expect(s.fake.violations).toEqual([]);
});
