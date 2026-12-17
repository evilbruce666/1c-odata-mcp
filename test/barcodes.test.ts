import { describe, expect, it } from "vitest";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Поиск номенклатуры по штрихкоду — read.catalog.list_items(barcode): регистр сведений «Штрихкоды номенклатуры»
 * (живая УТ utm и Розница rtl, 17.12.2026: опубликован; в БП есть в конфигурации, в тестовой публикации — нет).
 */

const ITEM = "aaaaaaaa-0000-4000-8000-000000000101";
const CHAR = "aaaaaaaa-0000-4000-8000-000000000102";
const PACK = "aaaaaaaa-0000-4000-8000-000000000103";
const EMPTY = "00000000-0000-0000-0000-000000000000";

type Tools = Record<
  string,
  {
    inputSchema?: { parse: (v: unknown) => unknown };
    handler: (a: unknown, e: unknown) => Promise<{ isError?: boolean; content?: { text: string }[] }>;
  }
>;

function setup(schema: FakeSchema, data?: (q: FakeQuery) => Record<string, unknown>[] | undefined) {
  const filters: string[] = [];
  const fake = fake1C(
    {},
    {
      schema,
      data: (q) => {
        if (q.base === "InformationRegister_ШтрихкодыНоменклатуры")
          filters.push(q.params.get("$filter") ?? "");
        return data?.(q);
      },
    },
  );
  const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Tools })._registeredTools;
  const call = async (args: Record<string, unknown>) => {
    const t = tools["read.catalog.list_items"]!;
    const r = await t.handler(t.inputSchema!.parse(args), {});
    const text = r.content?.map((c) => c.text).join("") ?? "";
    return { r, text, json: () => JSON.parse(text) as Record<string, unknown> };
  };
  return { fake, call, filters };
}

describe("поиск номенклатуры по штрихкоду", () => {
  it("УТ: точное совпадение, у позиции — характеристика и упаковка", async () => {
    const { fake, call, filters } = setup("ut11", (q) => {
      if (q.base === "InformationRegister_ШтрихкодыНоменклатуры")
        return [{ Номенклатура_Key: ITEM, Характеристика_Key: CHAR, Упаковка_Key: PACK }];
      if (q.base === "Catalog_Номенклатура" && (q.params.get("$filter") ?? "").includes(ITEM))
        return [{ Ref_Key: ITEM, Description: "Футболка", IsFolder: false, DeletionMark: false }];
      return undefined;
    });
    const { r, text, json } = await call({ barcode: "4600000000017" });
    expect(r.isError, text).toBeFalsy();
    expect(filters).toEqual(["Штрихкод eq '4600000000017'"]);
    expect(json()).toMatchObject({
      barcode: "4600000000017",
      count: 1,
      items: [{ ref: ITEM, barcodeMatches: [{ characteristicRef: CHAR, packageRef: PACK }] }],
    });
    expect(fake.violations).toEqual([]);
  });

  it("УТ: пустые характеристика и упаковка в ответ не попадают; ненайденный штрихкод — note", async () => {
    const { call } = setup("ut11", (q) => {
      if (q.base === "InformationRegister_ШтрихкодыНоменклатуры") return [];
      return undefined;
    });
    const { json } = await call({ barcode: "000" });
    expect(json()).toMatchObject({ count: 0, items: [] });
    expect(String(json()["note"])).toContain("Штрихкода нет");
    const empty = setup("ut11", (q) => {
      if (q.base === "InformationRegister_ШтрихкодыНоменклатуры")
        return [{ Номенклатура_Key: ITEM, Характеристика_Key: EMPTY, Упаковка_Key: EMPTY }];
      if (q.base === "Catalog_Номенклатура") return [{ Ref_Key: ITEM, Description: "Товар" }];
      return undefined;
    });
    const res = await empty.call({ barcode: "1" });
    expect((res.json()["items"] as Array<{ barcodeMatches: unknown[] }>)[0]!.barcodeMatches).toEqual([{}]);
  });

  it("bp30: регистр не опубликован — отказ с подсказкой про «Состав»", async () => {
    const { r, text } = await setup("bp30").call({ barcode: "1" });
    expect(r.isError).toBe(true);
    expect(text).toContain("Штрихкоды номенклатуры");
    expect(text).toContain("Состав");
  });

  it("Розница: регистр опубликован — позиция по штрихкоду (у Розницы в ключе ещё партия и единица)", async () => {
    const { fake, call } = setup("rtl30", (q) => {
      if (q.base === "InformationRegister_ШтрихкодыНоменклатуры")
        return [{ Номенклатура_Key: ITEM, Характеристика_Key: CHAR }];
      if (q.base === "Catalog_Номенклатура" && (q.params.get("$filter") ?? "").includes(ITEM))
        return [{ Ref_Key: ITEM, Description: "Туфли", IsFolder: false, DeletionMark: false }];
      return undefined;
    });
    const { r, text, json } = await call({ barcode: "2000009990048" });
    expect(r.isError, text).toBeFalsy();
    expect(json()).toMatchObject({
      count: 1,
      items: [{ ref: ITEM, barcodeMatches: [{ characteristicRef: CHAR }] }],
    });
    expect(fake.violations).toEqual([]);
  });

  it("barcode вместе с query или group — отказ", async () => {
    const { r, text } = await setup("ut11").call({ barcode: "1", query: "футболка" });
    expect(r.isError).toBe(true);
    expect(text).toContain("без group, groups и query");
  });

  it("Розница: признак характеристик — по флагу карточки, без лишних запросов", async () => {
    const { call, fake } = setup("rtl30", (q) =>
      q.base === "Catalog_Номенклатура" && !q.fn
        ? [
            {
              Ref_Key: ITEM,
              Description: "С характеристиками",
              ИспользоватьХарактеристики: true,
              IsFolder: false,
            },
            { Ref_Key: CHAR, Description: "Без", ИспользоватьХарактеристики: false, IsFolder: false },
          ]
        : undefined,
    );
    const before = fake.requests.length;
    const { json } = await call({});
    const items = json()["items"] as Array<{ name: string; characteristicsUsage?: string }>;
    expect(items.find((i) => i.name === "С характеристиками")?.characteristicsUsage).toBe("Используются");
    expect(items.find((i) => i.name === "Без")?.characteristicsUsage).toBe("НеИспользуются");
    expect(String(json()["note"] ?? "")).not.toContain("ИспользованиеХарактеристик");
    expect(fake.requests.length - before).toBeLessThanOrEqual(3);
  });
});
