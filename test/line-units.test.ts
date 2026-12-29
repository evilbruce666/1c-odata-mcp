import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { copiedPacks, fraction, packsSavedNote } from "../src/tools/line-units.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Пересчёт единиц в строках. Правила сверены с живой КА 2.6 (29.12.2026): без пересчитанного «Количества» 1С проводит
 * строку без движения склада, числитель меры и количества хранит с тремя знаками. Данные вымышленные.
 */
const id = (n: string) => `bbbbbbbb-0000-4000-8000-0000000${n}`;
const PIPE = id("0aa01");
const SHEET = id("0aa02");
const PLAIN = id("0aa03");
const T = id("0bb01");
const KG = id("0bb02");
const M = id("0bb03");
const M2 = id("0bb04");
const PCS = id("0bb05");
const PACK = id("0bb06");
const unit = (Ref_Key: string, Description: string, kind: string, n: number, d: number) => ({
  Ref_Key,
  Description,
  Code: "",
  ТипИзмеряемойВеличины: kind,
  Числитель: n,
  Знаменатель: d,
  DeletionMark: false,
});
const UNITS = [
  unit(T, "т", "Вес", 1000, 1),
  unit(KG, "кг", "Вес", 1, 1),
  unit(M, "м", "Длина", 1, 1),
  unit(M2, "м2", "Площадь", 1, 1),
  unit(PCS, "шт", "КоличествоШтук", 0, 0),
  unit(PACK, "пачка", "Упаковка", 12, 1),
];
const EMPTY = "00000000-0000-0000-0000-000000000000";
const measure = (name: string, ref: string, n: number, d = 1, docs = true) => ({
  [`${name}Использовать`]: true,
  [`${name}МожноУказыватьВДокументах`]: docs,
  [`${name}Числитель`]: n,
  [`${name}Знаменатель`]: d,
  [`${name}ЕдиницаИзмерения_Key`]: ref,
});
const item = (Ref_Key: string, Description: string, base: string, over: Record<string, unknown>) => ({
  Ref_Key,
  Description,
  DeletionMark: false,
  ТипНоменклатуры: "Товар",
  ИспользованиеХарактеристик: "НеИспользовать",
  ВидНоменклатуры_Key: EMPTY,
  ЕдиницаИзмерения_Key: base,
  ...Object.fromEntries(
    ["Вес", "Длина", "Площадь", "Объем"].flatMap((m) => [
      [`${m}Использовать`, false],
      [`${m}МожноУказыватьВДокументах`, false],
      [`${m}Числитель`, 0],
      [`${m}Знаменатель`, 0],
      [`${m}ЕдиницаИзмерения_Key`, EMPTY],
    ]),
  ),
  ...over,
});
const ITEMS = [
  // В тоннах, 1 т = 250 м; вес 1/1 т 1С ставит сама.
  item(PIPE, "Труба", T, { ...measure("Вес", T, 1), ...measure("Длина", M, 250) }),
  // Штучный лист: 23,55 кг; площадь задана справочно — в документах нельзя.
  item(SHEET, "Лист", PCS, { ...measure("Вес", KG, 2355, 100), ...measure("Площадь", M2, 1.5, 1, false) }),
  item(PLAIN, "Болт", PCS, {}),
];

const dirs: string[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

function setup(schema: FakeSchema = "ut11") {
  const dir = mkdtempSync(join(tmpdir(), "1c-odata-units-"));
  dirs.push(dir);
  const reads: string[] = [];
  const fake = fake1C(
    { READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_WRITE_JOURNAL_DIR: dir },
    {
      schema,
      data: (q) => {
        reads.push(q.base);
        const filter = q.params.get("$filter") ?? "";
        if (q.base === "Catalog_УпаковкиЕдиницыИзмерения")
          return UNITS.filter((u) => filter.includes(u.Ref_Key) || filter.includes(`'${u.Description}'`));
        if (q.base === "Catalog_Номенклатура" && filter.includes("bbbbbbbb-"))
          return ITEMS.filter((i) => filter.includes(i.Ref_Key));
        return undefined;
      },
    },
  );
  const call = async (name: string, args: Record<string, unknown>) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name, arguments: args })) as {
      isError?: boolean;
      structuredContent?: Record<string, unknown>;
      content: { text: string }[];
    };
    const sc = r.structuredContent ?? {};
    const payload = sc["payload"] as Record<string, unknown> | undefined;
    return {
      ...r,
      sc,
      payload,
      rows: (payload?.["Товары"] ?? []) as Array<Record<string, unknown>>,
      text: r.content.map((c) => c.text).join(""),
    };
  };
  const transfer = (line: Record<string, unknown>) =>
    call("write.warehouse.create_transfer", {
      fromWarehouse: id("0ff01"),
      toWarehouse: id("0ff02"),
      lines: [line],
    });
  return { call, transfer, reads, fake };
}

describe("УТ, КА и ERP: количество в мере пересчитывается в единицу хранения", () => {
  it.each([
    ["метры трубы, хранимой в тоннах", PIPE, 500, "м", 2, M],
    ["килограммы той же трубы", PIPE, 100, "кг", 0.1, KG],
    ["килограммы штучного листа", SHEET, 47.1, "кг", 2, KG],
    ["тонны штучного листа", SHEET, 0.471, "т", 20, T],
    ["единица по ссылке", PIPE, 25, M, 0.1, M],
  ])("%s", async (_n, ref, quantity, u, base, key) => {
    const r = await setup().transfer({ nomenclatureRef: ref, quantity, unit: u });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.rows[0]).toMatchObject({ Количество: base, КоличествоУпаковок: quantity, Упаковка_Key: key });
    expect(JSON.stringify(r.sc["notes"])).toContain("Строка 1:");
  });

  it("единица хранения и строка без unit — обычная строка, без unit нет и лишних чтений", async () => {
    const s = setup();
    const own = await s.transfer({ nomenclatureRef: PIPE, quantity: 3, unit: "т" });
    expect(own.rows[0]).toMatchObject({ Количество: 3, КоличествоУпаковок: 3 });
    expect(own.rows[0]).not.toHaveProperty("Упаковка_Key");
    const plain = setup();
    const r = await plain.transfer({ nomenclatureRef: PIPE, quantity: 3 });
    expect(r.rows[0]).not.toHaveProperty("Упаковка_Key");
    expect(plain.reads).not.toContain("Catalog_УпаковкиЕдиницыИзмерения");
  });

  it("продажа и закупка: сумма — количество в единице строки на цену за неё", async () => {
    const r = await setup().call("write.purchase.create_purchase", {
      counterpartyRef: id("0ff03"),
      warehouse: id("0ff01"),
      lines: [{ nomenclatureRef: PIPE, quantity: 500, unit: "м", price: 400, vatRate: "НДС22" }],
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.rows[0]).toMatchObject({ Количество: 2, КоличествоУпаковок: 500, Цена: 400, Сумма: 200000 });
    expect(r.payload!["СуммаДокумента"]).toBe(200000);
  });

  it.each([
    ["меры нет в карточке", PIPE, 1, "м2", "указывать нельзя"],
    ["мера только справочная", SHEET, 1, "м2", "указывать нельзя"],
    ["штуки у позиции в тоннах", PIPE, 1, "шт", "не мера веса"],
    ["упаковка", PLAIN, 1, "пачка", "не мера веса"],
    ["единицы нет", PIPE, 1, "аршин", "в справочнике нет"],
    ["заметное округление", PIPE, 0.3, "м", "ошибка 17%"],
    ["меньше тысячной", PIPE, 0.1, "м", "меньше 0,001"],
    ["четыре знака в количестве", SHEET, 0.2355, "т", "тремя знаками"],
  ])("%s — отказ до записи", async (_n, ref, quantity, u, text) => {
    const r = await setup().transfer({ nomenclatureRef: ref, quantity, unit: u });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(r.text).toContain("Ничего не записано");
  });

  it("списание недостач: единицы в строке у документа нет — отказ", async () => {
    const r = await setup().call("write.warehouse.create_writeoff", {
      warehouse: id("0ff01"),
      expenseItem: id("0ff04"),
      lines: [{ nomenclatureRef: PIPE, quantity: 5, unit: "м" }],
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("нет единицы");
  });
});

it.each([
  [
    "ut11",
    "create_inventory",
    { lines: [{ nomenclatureRef: PIPE, accountingQuantity: 500, factQuantity: 500, unit: "м" }] },
  ],
  [
    "ka26",
    "create_inventory",
    { lines: [{ nomenclatureRef: PIPE, accountingQuantity: 500, factQuantity: 500, unit: "м" }] },
  ],
  [
    "bp30",
    "create_inventory",
    { lines: [{ nomenclatureRef: PIPE, accountingQuantity: 500, factQuantity: 500, unit: "м" }] },
  ],
  [
    "ut11",
    "create_assembly",
    { kitRef: SHEET, quantity: 1, components: [{ nomenclatureRef: PIPE, quantity: 500, unit: "м" }] },
  ],
] as const)(
  "%s %s: unit, которого в строке инструмента нет, — отказ, а не заметка",
  async (schema, tool, args) => {
    const s = setup(schema);
    const r = await s.call(`write.warehouse.${tool}`, { warehouse: id("0ff01"), ...args });
    expect(r.isError, r.text.slice(0, 300)).toBe(true);
    expect(r.text).toContain("единицы не пересчитывает");
    expect(s.reads).toEqual([]);
  },
);

it("неизвестный unit в корне аргументов — по-прежнему заметка, а не отказ", async () => {
  const r = await setup("ut11").call("write.warehouse.create_transfer", {
    fromWarehouse: id("0ff01"),
    toWarehouse: id("0ff02"),
    unit: "м",
    lines: [{ nomenclatureRef: PIPE, quantity: 1 }],
  });
  expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
  expect(r.sc["ignoredArguments"]).toEqual(["unit"]);
});

it.each(["bp30", "rtl30"] as const)(
  "%s: unit в строке — отказ, а не «500 м» как 500 тонн",
  async (schema) => {
    const s = setup(schema);
    const r = await s.call("write.purchase.create_purchase", {
      counterpartyRef: id("0ff03"),
      lines: [{ nomenclatureRef: PIPE, quantity: 500, unit: "м", price: 400 }],
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("в единице хранения");
    expect(s.fake.violations).toEqual([]);
  },
);

describe("меры в карточке номенклатуры", () => {
  it("коэффициент пишется дробью: числитель 1С хранит с тремя знаками", () => {
    expect(fraction(250)).toEqual({ Числитель: 250, Знаменатель: 1 });
    expect(fraction(63.694)).toEqual({ Числитель: 63.694, Знаменатель: 1 });
    for (const v of [0.0235, 63.69427, 0.000785]) {
      const f = fraction(v);
      expect(f.Числитель / f.Знаменатель).toBeCloseTo(v, 12);
      expect(Math.round(f.Числитель * 1000) / 1000).toBe(f.Числитель);
    }
    expect(() => fraction(1e-9)).toThrow("слишком маленькое");
  });

  it("create_nomenclature: мера с единицей и разрешением указывать в документах", async () => {
    const r = await setup().call("write.catalog.create_nomenclature", {
      name: "Труба",
      kind: id("0ff05"),
      unit: T,
      vatRate: id("0ff06"),
      measures: [{ unit: "м", perUnit: 250 }],
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.payload).toMatchObject({
      ДлинаИспользовать: true,
      ДлинаМожноУказыватьВДокументах: true,
      ДлинаЧислитель: 250,
      ДлинаЗнаменатель: 1,
      ДлинаЕдиницаИзмерения_Key: M,
    });
    expect(r.text).toContain("1 т = 250 м");
  });

  it.each([
    ["штуки", [{ unit: "шт", perUnit: 1 }], "не единица веса"],
    ["та же величина, что у единицы хранения", [{ unit: "кг", perUnit: 1000 }], "той же величины"],
    [
      "мера дважды",
      [
        { unit: "м", perUnit: 1 },
        { unit: "м", perUnit: 2 },
      ],
      "дважды",
    ],
  ])("%s — отказ", async (_n, measures, text) => {
    const r = await setup().call("write.catalog.create_nomenclature", {
      name: "Труба",
      kind: id("0ff05"),
      unit: T,
      vatRate: id("0ff06"),
      measures,
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
  });
});

it("1С сохранила строку без единицы или с другим количеством — предупреждение", () => {
  const sent = [{ Количество: 2, КоличествоУпаковок: 500, Упаковка_Key: M }];
  const saved = (row: Record<string, unknown>) => ({ Товары: [row] }) as never;
  expect(packsSavedNote(sent, saved({ Количество: 2, Упаковка_Key: M.toUpperCase() }))).toBeUndefined();
  expect(packsSavedNote(sent, saved({ Количество: 0, Упаковка_Key: M }))).toContain("строках 1");
  expect(packsSavedNote(sent, saved({ Количество: 2, Упаковка_Key: EMPTY }))).toContain("строках 1");
});

describe("copiedPacks: количество в единице строки у копии", () => {
  it.each([
    ["без упаковки — равно количеству", { КоличествоУпаковок: 3 }, 3, 5, 5],
    ["пустая ссылка упаковки", { КоличествоУпаковок: 3, Упаковка_Key: EMPTY }, 3, 5, 5],
    ["метры трубы в тоннах", { КоличествоУпаковок: 500, Упаковка_Key: M }, 2, 3, 750],
    ["упаковок в образце нет", { КоличествоУпаковок: 0, Упаковка_Key: M }, 2, 3, 0],
  ])("%s", (_n, row, was, quantity, want) => {
    expect(copiedPacks(row, was, quantity, 1).quantity).toBe(want);
  });

  it("ошибка округления больше 1% — отказ, меньше — пояснение", () => {
    const row = { КоличествоУпаковок: 0.471, Упаковка_Key: T };
    expect(() => copiedPacks(row, 20, 1, 1)).toThrow(/ошибка 2%.*Ничего не записано/);
    expect(copiedPacks(row, 20, 3, 1)).toMatchObject({ quantity: 0.071, note: expect.any(String) });
  });
});
