import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as ORG } from "./helpers/metadata-snapshot.js";

/** Начальные остатки товаров и денег: поля и движения — как на живых КА 2.6, УТ 11.5 и Рознице 3.0 (29.12.2026). */
const STOCK = "write.warehouse.create_opening_stock";
const CASH = "write.money.create_opening_cash";
const POST = "write.document.post_document";
const TRADE = "Document_ВводОстатков";
const TRADE_CASH = "Document_ВводОстатковДенежныхСредств";
const UNF = "Document_ВводНачальныхОстатков";
const id = (n: string) => `cccccccc-0000-4000-8000-0000000${n}`;
const EMPTY = "00000000-0000-0000-0000-000000000000";
const GOODS = id("0aa01");
const SERVICE = id("0aa02");
const MARKED = id("0aa03");
const BY_CHARS = id("0aa04");
const WH = id("0bb01");
const DESK = id("0cc01");
const DESK_USD = id("0cc02");
const FOREIGN = id("0cc03");
const USD = id("0dd01");
const DOC = id("0ee01");

const item = (Ref_Key: string, Description: string, kind: string, over: Record<string, unknown> = {}) => ({
  Ref_Key,
  Description,
  IsFolder: false,
  DeletionMark: false,
  ТипНоменклатуры: kind,
  ЕдиницаИзмерения_Key: ORG,
  ИспользованиеХарактеристик: "НеИспользовать",
  ИспользоватьХарактеристики: false,
  ВидНоменклатуры_Key: EMPTY,
  ...over,
});
const items = (goods: string) => [
  item(GOODS, "Болт", goods),
  item(SERVICE, "Доставка", "Услуга"),
  item(MARKED, "Старый болт", goods, { DeletionMark: true }),
  item(BY_CHARS, "Краска", goods, { ИспользоватьХарактеристики: true }),
];
const desk = (Ref_Key: string, Description: string, owner: string, currency: string) => ({
  Ref_Key,
  Description,
  DeletionMark: false,
  Owner_Key: owner,
  Owner: owner,
  ВалютаДенежныхСредств_Key: currency,
  ВалютаПоУмолчанию_Key: currency,
});
const DESKS = [
  desk(DESK, "Основная", ORG, ORG),
  desk(DESK_USD, "Валютная", ORG, USD),
  desk(FOREIGN, "Чужая", id("0ff09"), ORG),
];

const dirs: string[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

interface Options {
  entered?: Record<string, Array<Record<string, unknown>>>;
  doc?: Record<string, unknown>;
  /** Регистр → записи. */
  movements?: Record<string, Array<Record<string, unknown>>>;
  vat?: string;
  /** Документ есть в 1С, но не в «Составе OData». */
  hidden?: string;
}

function setup(schema: FakeSchema, o: Options = {}) {
  const dir = mkdtempSync(join(tmpdir(), "1c-odata-balances-"));
  dirs.push(dir);
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_REQUIRE_PREVIEW: "false",
      ODATA_WRITE_JOURNAL_DIR: dir,
    },
    {
      schema,
      data: (q) => {
        if (q.fn) return undefined;
        const filter = q.params.get("$filter") ?? "";
        if (q.base === "Catalog_Номенклатура" && filter.includes("cccccccc-"))
          return items(schema === "rtl30" ? "Запас" : "Товар").filter((i) => filter.includes(i.Ref_Key));
        if (
          ["Catalog_Кассы", "Catalog_БанковскиеСчета", "Catalog_БанковскиеСчетаОрганизаций"].includes(q.base)
        )
          return filter.includes("Owner_Key")
            ? DESKS.filter((d) => filter.includes(d.Owner_Key))
            : DESKS.filter((d) => filter.includes(d.Ref_Key));
        if (q.base === "Document_РеализацияТоваровУслуг")
          return [
            { Ref_Key: DOC, Number: "1", Date: "2026-12-01T00:00:00", НалогообложениеНДС: o.vat ?? "" },
          ];
        if ([TRADE, TRADE_CASH, UNF, "Document_ВводОстатковТоваров"].includes(q.base)) {
          if (filter.includes("DeletionMark eq false")) return o.entered?.[q.base] ?? [];
          // Сверка движений выбирает таблицы документа; остальные чтения — синтетика с признаком проведения.
          return o.doc && /Кассы|Запасы|Товары/.test(q.params.get("$select") ?? "")
            ? [{ Ref_Key: DOC, ...o.doc }]
            : undefined;
        }
        if (q.base.endsWith("_RecordType") && o.movements)
          return (o.movements[q.base.replace(/^AccumulationRegister_|_RecordType$/g, "")] ?? []).map((r) => ({
            Active: true,
            ...r,
          }));
        return undefined;
      },
    },
  );
  if (o.hidden) {
    const published = fake.conn.available.bind(fake.conn);
    fake.conn.available = async () => new Set([...(await published())].filter((n) => n !== o.hidden));
  }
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
    return {
      ...r,
      sc,
      payload: (sc["payload"] ?? {}) as Record<string, unknown>,
      text: r.content.map((c) => c.text).join(""),
    };
  };
  const stock = (line: Record<string, unknown>, over: Record<string, unknown> = {}) =>
    call(STOCK, {
      warehouse: WH,
      date: "2026-12-31",
      ...(schema === "ut11" ? { vatTaxation: "ПродажаОблагаетсяНДС" } : {}),
      lines: [{ nomenclatureRef: GOODS, quantity: 4, amount: 1000, ...line }],
      ...over,
    });
  const cash = (line: Record<string, unknown>, over: Record<string, unknown> = {}) =>
    call(CASH, {
      place: "cash",
      date: "2026-12-31",
      lines: [{ account: DESK, amount: 500, ...line }],
      ...over,
    });
  return { call, stock, cash, fake };
}

describe("товары", () => {
  it("УТ, КА, ERP: собственные товары, стоимость во всех суммах, включая регламентированный учёт", async () => {
    const s = setup("ut11");
    const r = await s.stock({});
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["willCreate"]).toBe(TRADE);
    expect(r.payload).toMatchObject({
      Date: "2026-12-31T12:00:00",
      Организация_Key: ORG,
      ХозяйственнаяОперация: "ВводОстатковСобственныхТоваров",
      ОтражатьСебестоимость: true,
      ОтражатьВБУиНУ: true,
      ВидДеятельностиНДС: "ПродажаОблагаетсяНДС",
      Товары: [
        { Количество: 4, КоличествоУпаковок: 4, Цена: 250, Сумма: 1000, СуммаБезНДС: 1000, СуммаРегл: 1000 },
      ],
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("Розница: раздел «Запасы», склад и единица — в строке", async () => {
    const s = setup("rtl30");
    const r = await s.stock({});
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["willCreate"]).toBe(UNF);
    expect(r.payload).toMatchObject({
      РазделУчета: "Запасы",
      Запасы: [{ Номенклатура_Key: GOODS, ЕдиницаИзмерения: ORG, Количество: 4, Цена: 250, Сумма: 1000 }],
    });
    expect((r.payload["Запасы"] as Array<Record<string, unknown>>)[0]).toHaveProperty(
      "СтруктурнаяЕдиница_Key",
    );
    expect(s.fake.violations).toEqual([]);
  });

  it("нулевая стоимость — предупреждение", async () => {
    expect((await setup("ut11").stock({ amount: 0 })).text).toContain("нулевой себестоимостью");
  });

  it.each([
    ["услуга", SERVICE, "остатка у неё не бывает"],
    ["помеченная", MARKED, "помечена на удаление"],
    ["неизвестная", id("0aa99"), "не найдена"],
  ])("%s — отказ", async (_n, ref, text) => {
    for (const schema of ["ut11", "rtl30"] as const) {
      const r = await setup(schema).stock({ nomenclatureRef: ref });
      expect(r.isError).toBe(true);
      expect(r.text).toContain(text);
    }
  });

  it("позиция дважды и характеристики в Рознице — отказ", async () => {
    const line = { nomenclatureRef: GOODS, quantity: 1, amount: 1 };
    const twice = await setup("ut11").stock({}, { lines: [line, line] });
    expect(twice.text).toContain("сложите количество");
    expect((await setup("rtl30").stock({ nomenclatureRef: BY_CHARS })).text).toContain("по характеристикам");
  });

  it("налогообложение НДС: из последней продажи, а неподходящее — вопрос пользователю", async () => {
    const usual = await setup("ut11", { vat: "ПродажаНеОблагаетсяНДС" }).stock(
      {},
      { vatTaxation: undefined },
    );
    expect(usual.payload["ВидДеятельностиНДС"], usual.text.slice(0, 300)).toBe("ПродажаНеОблагаетсяНДС");
    const special = await setup("ut11", { vat: "ЛьготноеНалогообложениеНДСНаУСН" }).stock(
      {},
      { vatTaxation: undefined },
    );
    expect(special.isError).toBe(true);
    expect(special.text).toContain("укажите vatTaxation");
  });

  it("уже введён — отказ; другая характеристика или другой склад в Рознице — не повтор", async () => {
    const doc = (table: string, row: Record<string, unknown>) => ({
      Ref_Key: DOC,
      Number: "7",
      Date: "2026-12-31T12:00:00",
      [table]: [row],
    });
    const same = { Номенклатура_Key: GOODS, Характеристика_Key: EMPTY };
    const s = setup("ut11", { entered: { [TRADE]: [doc("Товары", same)] } });
    expect((await s.stock({})).text).toContain("удвоит остаток");
    expect(JSON.stringify((await s.stock({}, { allowRepeat: true })).sc["notes"])).toContain(
      "суммы сложатся",
    );
    const other = { ...same, Характеристика_Key: id("0ab01") };
    const free = await setup("ut11", { entered: { [TRADE]: [doc("Товары", other)] } }).stock({});
    expect(free.isError, free.text.slice(0, 300)).toBeFalsy();
    const elsewhere = { ...same, СтруктурнаяЕдиница_Key: id("0bb09") };
    const shop = await setup("rtl30", { entered: { [UNF]: [doc("Запасы", elsewhere)] } }).stock({});
    expect(shop.isError, shop.text.slice(0, 300)).toBeFalsy();
  });

  it("отдельный документ остатков товаров закрыт в OData — повтор назван непроверенным", async () => {
    // В снимке УТ 11 этого документа нет: так же выглядит и закрытый.
    const r = await setup("ut11").stock({});
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect(JSON.stringify(r.sc["notes"])).toMatch(
      /Повтор проверен не полностью: Document_ВводОстатковТоваров/,
    );
    const shop = await setup("rtl30").stock({});
    expect(JSON.stringify(shop.sc["notes"])).not.toContain("не полностью");
  });

  it("проведение: количество и стоимость сверяются по отдельности", async () => {
    const doc = {
      ХозяйственнаяОперация: "ВводОстатковСобственныхТоваров",
      Товары: [
        { Количество: 0.004, СуммаБезНДС: 10 },
        { Количество: 2, СуммаБезНДС: 90 },
      ],
    };
    const run = (stock: number, cost: number) =>
      setup("ut11", {
        doc,
        movements: {
          ТоварыНаСкладах: [{ ВНаличии: stock }],
          СебестоимостьТоваров: [{ СтоимостьБезНДС: cost }],
        },
      }).call(POST, { entitySet: TRADE, ref: DOC, confirm: true });
    expect((await run(2.004, 100)).sc["movementsVerified"]).toBe(true);
    // Три знака количества не теряются при сверке.
    expect((await run(2, 100)).sc["movementsVerified"]).toBe(false);
    const cost = await run(2.004, 0);
    expect(cost.sc["movementsVerified"]).toBe(false);
    expect(cost.text).toContain("СебестоимостьТоваров: движения 0, в строках 100");
  });
});

describe("деньги", () => {
  it.each([
    ["cash", "ВводОстатковВКассах", "Кассы", "Касса_Key"],
    ["bank", "ВводОстатковНаБанковскихСчетах", "БанковскиеСчета", "БанковскийСчет_Key"],
  ])("УТ, КА, ERP: %s", async (place, operation, table, field) => {
    const s = setup("ut11");
    const r = await s.cash({}, { place });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["willCreate"]).toBe(TRADE_CASH);
    expect(r.payload).toMatchObject({
      ХозяйственнаяОперация: operation,
      [table]: [{ [field]: DESK, Сумма: 500, СуммаРегл: 500, СуммаУпр: 500 }],
    });
    expect(s.fake.violations).toEqual([]);
  });

  it.each([
    ["cash", "Catalog_Кассы"],
    ["bank", "Catalog_БанковскиеСчета"],
  ])("Розница: %s — раздел «Денежные средства», валюта из карточки", async (place, catalog) => {
    const s = setup("rtl30");
    const r = await s.cash({}, { place });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.payload).toMatchObject({
      РазделУчета: "ДенежныеСредства",
      ДенежныеСредства: [
        {
          БанковскийСчетКасса: DESK,
          БанковскийСчетКасса_Type: `StandardODATA.${catalog}`,
          ВалютаДенежныхСредств_Key: ORG,
          Сумма: 500,
          СуммаВал: 500,
        },
      ],
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("чужая касса и чужой счёт, валютная касса, касса дважды — отказ", async () => {
    // 1С через OData провела остаток по кассе другой организации (живая КА 2.6).
    expect((await setup("ut11").cash({ account: FOREIGN })).text).toContain("не найдено среди");
    expect((await setup("rtl30").cash({ account: FOREIGN }, { place: "bank" })).text).toContain(
      "не этой организации",
    );
    expect((await setup("ut11").cash({ account: DESK_USD })).text).toContain("в валюте");
    const line = { account: DESK, amount: 1 };
    expect((await setup("ut11").cash({}, { lines: [line, line] })).text).toContain("сложите суммы");
  });

  it("остаток кассы уже введён прежним документом 1С — отказ", async () => {
    const row = { Ref_Key: DOC, Number: "3", Date: "2026-12-31T12:00:00", Кассы: [{ Касса_Key: DESK }] };
    const r = await setup("ut11", { entered: { [TRADE]: [row] } }).cash({});
    expect(r.isError).toBe(true);
    expect(r.text).toContain("удвоит остаток");
  });

  it.each([TRADE, TRADE_CASH])("%s закрыт в OData — повтор назван непроверенным", async (hidden) => {
    const r = await setup("ut11", { hidden }).cash({});
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect(JSON.stringify(r.sc["notes"])).toContain(`Повтор проверен не полностью: ${hidden}`);
  });

  it("проведение сверяется с регистром своего вида денег", async () => {
    const run = (Сумма: number) =>
      setup("ut11", {
        doc: { ХозяйственнаяОперация: "ВводОстатковВКассах", Кассы: [{ Сумма: 500 }], БанковскиеСчета: [] },
        movements: { ДенежныеСредстваНаличные: [{ Сумма }] },
      }).call(POST, { entitySet: TRADE_CASH, ref: DOC, confirm: true });
    expect((await run(500)).sc["movementsVerified"]).toBe(true);
    expect((await run(0)).sc["verified"]).toBe(false);
  });
});

it("Бухгалтерия — отказ с заменой", async () => {
  const s = setup("bp30");
  for (const r of [await s.stock({}), await s.cash({})]) {
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Помощник");
  }
});
