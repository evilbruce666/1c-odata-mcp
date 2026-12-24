import { afterEach, describe, expect, it, vi } from "vitest";
import { verifyAccountingCorrection } from "../src/tools/accounting-correction.js";
import { EMPTY, g, mini1C, type Row } from "./helpers/mini-1c.js";

/**
 * Корректировки реализации и поступления в Бухгалтерии: строки хранят значения «до» и новые, счета — как у основания.
 * Живая БП 3.0 провела девять таких корректировок (без НДС), проводки сошлись с разницей (24.12.2026).
 */
afterEach(() => vi.unstubAllGlobals());

const NAME = "write.document.create_correction";
const [SALE, BUY, KR, KP] = [
  "Document_РеализацияТоваровУслуг",
  "Document_ПоступлениеТоваровУслуг",
  "Document_КорректировкаРеализации",
  "Document_КорректировкаПоступления",
];
const [ORG, ITEM, SERVICE, A62, A60, INCOME] = [
  g("b", 1),
  g("c", 1),
  g("c", 2),
  g("7", 62),
  g("7", 60),
  g("7", 90),
];
const kop = (n: unknown) => Math.round(Number(n) * 100);
const line = (
  n: number,
  quantity: number,
  price: number,
  rate = 20,
  included = true,
  extra: Row = {},
): Row => {
  const sum = kop(quantity * price) / 100;
  return {
    LineNumber: String(n),
    Номенклатура_Key: ITEM,
    Количество: quantity,
    Цена: price,
    Сумма: sum,
    СтавкаНДС: rate ? `НДС${rate}` : "БезНДС",
    СуммаНДС: kop((sum * rate) / (included ? 100 + rate : 100)) / 100,
    СчетДоходов_Key: INCOME,
    ...extra,
  };
};
const basis = (n: number, extra: Row = {}): Row => ({
  Ref_Key: g("f", n),
  Number: "0000-1",
  Date: "2026-12-01T10:00:00",
  Posted: true,
  ВидОперации: "Товары",
  Организация_Key: ORG,
  СуммаВключаетНДС: true,
  КурсВзаиморасчетов: 1,
  СчетУчетаРасчетовСКонтрагентом_Key: n === 1 ? A62 : A60,
  Товары: [line(1, 10, 12), line(2, 1, 60)],
  Услуги: [],
  АгентскиеУслуги: [],
  ...extra,
});
const setup = (o: { sale?: Row; buy?: Row; previous?: Row[]; registers?: Record<string, Row[]> } = {}) =>
  mini1C("bp30", { [SALE]: [basis(1, o.sale)], [BUY]: [basis(2, o.buy)], [KR]: o.previous ?? [], [KP]: [] });
const args = (n: number, lines: Row[], extra: Row = {}): Row => ({
  basisRef: g("f", n),
  reason: "agreement",
  date: "2026-12-20",
  lines,
  ...extra,
});

describe("корректировка в Бухгалтерии", () => {
  it("документ хранит все строки: «до» — как в основании, новое — по цене и ставке, итог — сумма новых", async () => {
    const cases = [
      [1, 1, 1000],
      [3, 0.07, 19.99],
      [7, 1234.56, 1111.11],
      [2, 100, 0],
    ] as const;
    for (const included of [true, false])
      for (const mode of ["price", "quantity"] as const) {
        const all = [22, 20, 10, 7, 5, 0].flatMap((rate) => cases.map((c) => [rate, ...c] as const));
        const old = all.map(([rate, q, was], i) => line(i + 1, q, was, rate, included));
        const s = setup({ sale: { СуммаВключаетНДС: included, Товары: old } });
        const p = await s.call(
          NAME,
          args(
            1,
            all.map(([, , , v], i) => ({ lineNumber: i + 1, [mode]: v })),
          ),
        );
        expect(p.isError, p.text).toBe(false);
        let total = 0;
        all.forEach(([rate, q, was, v], i) => {
          const r = p.payload["Товары"]![i]!;
          const where = `${rate}% ${included} ${mode} ${v}`;
          const want = mode === "price" ? q * v : v * was;
          expect(Math.abs(Number(r["Сумма"]) - want), where).toBeLessThan(0.0051);
          expect(
            Math.abs(Number(r["СуммаНДС"]) - (Number(r["Сумма"]) * rate) / (included ? 100 + rate : 100)),
            where,
          ).toBeLessThan(0.0051);
          for (const k of ["Количество", "Цена", "Сумма", "СуммаНДС"])
            for (const w of ["ДоИзменения", "ДоКорректировки"]) expect(r[k + w], where + k).toBe(old[i]![k]);
          total += kop(r["Сумма"]) + (included ? 0 : kop(r["СуммаНДС"]));
        });
        expect(kop(p.payload["СуммаДокумента"])).toBe(total);
        expect(s.fake.violations).toEqual([]);
      }
  });

  it("неизменённые строки, счета и связь с основанием переносятся; номенклатура товара — с типом", async () => {
    const s = setup();
    const p = await s.run(NAME, args(1, [{ lineNumber: 1, price: 15 }]));
    expect(p.isError, p.text).toBe(false);
    const body = s.writes.find((w) => w.set === KR)!.body as Row & Record<string, Row[]>;
    expect(body).toMatchObject({
      Posted: false,
      ВидОперации: "СогласованноеИзменение",
      ДокументРеализации: g("f", 1),
      ДокументРеализации_Type: `StandardODATA.${SALE}`,
      СчетУчетаРасчетовСКонтрагентом_Key: A62,
      КорректироватьБУиНУ: true,
      КорректироватьНДС: true,
      СуммаДокумента: 210,
    });
    expect(body["Товары"]).toHaveLength(2);
    expect(body["Товары"]![1]).toMatchObject({
      Номенклатура: ITEM,
      Номенклатура_Type: "StandardODATA.Catalog_Номенклатура",
      ЕстьВДокументеРеализации: true,
      СчетДоходов_Key: INCOME,
      Сумма: 60,
      СуммаДоИзменения: 60,
    });
    expect(p.notes).toContain("Сумма меняется на 30.");
    expect(s.fake.violations).toEqual([]);
  });

  it("поступление: свой документ, количество меняется; исправление ошибки — с номером", async () => {
    const s = setup();
    const p = await s.call(NAME, args(2, [{ lineNumber: 1, quantity: 9 }], { reason: "mistake" }));
    expect(p.sc["willCreate"], p.text).toBe(KP);
    expect(p.payload).toMatchObject({
      ВидОперации: "ИсправлениеОшибки",
      НомерИсправления: 1,
      ДокументПоступления: g("f", 2),
      СуммаДокумента: 168,
    });
  });

  it("товары и услуги вместе: без section — вопрос, с ней — нужная таблица", async () => {
    const o = {
      sale: { Услуги: [line(1, 1, 500, 0, true, { Номенклатура_Key: SERVICE, Содержание: "Наладка" })] },
    };
    const ask = await setup(o).call(NAME, args(1, [{ lineNumber: 1, price: 400 }]));
    expect(ask.text).toContain("укажите section");
    const p = await setup(o).call(NAME, args(1, [{ lineNumber: 1, section: "services", price: 400 }]));
    expect(p.payload["Услуги"]![0]).toMatchObject({
      Сумма: 400,
      СуммаДоИзменения: 500,
      СодержаниеДоИзменения: "Наладка",
    });
    expect(p.payload["Товары"]![0]).toMatchObject({ Сумма: 120, СуммаДоИзменения: 120 });
  });

  it.each([
    ["не проведено", { Posted: false }, {}, "не проведено"],
    ["агентские услуги", { АгентскиеУслуги: [{ LineNumber: "1" }] }, {}, "агентские услуги"],
    [
      "другая операция",
      { ВидОперации: "ОтгрузкаБезПереходаПраваСобственности" },
      {},
      "только товары и услуги",
    ],
    [
      "розничная сумма",
      { Товары: [line(1, 10, 12, 20, true, { СуммаВРознице: 200 })] },
      {},
      "розничные суммы",
    ],
    ["акциз", { Товары: [line(1, 10, 12, 20, true, { СуммаАкциза: 50 })] }, {}, "акциз"],
    ["нет строк", { Товары: [] }, {}, "нет строк товаров и услуг"],
    ["валюта", { КурсВзаиморасчетов: 90 }, {}, "в валюте"],
    ["прошлый год", { Date: "2025-12-31T10:00:00" }, {}, "прошлого года"],
    ["дата раньше документа", {}, { date: "2026-11-30" }, "раньше документа"],
    ["сумма не из цены", { Товары: [line(1, 10, 12, 20, true, { Сумма: 90 })] }, {}, "не равна количеству"],
    ["НДС не по ставке", { Товары: [line(1, 10, 12, 20, true, { СуммаНДС: 3 })] }, {}, "не по её ставке"],
    [
      "неизвестная ставка",
      { Товары: [line(1, 10, 12, 20, true, { СтавкаНДС: "НДС99" })] },
      {},
      "не распознана",
    ],
    ["значение то же", {}, { lines: [{ lineNumber: 1, price: 12 }] }, "не изменилось"],
    [
      "строка дважды",
      {},
      {
        lines: [
          { lineNumber: 1, price: 1 },
          { lineNumber: 1, price: 2 },
        ],
      },
      "дважды",
    ],
    ["нет такой строки", {}, { lines: [{ lineNumber: 9, price: 1 }] }, "в документе строк 2"],
  ])("отказ: %s", async (_, sale, extra, text) => {
    const s = setup({ sale });
    const p = await s.call(NAME, args(1, [{ lineNumber: 1, price: 15 }], extra));
    expect(p.isError).toBe(true);
    expect(p.text).toContain(text);
    expect(s.writes).toEqual([]);
  });

  it("дата — день документа: корректировка встаёт сразу после него", async () => {
    const p = await setup().call(NAME, args(1, [{ lineNumber: 1, price: 15 }], { date: "2026-12-01" }));
    expect(p.payload["Date"], p.text).toBe("2026-12-01T10:00:00");
  });

  it("прежняя цена 0, новая с НДС — НДС корректируется", async () => {
    const s = setup({ sale: { Товары: [line(1, 10, 0)] } });
    const p = await s.call(NAME, args(1, [{ lineNumber: 1, price: 12 }]));
    expect(p.payload["КорректироватьНДС"], p.text).toBe(true);
    expect(p.notes).toContain("счёт-фактуру");
  });

  it("корректировка уже есть — отказ с её номером", async () => {
    const previous = [
      {
        Ref_Key: g("d", 1),
        Number: "К-7",
        Date: "2026-12-10T00:00:00",
        DeletionMark: false,
        ДокументРеализации: g("f", 1),
      },
    ];
    const p = await setup({ previous }).call(NAME, args(1, [{ lineNumber: 1, price: 15 }]));
    expect(p.text).toContain("уже есть корректировка № К-7");
  });
});

describe("сверка проводок корректировки", () => {
  const REG = "AccountingRegister_Хозрасчетный_RecordType";
  const posting = (dr: string, cr: string, amount: number): Row => ({
    Recorder: g("d", 1),
    Recorder_Type: `StandardODATA.${KR}`,
    LineNumber: "1",
    Period: "2026-12-20T00:00:00",
    Active: true,
    AccountDr_Key: dr,
    AccountCr_Key: cr,
    Организация_Key: ORG,
    Сумма: amount,
  });
  const check = (set: string, rows: Row[], post = true, doc: Row = {}, base: Row = {}) => {
    const s = mini1C("bp30", {
      [SALE]: [basis(1, base)],
      [BUY]: [basis(2, base)],
      [set]: [
        {
          Ref_Key: g("d", 1),
          Date: "2026-12-20T00:00:00",
          Posted: post,
          СуммаВключаетНДС: true,
          КорректироватьБУиНУ: true,
          ...(set === KR
            ? {
                СчетУчетаРасчетовСКонтрагентом_Key: A62,
                ДокументРеализации: g("f", 1),
                ДокументРеализации_Type: `StandardODATA.${SALE}`,
              }
            : { ДокументПоступления: g("f", 2), ДокументПоступления_Type: `StandardODATA.${BUY}` }),
          Товары: [{ Сумма: 90, СуммаДоИзменения: 120 }],
          Услуги: [],
          ...doc,
        },
      ],
      ChartOfAccounts_Хозрасчетный: [
        [A62, "62.01"],
        [g("7", 622), "62.02"],
        [A60, "60.01"],
        [INCOME, "90.01.1"],
      ].map(([Ref_Key, Code]) => ({ Ref_Key, Code, Description: String(Code), Parent_Key: EMPTY })),
      [REG]: rows,
      AccountingRegister_Хозрасчетный: rows,
    });
    rows.forEach((r, i) =>
      Object.assign(r, { Recorder_Type: `StandardODATA.${set}`, LineNumber: String(i + 1) }),
    );
    return verifyAccountingCorrection(s.fake.ctx.db(), set, g("d", 1), post);
  };

  it("уменьшение продажи: сторно и перенос на аванс внутри счёта — сошлось", async () => {
    const r = await check(KR, [posting(A62, INCOME, -30), posting(A62, g("7", 622), 30)]);
    expect(r, JSON.stringify(r)).toMatchObject({
      movementsVerified: true,
      movements: { expected: -30, found: -30 },
    });
  });
  it("поступление: счёт расчётов — из основания, долг поставщику — по кредиту", async () => {
    expect(await check(KP, [posting(INCOME, A60, -30)])).toMatchObject({ movementsVerified: true });
  });
  it("разница не та — verified: false; после отмены проводок быть не должно", async () => {
    expect(await check(KR, [posting(A62, INCOME, 30)])).toMatchObject({
      movementsVerified: false,
      verified: false,
    });
    expect(await check(KR, [], false)).toMatchObject({ movementsVerified: true });
    expect(await check(KR, [posting(A62, INCOME, 30)], false)).toMatchObject({ movementsVerified: false });
  });

  // Заведённую в 1С корректировку, которую коннектор сам не посчитал бы, он и не судит (ревью 24.12).
  it.each([
    ["агентские услуги", { АгентскиеУслуги: [{ Сумма: 400, СуммаДоИзменения: 500 }], Товары: [] }, {}],
    ["валюта", {}, { КурсВзаиморасчетов: 80 }],
    ["розничные суммы", {}, { Товары: [{ СуммаВРознице: 200 }] }],
    ["только печатная форма, без учёта", { КорректироватьБУиНУ: false }, {}],
    ["основание — другая корректировка", { ДокументРеализации_Type: `StandardODATA.${KR}` }, {}],
  ])("не наш случай — без суждения: %s", async (_, doc, base) => {
    expect(await check(KR, [posting(A62, INCOME, -999)], true, doc, base)).toBeUndefined();
  });
});
