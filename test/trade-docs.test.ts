import { afterEach, describe, expect, it, vi } from "vitest";
import { actRow } from "../src/tools/reconciliation-act.js";
import { verifyTradeAdvance } from "../src/tools/trade-advance.js";
import { verifyTradeCorrection } from "../src/tools/trade-correction.js";
import { expectedStockMoves } from "../src/tools/trade-warehouse.js";
import { g, mini1C, type Row } from "./helpers/mini-1c.js";

/**
 * Внутреннее потребление, авансовый отчёт и корректировки в УТ и КА, акт сверки в Бухгалтерии. Все проведены на живых
 * УТ 11.5 и КА 2.6, движения совпали с документами, созданными в 1С (24.12.2026).
 */
afterEach(() => vi.unstubAllGlobals());

const [ORG, WH, ITEM, ITEM2, EXP, EXP2] = [g("b", 1), g("a", 1), g("c", 1), g("c", 2), g("e", 8), g("e", 9)];
const [RUB, NOVAT, VAT20, PERSON] = [g("a", 9), g("8", 1), g("8", 2), g("9", 1)];
const tables = (extra: Record<string, Row[]> = {}): Record<string, Row[]> => ({
  Catalog_Организации: [{ Ref_Key: ORG, Description: "ТЕСТ", Code: "1", DeletionMark: false }],
  Catalog_Склады: [{ Ref_Key: WH, Description: "Основной", Code: "1", IsFolder: false, DeletionMark: false }],
  Catalog_Валюты: [{ Ref_Key: RUB, Description: "RUB", Code: "643", DeletionMark: false }],
  Catalog_ФизическиеЛица: [{ Ref_Key: PERSON, Description: "Петров", Code: "1", DeletionMark: false }],
  Catalog_СтавкиНДС: [
    { Ref_Key: NOVAT, Description: "Без НДС", DeletionMark: false },
    { Ref_Key: VAT20, Description: "20%", DeletionMark: false },
  ],
  ChartOfCharacteristicTypes_СтатьиРасходов: [
    { Ref_Key: EXP, Description: "Хозрасходы", Code: "1", DeletionMark: false },
    { Ref_Key: EXP2, Description: "Связь", Code: "2", DeletionMark: false },
  ],
  ...extra,
});

describe.each(["ut11", "ka26"] as const)("%s: внутреннее потребление", (schema) => {
  const NAME = "write.warehouse.create_requisition";
  const SET = "Document_ВнутреннееПотребление";
  const args = {
    warehouse: "Основной",
    expenseItem: "Хозрасходы",
    lines: [{ nomenclatureRef: ITEM, quantity: 3 }],
  };
  it("статья — в каждой строке, НДС — как в последнем документе, запросы по схеме", async () => {
    const s = mini1C(
      schema,
      tables({
        [SET]: [
          {
            Ref_Key: g("1", 1),
            Number: "7",
            Date: "2026-11-01T00:00:00",
            Posted: true,
            DeletionMark: false,
            Организация_Key: ORG,
            ПотреблениеДляДеятельности: "ПродажаНеОблагаетсяНДС",
          },
        ],
      }),
    );
    const r = await s.run(NAME, args);
    expect(r.isError, r.text).toBe(false);
    expect(s.writes[0]).toMatchObject({
      set: SET,
      body: {
        ХозяйственнаяОперация: "СписаниеТоваровПоТребованию",
        ПотреблениеДляДеятельности: "ПродажаНеОблагаетсяНДС",
        Склад_Key: WH,
        Товары: [{ Номенклатура_Key: ITEM, Количество: 3, КоличествоУпаковок: 3, СтатьяРасходов: EXP }],
      },
    });
    expect(s.fake.violations).toEqual([]);
  });
  it.each([
    [{ ...args, expenseItem: undefined }, "нужна статья расходов"],
    [{ ...args, expenseAccount: "26" }, "уберите expenseAccount"],
  ])("отказ: %#", async (a, text) => {
    const s = mini1C(schema, tables());
    expect((await s.call(NAME, a)).text).toContain(text);
    expect(s.writes).toEqual([]);
  });
  it("новая строка берёт статью прежних; разные статьи — отказ", async () => {
    const doc = (second: string): Row => ({
      Ref_Key: g("1", 2),
      Posted: false,
      DataVersion: "v",
      Товары: [EXP, second].map((e, i) => ({
        LineNumber: String(i + 1),
        Номенклатура_Key: ITEM,
        Количество: 1,
        СтатьяРасходов: e,
        СтатьяРасходов_Type: "T",
      })),
    });
    const add = { entitySet: SET, ref: g("1", 2), line: { nomenclatureRef: ITEM2, quantity: 2, price: 1 } };
    const p = await mini1C(schema, tables({ [SET]: [doc(EXP)] })).call(
      "write.document.add_document_line",
      add,
    );
    expect(((p.sc["fields"] as Row)["Товары"] as Row[])[2], p.text).toMatchObject({
      Номенклатура_Key: ITEM2,
      СтатьяРасходов: EXP,
    });
    expect(
      (await mini1C(schema, tables({ [SET]: [doc(EXP2)] })).call("write.document.add_document_line", add))
        .text,
    ).toContain("разные статьи расходов");
  });
});
it("внутреннее потребление ждёт расход со склада", () => {
  expect(
    expectedStockMoves("consumption", {
      Склад_Key: WH,
      Товары: [{ Номенклатура_Key: ITEM, Количество: 2 }],
    } as never),
  ).toEqual([expect.objectContaining({ direction: "Expense", warehouse: WH, quantity: 2 })]);
});
it("Бухгалтерия: expenseItem и характеристика — отказ, счёт обязателен", async () => {
  const s = mini1C("bp30", tables());
  const lines = [{ nomenclatureRef: ITEM, quantity: 1 }];
  const call = async (a: Row) => (await s.call("write.warehouse.create_requisition", a)).text;
  expect(await call({ expenseItem: "x", lines })).toContain("В Бухгалтерии — expenseAccount");
  expect(await call({ lines })).toContain("Укажите expenseAccount");
  expect(await call({ expenseAccount: "26", lines: [{ ...lines[0], characteristicRef: ITEM }] })).toContain(
    "характеристик номенклатуры нет",
  );
});

describe.each(["ut11", "ka26"] as const)("%s: авансовый отчёт", (schema) => {
  const NAME = "write.money.create_advance_report";
  const SET = "Document_АвансовыйОтчет";
  const args = {
    person: "Петров",
    expenses: [
      {
        content: "Такси",
        amount: 120,
        vatRate: "НДС20",
        expenseItem: "Связь",
        documentNumber: "5",
        documentDate: "2026-12-23",
      },
      { content: "Почта", amount: 50.5, expenseItem: "Хозрасходы" },
    ],
  };
  it("утверждён, сумма и НДС, статьи по строкам", async () => {
    const s = mini1C(schema, tables());
    const r = await s.run(NAME, args);
    expect(r.isError, r.text).toBe(false);
    expect(s.writes[0]!.body).toMatchObject({
      ПодотчетноеЛицо_Key: PERSON,
      Статус: "Утвержден",
      СуммаИзрасходовано: 170.5,
      ПрочиеРасходы: [
        {
          Сумма: 120,
          СуммаНДС: 20,
          СтавкаНДС_Key: VAT20,
          СтатьяРасходов: EXP2,
          НомерВходящегоДокумента: "5",
        },
        { Сумма: 50.5, СтавкаНДС_Key: NOVAT, СтатьяРасходов: EXP },
      ],
    });
    expect(s.fake.violations).toEqual([]);
  });
  it.each([
    [{ expenseItem: undefined }, "статью расходов — в строках 1"],
    [{ expenseAccount: "26" }, "expenses[].expenseAccount"],
    [{ nomenclatureRef: ITEM }, "expenses[].nomenclatureRef"],
  ])("отказ: %j", async (extra, text) => {
    const r = await mini1C(schema, tables()).call(NAME, {
      ...args,
      expenses: [{ ...args.expenses[0], ...extra }],
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
  });
  it("правка и копия отказывают: строк этого отчёта коннектор не знает", async () => {
    const s = mini1C(schema, tables({ [SET]: [{ Ref_Key: g("1", 3), Posted: false }] }));
    for (const [n, a] of [
      ["write.entity.update_entity", { fields: { Комментарий: "x" } }],
      ["write.document.copy_document", {}],
    ] as const)
      expect((await s.call(n, { entitySet: SET, ref: g("1", 3), ...a })).isError).toBe(true);
  });
  it("доли копейки: шапка равна сумме строк", async () => {
    const e = { ...args.expenses[1]!, amount: 10.005 };
    const p = await mini1C(schema, tables()).call(NAME, { ...args, expenses: [e, e, e] });
    const rows = p.payload["ПрочиеРасходы"]!.reduce((t, r) => t + Math.round(Number(r["Сумма"]) * 100), 0);
    expect(Math.round(Number(p.payload["СуммаИзрасходовано"]) * 100), p.text).toBe(rows);
  });
  it("проведение без движений: названа причина — статус", async () => {
    const s = mini1C(schema, {
      [SET]: [{ Ref_Key: g("1", 3), Статус: "ВРаботе", СуммаИзрасходовано: 10, ПодотчетноеЛицо_Key: PERSON }],
    });
    const v = await verifyTradeAdvance(s.fake.conn, SET, g("1", 3), true);
    expect(v).toMatchObject({ movementsVerified: false });
    expect(String(v!["note"])).toContain("нужен «Утвержден»");
  });
});

describe("корректировка (УТ)", () => {
  const NAME = "write.document.create_correction";
  const [SALE, BUY, KOR, KORB] = [
    "Document_РеализацияТоваровУслуг",
    "Document_ПриобретениеТоваровУслуг",
    "Document_КорректировкаРеализации",
    "Document_КорректировкаПриобретения",
  ];
  const line = (n: number, price: number, extra: Row = {}): Row => ({
    LineNumber: String(n),
    Номенклатура_Key: ITEM,
    Количество: 10,
    КоличествоУпаковок: 10,
    Цена: price,
    Сумма: price * 10,
    СтавкаНДС_Key: VAT20,
    СуммаНДС: Math.round((price * 1000) / 6) / 100,
    СуммаСНДС: price * 10,
    КодСтроки: String(n),
    ...extra,
  });
  const basis = (n: number, extra: Row = {}): Row => ({
    Ref_Key: g("f", n),
    Number: "Р-1",
    Date: "2026-12-01T10:00:00",
    Posted: true,
    Организация_Key: ORG,
    Валюта_Key: RUB,
    ВалютаВзаиморасчетов_Key: RUB,
    ЦенаВключаетНДС: true,
    НалогообложениеНДС: "ПродажаОблагаетсяНДС",
    СуммаДокумента: 300,
    Товары: [line(1, 12), line(2, 18)],
    ...extra,
  });
  const RATES = [22, 20, 10, 7, 5].map((n) => ({
    Ref_Key: g("8", n),
    Description: `${n}%`,
    ПеречислениеСтавкаНДС: `НДС${n}`,
  }));
  const setup = (o: { sale?: Row; buy?: Row; previous?: Row[] } = {}) =>
    mini1C("ut11", {
      [SALE]: [basis(1, o.sale)],
      [BUY]: [basis(2, o.buy)],
      [KOR]: o.previous ?? [],
      [KORB]: [],
      Catalog_СтавкиНДС: [
        ...RATES,
        { Ref_Key: VAT20, Description: "20%", ПеречислениеСтавкаНДС: "НДС20" },
        { Ref_Key: NOVAT, Description: "Без НДС", ПеречислениеСтавкаНДС: "БезНДС" },
      ],
    });
  const preview = async (o: Parameters<typeof setup>[0], change: Row, n = 1) =>
    setup(o).call(NAME, { basisRef: g("f", n), reason: "mistake", lines: [{ lineNumber: 1, ...change }] });

  // Правило строки — как у всех 45 909 строк продаж копии УТ: упаковки × цена, НДС — процент ставки от новой суммы.
  it("сумма и НДС — от новой цены по ставке, без следов прежнего округления", async () => {
    const cases = [
      [1, 1, 1000],
      [1, 100, 150],
      [1, 33.33, 10000],
      [3, 0.07, 19.99],
      [7, 1234.56, 1111.11],
      [2, 0, 100],
    ] as const;
    const kop = (n: unknown) => Math.round(Number(n) * 100);
    for (const included of [true, false]) {
      const all = [22, 20, 10, 7, 5].flatMap((rate) => cases.map((c) => [rate, ...c] as const));
      const old = all.map(([rate, quantity, was], i) => {
        const sum = kop(quantity * was) / 100;
        const vat = kop((sum * rate) / (included ? 100 + rate : 100)) / 100;
        return line(i + 1, was, {
          Количество: quantity,
          КоличествоУпаковок: quantity,
          Сумма: sum,
          СтавкаНДС_Key: g("8", rate),
          СуммаНДС: vat,
          СуммаСНДС: included ? sum : kop(sum + vat) / 100,
        });
      });
      const p = await setup({ sale: { ЦенаВключаетНДС: included, Товары: old } }).call(NAME, {
        basisRef: g("f", 1),
        reason: "mistake",
        lines: all.map(([, , , price], i) => ({ lineNumber: i + 1, price })),
      });
      expect(p.isError, p.text).toBe(false);
      all.forEach(([rate, quantity, was, price], i) => {
        const [r, d] = [p.payload["Товары"]![i]!, p.payload["Расхождения"]![i]!];
        const where = `${rate}% ${included} ${was}→${price}`;
        const want = quantity * price;
        expect(Math.abs(Number(r["Сумма"]) - want), where).toBeLessThan(0.0051);
        expect(
          Math.abs(Number(r["СуммаНДС"]) - (want * rate) / (included ? 100 + rate : 100)),
          where,
        ).toBeLessThan(0.0051);
        expect(kop(r["СуммаСНДС"]), where).toBe(kop(r["Сумма"]) + (included ? 0 : kop(r["СуммаНДС"])));
        for (const k of ["Сумма", "СуммаНДС", "СуммаСНДС"])
          expect(kop(d[k]), `${where} ${k}`).toBe(kop(r[k]) - kop(old[i]![k]));
      });
    }
  });
  it("цена за упаковку: сумма — от упаковок; дробное количество не округляется до сотых", async () => {
    const pack = line(1, 500, {
      Количество: 100,
      КоличествоУпаковок: 10,
      Сумма: 5000,
      СуммаНДС: 833.33,
      СуммаСНДС: 5000,
    });
    expect((await preview({ sale: { Товары: [pack] } }, { price: 550 })).payload["СуммаДокумента"]).toBe(
      5500,
    );
    const small = line(1, 80, {
      Количество: 0.125,
      КоличествоУпаковок: 0.125,
      Сумма: 10,
      СуммаНДС: 1.67,
      СуммаСНДС: 10,
    });
    const p = await preview({ buy: { Товары: [small] } }, { quantity: 0.375 }, 2);
    expect(p.payload["Товары"]![0], p.text).toMatchObject({ КоличествоУпаковок: 0.375, Сумма: 30 });
    expect(p.payload["Расхождения"]![0]).toMatchObject({ Количество: 0.25, КоличествоУпаковок: 0.25 });
  });
  it.each([
    ["скидка в любой строке", { СуммаРучнойСкидки: 12, Сумма: 108 }, "есть скидки"],
    ["сумма не из цены", { Сумма: 90, СуммаСНДС: 90 }, "не равна количеству"],
    ["НДС не по ставке", { СуммаНДС: 3 }, "не по её ставке"],
    ["неизвестная ставка", { СтавкаНДС_Key: g("8", 77) }, "ставка НДС не распознана"],
  ])("строка, которую правило не воспроизводит, — отказ: %s", async (_, extra, text) => {
    const p = await preview({ sale: { Товары: [line(1, 12, extra)] } }, { price: 15 });
    expect(p.isError).toBe(true);
    expect(p.text).toContain(text);
  });
  it("цена поставщика округлена (сумма отличается на копейку) — не отказ", async () => {
    const p = await preview(
      { buy: { Товары: [line(1, 12, { Сумма: 119.99, СуммаСНДС: 119.99 })] } },
      { price: 15 },
      2,
    );
    expect(p.payload["СуммаДокумента"], p.text).toBe(150);
  });
  it("взаиморасчёты: в «Товарах» пусто, в «Расхождениях» — разница, как пишет 1С", async () => {
    const sale = { Товары: [line(1, 12, { СуммаВзаиморасчетов: 120, СуммаНДСРегл: 20 })] };
    const p = await preview({ sale }, { price: 15 });
    expect(p.payload["Товары"]![0]).not.toHaveProperty("СуммаВзаиморасчетов");
    expect(p.payload["Товары"]![0]).not.toHaveProperty("СуммаНДСРегл");
    expect(p.payload["Расхождения"]![0]).toMatchObject({ СуммаВзаиморасчетов: 30 });
  });

  it("цена: все строки в «Товарах», в «Расхождениях» — изменённые с разницей и знаком", async () => {
    const s = setup();
    const r = await s.run(NAME, {
      basisRef: g("f", 1),
      reason: "agreement",
      lines: [
        { lineNumber: 1, price: 15 },
        { lineNumber: 2, price: 12 },
      ],
    });
    expect(r.isError, r.text).toBe(false);
    const d = s.writes[0]!.body as Row & { Товары: Row[]; Расхождения: Row[] };
    expect(s.writes[0]!.set).toBe(KOR);
    expect(d).toMatchObject({
      ДокументОснование: g("f", 1),
      Организация_Key: ORG,
      СуммаДокумента: 270,
      ВидКорректировки: "КорректировкаПоСогласованиюСторон",
    });
    expect(d.Товары.map((t) => [t["Цена"], t["СуммаСНДС"], t["СуммаНДС"]])).toEqual([
      [15, 150, 25],
      [12, 120, 20],
    ]);
    expect(
      d.Расхождения.map((t) => [t["ВариантОтражения"], t["СуммаСНДС"], t["СуммаНДС"], t["КодСтроки"]]),
    ).toEqual([
      ["УвеличитьРеализацию", 30, 5, "1"],
      ["УменьшитьРеализацию", -60, -10, "2"],
    ]);
    expect(s.fake.violations).toEqual([]);
  });

  it("закупка: количество меняет и склад", async () => {
    const p = await setup().call(NAME, {
      basisRef: g("f", 2),
      reason: "mistake",
      lines: [{ lineNumber: 1, quantity: 7 }],
    });
    expect(p.sc["willCreate"], p.text).toBe(KORB);
    expect(p.payload["Расхождения"]).toEqual([
      expect.objectContaining({
        ВариантОтражения: "УменьшитьЗакупкуУменьшитьСкладскиеОстатки",
        Количество: -3,
        КоличествоУпаковок: -3,
        СуммаСНДС: -36,
      }),
    ]);
    expect(p.payload["СуммаДокумента"]).toBe(264);
  });

  it("вторая корректировка считается от первой", async () => {
    const previous = [
      {
        Ref_Key: g("9", 1),
        Number: "К-1",
        Date: "2026-12-05T00:00:00",
        Posted: true,
        ДокументОснование: g("f", 1),
        Товары: [line(1, 15), line(2, 18)],
      },
    ];
    const p = await setup({ previous }).call(NAME, {
      basisRef: g("f", 1),
      reason: "agreement",
      lines: [{ lineNumber: 1, price: 16 }],
    });
    expect((p.payload["Расхождения"] as Row[])[0]!["СуммаСНДС"], p.text).toBe(10);
    expect(p.notes).toContain("новая считается от неё");
  });

  it.each([
    [{ lines: [{ lineNumber: 1, quantity: 5 }] }, {}, "возвратом"],
    [{ lines: [{ lineNumber: 3, price: 5 }] }, {}, "строк 2"],
    [{ lines: [{ lineNumber: 1, price: 12 }] }, {}, "не изменилось"],
    [{ lines: [{ lineNumber: 1 }] }, {}, "одно из двух"],
    [{ lines: [{ lineNumber: 1, price: 5 }], date: "2026-11-01" }, {}, "раньше документа"],
    [{ lines: [{ lineNumber: 1, price: 5 }] }, { Posted: false }, "не проведено"],
    [{ lines: [{ lineNumber: 1, price: 5 }] }, { ВалютаВзаиморасчетов_Key: g("a", 8) }, "оформите в 1С"],
  ])("отказ без записи: %j", async (a, sale, text) => {
    const s = setup({ sale });
    const r = await s.call(NAME, { basisRef: g("f", 1), reason: "agreement", ...a });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(s.writes).toEqual([]);
  });

  it("проведение: уменьшение 1С пишет обратной стороной — сверяется разница", async () => {
    const doc = { Ref_Key: g("9", 2), Расхождения: [{ СуммаСНДС: 30 }, { СуммаСНДС: -60 }] };
    const R = "AccumulationRegister_РасчетыСКлиентами";
    const check = async (rows: Row[]) =>
      verifyTradeCorrection(
        mini1C("ut11", { [KOR]: [doc] }, { [`${R}|${g("9", 2)}`]: rows }).fake.conn,
        KOR,
        g("9", 2),
        true,
      );
    expect(
      await check([
        { RecordType: "Receipt", Сумма: 30 },
        { RecordType: "Expense", Сумма: 60 },
      ]),
    ).toMatchObject({ movementsVerified: true });
    expect(await check([{ RecordType: "Receipt", Сумма: 30 }])).toMatchObject({ movementsVerified: false });
  });

  it("Розница — отказ", async () => {
    expect(
      (
        await mini1C("rtl30", {}).call(NAME, {
          basisRef: g("f", 1),
          reason: "mistake",
          lines: [{ lineNumber: 1, price: 1 }],
        })
      ).text,
    ).toContain("В Рознице и УНФ корректировку коннектор не создаёт");
  });
});

describe("акт сверки: строка", () => {
  it.each([
    [
      { date: "2026-12-01", document: "РеализацияТоваровУслуг", printNumber: "12", debit: 5 },
      "Продажа (12 от 01.12.2026)",
    ],
    [
      {
        date: "2026-12-01",
        document: "ПоступлениеТоваровУслуг",
        printNumber: "А-7",
        printDate: "2026-11-30",
        credit: 5,
      },
      "Приход (А-7 от 30.11.2026)",
    ],
    [
      { date: "2026-12-01", document: "СписаниеСРасчетногоСчета", printNumber: "3", debit: 5 },
      "Оплата (3 от 01.12.2026)",
    ],
    [{ date: "2026-12-01", document: "РеализацияТоваровУслуг", credit: 5 }, "Приход (01.12.2026)"],
  ])("%j", (l, text) => {
    expect(actRow(l, 0)).toMatchObject({ LineNumber: 1, Представление: text });
  });
  it.each(["ut11", "ka26", "rtl30"] as const)("%s — отказ с заменой", async (schema) => {
    const r = await mini1C(schema, {}).call("write.counterparty.create_reconciliation_act", {
      counterpartyRef: ITEM,
      from: "2026-10-01",
      to: "2026-11-30",
    });
    expect(r.isError).toBe(true);
    expect(r.text).toMatch(/создайте его там|не создаёт/);
  });
});
