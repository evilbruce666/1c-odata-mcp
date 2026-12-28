import { afterEach, describe, expect, it, vi } from "vitest";
import { g, mini1C, type Row } from "./helpers/mini-1c.js";
import type { FakeSchema } from "./helpers/fake-1c.js";

/**
 * write.counterparty.create_reconciliation_act — акт сверки Бухгалтерии: строки и сальдо те же, что в
 * get_reconciliation; отказы — до записи. Сальдо в поддельной 1С одно на начало и конец, поэтому движения удачных
 * случаев в сумме дают ноль.
 */
afterEach(() => vi.unstubAllGlobals());

const TOOL = "write.counterparty.create_reconciliation_act";
const ACT = "Document_АктСверкиВзаиморасчетов";
const SALES = "Document_РеализацияТоваровУслуг";
const PURCHASE = "Document_ПоступлениеТоваровУслуг";
const BANK_IN = "Document_ПоступлениеНаРасчетныйСчет";
const CHART = "ChartOfAccounts_Хозрасчетный";
const BALANCE = "AccountingRegister_Хозрасчетный/Balance";
const MOVES = "AccountingRegister_Хозрасчетный/RecordsWithExtDimensions";

const ORG = g("a", 1);
const CP = g("a", 2);
const CONTRACT = g("a", 3);
const OTHER = g("a", 4);
const RUB = g("a", 5);
const SIGNER = g("a", 6);
const SALE = g("b", 1);
const PAY = g("b", 2);
const BUY = g("b", 3);
const OUT = g("b", 4);

const CODES = ["51", "60", "60.01", "62", "62.01", "76", "90.01.1"];
const acc = (code: string) => g("c", CODES.indexOf(code));

const move = (
  recorder: string,
  set: string,
  dr: string,
  cr: string,
  sum: number,
  day: string,
  contract: string | null = CONTRACT,
): Row => ({
  Period: `${day}T12:00:00`,
  Recorder: recorder,
  Recorder_Type: `StandardODATA.${set}`,
  LineNumber: "1",
  Active: true,
  AccountDr_Key: acc(dr),
  AccountCr_Key: acc(cr),
  Сумма: sum,
  // Аналитика — на той стороне, где счёт расчётов.
  ...Object.fromEntries(
    [dr, cr].flatMap((code, side) => {
      if (!/^(60|62|76)/.test(code)) return [];
      const s = side ? "Cr" : "Dr";
      return [
        [`ExtDimension${s}1`, CP],
        [`ExtDimension${s}1_Type`, "StandardODATA.Catalog_Контрагенты"],
        ...(contract
          ? [
              [`ExtDimension${s}2`, contract],
              [`ExtDimension${s}2_Type`, "StandardODATA.Catalog_ДоговорыКонтрагентов"],
            ]
          : []),
      ];
    }),
  ),
});

/** Продажа и оплата покупателя, поступление и оплата поставщику: обороты в сумме ноль. */
const MOVEMENTS = [
  move(SALE, SALES, "62.01", "90.01.1", 1000, "2026-09-01"),
  move(PAY, BANK_IN, "51", "62.01", 1000, "2026-09-02"),
  move(BUY, PURCHASE, "51", "60.01", 300, "2026-09-03"),
  move(OUT, "Document_СписаниеСРасчетногоСчета", "60.01", "51", 300, "2026-09-04"),
];

const balance = (dr: number, cr = 0): Row => ({
  Account_Key: acc("62.01"),
  ExtDimension1: CP,
  ExtDimension2: CONTRACT,
  Организация_Key: ORG,
  СуммаBalanceDr: dr,
  СуммаBalanceCr: cr,
});

interface Options {
  moves?: Row[];
  balance?: Row[];
  acts?: Row[];
  schema?: FakeSchema;
  onSave?: (set: string, body: Row) => Row;
}

function setup(o: Options = {}) {
  return mini1C(
    o.schema ?? "bp30",
    {
      Catalog_Организации: [{ Ref_Key: ORG, Description: "Ромашка" }],
      Catalog_Контрагенты: [{ Ref_Key: CP, Description: "Василёк" }],
      Catalog_ДоговорыКонтрагентов: [
        { Ref_Key: CONTRACT, Description: "Основной", Owner_Key: CP },
        { Ref_Key: OTHER, Description: "Чужой", Owner_Key: OTHER },
      ],
      Catalog_Валюты: [{ Ref_Key: RUB, Code: "643" }],
      [CHART]: CODES.map((Code) => ({ Ref_Key: acc(Code), Code, Description: Code })),
      [SALES]: [{ Ref_Key: SALE, Number: "0000-000012", Date: "2026-09-01T12:00:00" }],
      [PURCHASE]: [
        {
          Ref_Key: BUY,
          Number: "0000-000003",
          Date: "2026-09-03T12:00:00",
          НомерВходящегоДокумента: "77/П",
          ДатаВходящегоДокумента: "2026-08-30T00:00:00",
        },
      ],
      [BANK_IN]: [
        {
          Ref_Key: PAY,
          Number: "0000-000005",
          Date: "2026-09-02T12:00:00",
          НомерВходящегоДокумента: "410",
          ДатаВходящегоДокумента: "0001-01-01T00:00:00",
        },
      ],
      [ACT]: o.acts ?? [],
    },
    { [MOVES]: o.moves ?? MOVEMENTS, [BALANCE]: o.balance ?? [balance(500)] },
    o.onSave,
  );
}

const args = { counterpartyRef: CP, from: "2026-09-01", to: "2026-09-30" };

describe("акт сверки: что записывается", () => {
  it("строки по документам: подписи, входящий номер поставщика, сальдо на начало, счета 60/62/76", async () => {
    const m = setup();
    const r = await m.run(TOOL, { ...args, comment: "за сентябрь" });
    expect(r.isError, r.text.slice(0, 500)).toBeFalsy();
    const written = m.writes.filter((w) => w.set === ACT);
    expect(written).toHaveLength(1);
    const body = written[0]!.body;
    expect(body).toMatchObject({
      Posted: false,
      Организация_Key: ORG,
      Контрагент_Key: CP,
      ВалютаДокумента_Key: RUB,
      ДатаНачала: "2026-09-01T00:00:00",
      ДатаОкончания: "2026-09-30T00:00:00",
      ОстатокНаНачало: 500,
      Комментарий: "за сентябрь",
    });
    const rows = body["ПоДаннымОрганизации"] as Row[];
    expect(rows.map((x) => [x["Представление"], x["Дебет"], x["Кредит"]])).toEqual([
      ["Продажа (12 от 01.09.2026)", 1000, undefined],
      // Дата входящего документа пустая — остаётся наш номер.
      ["Оплата (5 от 02.09.2026)", undefined, 1000],
      ["Приход (77/П от 30.08.2026)", undefined, 300],
      ["Оплата (04.09.2026)", 300, undefined],
    ]);
    expect(rows[0]).toMatchObject({
      LineNumber: 1,
      Договор_Key: CONTRACT,
      Документ: SALE,
      Документ_Type: `StandardODATA.${SALES}`,
      Дата: "2026-09-01T00:00:00",
    });
    expect((body["СписокСчетов"] as Row[]).map((x) => x["Счет_Key"]).sort()).toEqual(
      ["60", "62", "76"].map(acc).sort(),
    );
    expect(body).not.toHaveProperty("ПоДаннымКонтрагента");
    expect(body).not.toHaveProperty("ДоговорКонтрагента_Key");
    expect(body).not.toHaveProperty("ПредставительОрганизации_Key");
    expect(r.notes).not.toContain("1С сохранила строк");
    expect(m.fake.violations).toEqual([]);
  });

  it("предпросмотр называет сальдо и ничего не пишет; долг в пользу контрагента — со знаком минус", async () => {
    const m = setup({ balance: [balance(0, 200)] });
    const p = await m.call(TOOL, args);
    expect(p.isError, p.text.slice(0, 500)).toBeFalsy();
    expect(p.payload["ОстатокНаНачало"]).toBe(-200);
    expect(p.notes).toContain("на начало 200 в пользу контрагента");
    expect(p.notes).toContain("Данные контрагента не заполнены");
    expect(m.writes).toEqual([]);
  });

  it("mirror — данные контрагента зеркально: дебет и кредит, сальдо с обратным знаком", async () => {
    const m = setup();
    const p = await m.call(TOOL, { ...args, mirror: true });
    expect(p.payload["ОстатокНаНачалоПоДаннымКонтрагента"]).toBe(-500);
    const theirs = p.payload["ПоДаннымКонтрагента"]!;
    expect(theirs.map((x) => [x["Дебет"], x["Кредит"]])).toEqual([
      [undefined, 1000],
      [1000, undefined],
      [300, undefined],
      [undefined, 300],
    ]);
    expect(theirs[0]!["Представление"]).toBe("Продажа (12 от 01.09.2026)");
    expect(p.notes).toContain("сам контрагент их не подтверждал");
  });

  it("представитель и список счетов — как в последнем акте организации", async () => {
    const m = setup({
      acts: [
        {
          Ref_Key: g("d", 1),
          DeletionMark: false,
          Организация_Key: ORG,
          ПредставительОрганизации_Key: SIGNER,
          СписокСчетов: [{ LineNumber: "1", Счет_Key: acc("76"), УчаствуетВРасчетах: false }],
        },
      ],
    });
    const p = await m.call(TOOL, args);
    expect(p.payload["ПредставительОрганизации_Key"]).toBe(SIGNER);
    expect(p.payload["СписокСчетов"]).toEqual([
      { LineNumber: 1, Счет_Key: acc("76"), УчаствуетВРасчетах: false },
    ]);
  });

  it("по договору: ссылка договора в шапке, чужие обороты не входят", async () => {
    const m = setup({
      moves: [...MOVEMENTS, move(g("b", 9), SALES, "62.01", "90.01.1", 55, "2026-09-05", null)],
    });
    const p = await m.call(TOOL, { ...args, contractRef: CONTRACT });
    expect(p.isError, p.text.slice(0, 500)).toBeFalsy();
    expect(p.payload["ДоговорКонтрагента_Key"]).toBe(CONTRACT);
    expect(p.payload["ПоДаннымОрганизации"]).toHaveLength(4);
  });

  it("только остаток без движений — акт с пустыми строками, а не отказ", async () => {
    const m = setup({ moves: [] });
    const p = await m.call(TOOL, args);
    expect(p.isError, p.text.slice(0, 500)).toBeFalsy();
    expect(p.payload["ОстатокНаНачало"]).toBe(500);
    expect(p.payload["ПоДаннымОрганизации"]).toEqual([]);
  });

  it("1С сохранила не все строки — об этом сказано после записи", async () => {
    const m = setup({
      onSave: (_, body) => ({
        ...body,
        ПоДаннымОрганизации: (body["ПоДаннымОрганизации"] as Row[]).slice(1),
      }),
    });
    const r = await m.run(TOOL, args);
    expect(r.notes).toContain("1С сохранила строк 3 из 4");
  });
});

describe("акт сверки: отказы без записи", () => {
  const refused = async (o: Options, over: Row, text: string) => {
    const m = setup(o);
    const r = await m.run(TOOL, { ...args, ...over });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(m.writes).toEqual([]);
    return r;
  };

  it("Розница — отказ", async () => {
    await refused({ schema: "rtl30" }, {}, "В Рознице и УНФ акт сверки");
  });

  it("Управление торговлей — отказ с подсказкой, где взять данные", async () => {
    await refused({ schema: "ut11" }, {}, "get_partner_settlements");
  });

  it("период наоборот и ещё не наступивший конец периода", async () => {
    await refused({}, { from: "2026-09-30", to: "2026-09-01" }, "Период задан наоборот");
    await refused({}, { to: "2099-01-01" }, "ещё не наступил");
  });

  it("договор другого контрагента или несуществующий", async () => {
    await refused({}, { contractRef: OTHER }, "другого контрагента");
    await refused({}, { contractRef: g("e", 1) }, "не найден");
  });

  it("нет ни движений, ни остатков", async () => {
    await refused({ moves: [], balance: [] }, {}, "сверять нечего");
  });

  it("строки не сходятся с регистром", async () => {
    await refused({ moves: MOVEMENTS.slice(0, 1) }, {}, "не совпало с регистром");
  });

  it("строк больше тысячи — просит сузить период", async () => {
    const many = Array.from({ length: 1000 }, (_, i) =>
      move(g("f", i), SALES, "62.01", "90.01.1", 1, "2026-09-05"),
    );
    many.push(move(PAY, BANK_IN, "51", "62.01", 1000, "2026-09-06"));
    await refused({ moves: many }, {}, "В акте 1001 строк");
  });

  it("документ акта не в «Составе OData»", async () => {
    const m = setup();
    const published = m.fake.conn.available.bind(m.fake.conn);
    m.fake.conn.available = async () => new Set([...(await published())].filter((n) => n !== ACT));
    const r = await m.run(TOOL, args);
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Акт сверки расчётов с контрагентом");
    expect(m.writes).toEqual([]);
  });
});
