import { afterEach, describe, expect, it, vi } from "vitest";
import { splitReward, verifyTradeReport } from "../src/tools/commission.js";
import { EMPTY, g, mini1C, type Row } from "./helpers/mini-1c.js";

/**
 * Агентская схема. Метрика приёмки: в отчёт попадает ровно то, что продано без отчёта; вознаграждение сходится до копейки;
 * чужие договоры и соглашения не подставляются. Устройство документов — как у рабочей БП 3.0 (2005 отчётов) и живых КА 2.6
 * и УТ 11.5, где отчёты проведены и сверены (24.12.2026).
 */
afterEach(() => vi.unstubAllGlobals());

const [ORG, BUYER, PR, PR2, C1, C2] = [g("b", 1), g("e", 1), g("e", 2), g("e", 3), g("c", 1), g("c", 2)];
const [SRV, SRV2, FEE, GROUP, RUB] = [g("d", 1), g("d", 2), g("d", 3), g("1", 1), g("a", 9)];
const [A62, A76, A90, A903] = [g("7", 1), g("7", 2), g("7", 3), g("7", 4)];
const SALE = "Document_РеализацияТоваровУслуг";
const REPORT = "Document_ОтчетКомитентуОПродажах";
const PENDING = "read.analytics.get_commission_pending";
const CREATE = "write.sales.create_commission_report";

const row = (principal: string, contract: string, item: string, sum: number): Row => ({
  Номенклатура_Key: item,
  Контрагент_Key: principal,
  ДоговорКонтрагента_Key: contract,
  Количество: 1,
  Цена: sum,
  Сумма: sum,
  СтавкаНДС: "БезНДС",
  Содержание: "Перевозка",
});
const sale = (n: number, day: string, rows: Row[]): Row => ({
  Ref_Key: g("f", n),
  Number: `00-${n}`,
  Date: `${day}T10:00:00`,
  Posted: true,
  ВидОперации: "ПродажаКомиссия",
  Организация_Key: ORG,
  Контрагент_Key: BUYER,
  АгентскиеУслуги: rows,
});
const report = (principal: string, rows: Array<[sale: number, item: string, sum: number]>): Row => ({
  Ref_Key: g("9", rows[0]![0]),
  Date: "2026-11-30T00:00:00",
  Posted: true,
  Организация_Key: ORG,
  Контрагент_Key: principal,
  УслугаПоВознаграждению_Key: FEE,
  СчетУчетаРасчетовСКонтрагентом_Key: A62,
  СчетУчетаРасчетовПоАвансам_Key: A76,
  СчетДоходов_Key: A90,
  СчетУчетаНДСПоРеализации_Key: A903,
  Субконто: GROUP,
  ВалютаДокумента_Key: RUB,
  СтавкаНДСВознаграждения: "БезНДС",
  Товары: rows.map(([s, item, sum]) => ({ Номенклатура_Key: item, Сумма: sum, ДокументРасчетов: g("f", s) })),
});
const bp = () =>
  mini1C("bp30", {
    [SALE]: [
      sale(1, "2026-10-01", [row(PR, C1, SRV, 1000), row(PR2, C2, SRV, 300)]),
      sale(2, "2026-11-01", [row(PR, C1, SRV, 700), row(PR, C1, SRV2, 200)]),
      sale(3, "2026-12-01", [row(PR, C1, SRV, 333.33)]),
    ],
    // Продажа 1 закрыта полностью, у продажи 2 — первая услуга частично (покупатель заплатил 500).
    [REPORT]: [report(PR, [[1, SRV, 1000]]), report(PR, [[2, SRV, 500]])],
    Catalog_Организации: [{ Ref_Key: ORG, Description: "ТЕСТ", Code: "1" }],
    Catalog_Контрагенты: [
      { Ref_Key: PR, Description: "Перевозчик", DeletionMark: false },
      { Ref_Key: PR2, Description: "Второй", DeletionMark: false },
    ],
    Catalog_ДоговорыКонтрагентов: [
      {
        Ref_Key: C1,
        Owner_Key: PR,
        Организация_Key: ORG,
        ВидДоговора: "СКомитентом",
        ПроцентКомиссионногоВознаграждения: 10,
        DeletionMark: false,
      },
      { Ref_Key: C2, Owner_Key: PR2, Организация_Key: ORG, ВидДоговора: "СПоставщиком", DeletionMark: false },
    ],
    Catalog_Номенклатура: [SRV, SRV2, FEE].map((r) => ({
      Ref_Key: r,
      Description: r === FEE ? "Вознаграждение" : "Услуга",
      НоменклатурнаяГруппа_Key: GROUP,
      ЕдиницаИзмерения_Key: EMPTY,
    })),
    ChartOfAccounts_Хозрасчетный: [
      { Ref_Key: A76, Code: "76.09", Description: "Прочие", DeletionMark: false },
    ],
    Catalog_Валюты: [{ Ref_Key: RUB, Description: "RUB", Code: "643", DeletionMark: false }],
  });

describe("Бухгалтерия: продано без отчёта", () => {
  it("закрытое не показано, частично закрытое — остатком по услуге, итоги по комитентам", async () => {
    const { call, fake } = bp();
    const { sc, text } = await call(PENDING, {});
    expect(sc["totalAmount"], text).toBe(1033.33);
    expect((sc["principals"] as Row[]).map((p) => [p["principal"], p["amount"], p["oldestSale"]])).toEqual([
      ["Перевозчик", 733.33, "2026-11-01"],
      ["Второй", 300, "2026-10-01"],
    ]);
    expect((sc["items"] as Row[]).map((i) => [i["saleNumber"], i["amount"], i["partial"]])).toEqual([
      ["00-3", 333.33, undefined],
      ["00-2", 200, true],
      ["00-2", 200, undefined],
      ["00-1", 300, undefined],
    ]);
    expect(fake.violations).toEqual([]);
  });

  it("отчитано под другой услугой — остаток продажи верный, больше проданного — сказано", async () => {
    const s = bp();
    s.db[REPORT] = [report(PR, [[2, FEE, 850]]), report(PR2, [[1, SRV, 400]])];
    const { sc } = await s.call(PENDING, { principalRef: PR });
    expect((sc["items"] as Row[]).filter((i) => i["saleNumber"] === "00-2").map((i) => i["amount"])).toEqual([
      50,
    ]);
    expect(String(sc["note"])).toContain("отчётов больше, чем продано, — на 100");
  });
});

describe("Бухгалтерия: отчёт комитенту", () => {
  it("всё без отчёта: строки ссылаются на продажи, процент — из договора, счета — как в последнем отчёте", async () => {
    const { run, writes, fake } = bp();
    const r = await run(CREATE, { principalRef: PR });
    expect(r.isError, r.text).toBe(false);
    const d = writes[0]!.body as Row & { Товары: Row[] };
    expect(writes[0]!.set).toBe(REPORT);
    expect(d).toMatchObject({
      Posted: false,
      ДоговорКонтрагента_Key: C1,
      СуммаДокумента: 733.33,
      СуммаВознаграждения: 73.33,
      УслугаПоВознаграждению_Key: FEE,
      СчетДоходов_Key: A90,
      УдержатьВознаграждение: true,
    });
    expect(d.Товары.map((t) => [t["ДокументРасчетов"], t["Сумма"], t["СуммаВознаграждения"]])).toEqual([
      [g("f", 2), 200, 20],
      [g("f", 2), 200, 20],
      [g("f", 3), 333.33, 33.33],
    ]);
    expect(fake.violations).toEqual([]);
  });

  it("по мере оплаты: выбранная продажа и часть суммы, вознаграждение строки — своё, в том числе с минусом", async () => {
    const { call } = bp();
    const p = await call(CREATE, {
      principalRef: PR,
      lines: [{ saleRef: g("f", 3), amount: 100, reward: -5 }],
    });
    expect(p.payload).toMatchObject({ СуммаДокумента: 100, СуммаВознаграждения: -5 });
    expect(p.payload["Товары"]).toHaveLength(1);
  });

  it.each([
    [{ principalRef: PR, rewardPercent: 5, rewardAmount: 10 }, "одно из двух"],
    [{ principalRef: PR, to: "2026-10-31" }, "нет продаж без отчёта"],
    [{ principalRef: PR, lines: [{ saleRef: g("f", 3), amount: 400 }] }, "больше остатка"],
    [{ principalRef: PR, lines: [{ saleRef: g("f", 1) }] }, "нечего отчитывать"],
    [{ principalRef: PR, lines: [{ saleRef: g("f", 2) }] }, "укажите itemRef"],
    [{ principalRef: PR, lines: [{ saleRef: g("f", 3) }, { saleRef: g("f", 3) }] }, "уже есть в lines"],
    [
      {
        principalRef: PR,
        lines: [
          { saleRef: g("f", 3), amount: 200 },
          { saleRef: g("f", 3).toUpperCase(), itemRef: SRV, amount: 200 },
        ],
      },
      "уже есть в lines",
    ],
    [{ principalRef: PR2 }, "в договоре процента нет"],
    [{ principalRef: g("e", 9) }, "не найден"],
  ])("отказ без записи: %j", async (args, text) => {
    const s = bp();
    const r = await s.call(CREATE, args);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(s.writes).toEqual([]);
  });

  it("цена без НДС: в отчёт идёт сумма с НДС, и ею же продажа закрыта", async () => {
    const s = bp();
    const r = { ...row(PR, C1, SRV, 100), СтавкаНДС: "НДС20", СуммаНДС: 20 };
    s.db[SALE] = [{ ...sale(1, "2026-12-01", [r]), СуммаВключаетНДС: false }];
    s.db[REPORT] = [];
    const args = { principalRef: PR, rewardServiceRef: FEE };
    s.db["ChartOfAccounts_Хозрасчетный"] = ["62.01", "76.09", "90.01.1", "90.03"].map((Code, i) => ({
      Ref_Key: g("7", i + 1),
      Code,
      DeletionMark: false,
    }));
    const p = await s.call(CREATE, args);
    expect(p.payload, p.text).toMatchObject({ СуммаДокумента: 120, СуммаВключаетНДС: true });
    expect(p.payload["Товары"]![0]).toMatchObject({ Цена: 120, Сумма: 120, СуммаНДС: 20 });
    s.db[REPORT] = [report(PR, [[1, SRV, 120]])];
    expect((await s.call(PENDING, {})).sc["count"]).toBe(0);
  });

  it("непроведённый отчёт того же комитента — предупреждение; проведённый и помеченный — нет", async () => {
    const s = bp();
    expect((await s.call(CREATE, { principalRef: PR })).notes).not.toContain("ВНИМАНИЕ");
    const draft = { ...report(PR, [[3, SRV, 1]]), Number: "00-9", Posted: false, DeletionMark: false };
    s.db[REPORT]!.push(draft);
    expect((await s.call(CREATE, { principalRef: PR })).notes).toContain("непроведённый отчёт № 00-9");
    draft.DeletionMark = true;
    expect((await s.call(CREATE, { principalRef: PR })).notes).not.toContain("ВНИМАНИЕ");
  });

  it("вознаграждение: сумма делится по строкам без потери копейки", () => {
    expect(splitReward([100, 100, 100], { amount: 10 })).toEqual([3.33, 3.34, 3.33]);
    const many = splitReward(new Array(1000).fill(10), { amount: 5 });
    expect(many.every((n) => n === 0 || n === 0.01)).toBe(true);
    expect(Math.round(many.reduce((t, n) => t + n, 0) * 100)).toBe(500);
    expect(splitReward([100, 200], { amount: -1 })).toEqual([-0.33, -0.67]);
    expect(splitReward([333.33], { percent: 10 })).toEqual([33.33]);
  });
});

describe("Бухгалтерия: акт со строками комитентов", () => {
  const ACT = "write.sales.create_act";
  const line = { nomenclatureRef: SRV, quantity: 1, price: 500, vatRate: "БезНДС", content: "Рейс" };
  it("чужая услуга — в «Агентские услуги» со счётом 76.09 и входит в сумму", async () => {
    const { call, fake } = bp();
    const p = await call(ACT, {
      counterpartyRef: BUYER,
      lines: [
        { ...line, price: 50 },
        { ...line, principalRef: PR, principalContractRef: C1 },
      ],
    });
    expect(p.isError, p.text).toBe(false);
    expect(p.payload).toMatchObject({ ВидОперации: "ПродажаКомиссия", СуммаДокумента: 550 });
    expect(p.payload["Услуги"]).toHaveLength(1);
    expect(p.payload["АгентскиеУслуги"]).toEqual([
      expect.objectContaining({
        Контрагент_Key: PR,
        ДоговорКонтрагента_Key: C1,
        СчетРасчетов_Key: A76,
        Сумма: 500,
      }),
    ]);
    expect(fake.violations).toEqual([]);
  });
  it("счёт на оплату: только услуги комитента и вперемешку — ссылка в шапке и в каждой строке", async () => {
    const s = bp();
    const LINK = "СчетНаОплатуПокупателю_Key";
    const invoice = g("9", 50);
    s.db["Document_СчетНаОплатуПокупателю"] = [
      { Ref_Key: invoice, Организация_Key: ORG, Контрагент_Key: BUYER, DeletionMark: false },
    ];
    const agent = { ...line, principalRef: PR, principalContractRef: C1 };
    for (const lines of [[agent], [line, agent]]) {
      const p = await s.call(ACT, { counterpartyRef: BUYER, invoiceRef: invoice, lines });
      expect(p.isError, p.text).toBe(false);
      expect(p.payload[LINK]).toBe(invoice);
      const rows = [...(p.payload["Услуги"] ?? []), ...p.payload["АгентскиеУслуги"]!];
      expect(rows.map((r) => r[LINK])).toEqual(lines.map(() => invoice));
    }
    expect(s.fake.violations).toEqual([]);
  });
  it("другой вид операции — отказ: отчёт такую продажу не увидит", async () => {
    const agent = { ...line, principalRef: PR, principalContractRef: C1 };
    const p = await bp().call(ACT, { counterpartyRef: BUYER, operationKind: "Услуги", lines: [agent] });
    expect(p.text).toContain("уберите operationKind");
  });
  it("без строк комитентов акт прежний", async () => {
    const p = await bp().call(ACT, { counterpartyRef: BUYER, lines: [line] });
    expect(p.payload["ВидОперации"]).toBe("Услуги");
    expect(p.payload).not.toHaveProperty("АгентскиеУслуги");
  });
  it.each([
    [{ principalRef: PR }, "укажите principalContractRef"],
    [{ principalContractRef: C1 }, "только вместе с principalRef"],
    [{ principalRef: PR2, principalContractRef: C1 }, "не этого комитента"],
    [{ principalRef: PR2, principalContractRef: C2 }, "нужен «С комитентом»"],
  ])("отказ: %j", async (extra, text) => {
    const r = await bp().call(ACT, { counterpartyRef: BUYER, lines: [{ ...line, ...extra }] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
  });
});

/* ─── УТ и КА ────────────────────────────────────────────────────────────────────────────────────────────────────── */

const [PARTNER, KEY1, KEY2, AGR, VID, NOVAT] = [
  g("2", 1),
  g("3", 1),
  g("3", 2),
  g("4", 1),
  g("5", 1),
  g("8", 1),
];
const SERVICES = "AccumulationRegister_УслугиКОформлениюОтчетовПринципалу";
const GOODS = "AccumulationRegister_ТоварыКОформлениюОтчетовКомитенту";
const bal = (k: string, q: number, s: number, extra: Row = {}): Row => ({
  Организация_Key: ORG,
  АналитикаУчетаНоменклатуры_Key: k,
  Соглашение_Key: AGR,
  КоличествоBalance: q,
  СуммаВыручкиBalance: s,
  ...extra,
});
const trade = (
  schema: "ut11" | "ka26",
  services: Row[],
  goods: Row[] = [],
  /** Остаток на прошлую дату и списания после неё. */
  past?: { then: Row[]; later: Row[] },
) =>
  mini1C(
    schema,
    {
      Catalog_Организации: [{ Ref_Key: ORG, Description: "ТЕСТ", Code: "1", DeletionMark: false }],
      Catalog_Контрагенты: [
        { Ref_Key: PR, Description: "Перевозчик", Партнер_Key: PARTNER, DeletionMark: false },
      ],
      Catalog_Партнеры: [{ Ref_Key: PARTNER, Description: "Перевозчик", DeletionMark: false }],
      Catalog_КлючиАналитикиУчетаНоменклатуры: [
        { Ref_Key: KEY1, Номенклатура_Key: SRV },
        { Ref_Key: KEY2, Номенклатура_Key: SRV2 },
      ],
      Catalog_Номенклатура: [SRV, SRV2].map((r) => ({
        Ref_Key: r,
        Description: "Услуга",
        Принципал: PARTNER,
        Контрагент: PR,
      })),
      Catalog_ВидыЗапасов: [{ Ref_Key: VID, ВладелецТовара: PARTNER, Соглашение_Key: EMPTY }],
      Catalog_СтавкиНДС: [{ Ref_Key: NOVAT, Description: "Без НДС", DeletionMark: false }],
      Catalog_Валюты: [{ Ref_Key: RUB, Description: "RUB", Code: "643", DeletionMark: false }],
      ...(past ? { [`${SERVICES}_RecordType`]: past.later } : {}),
    },
    {
      [`${SERVICES}/Balance`]: services,
      [`${GOODS}/Balance`]: goods,
      ...(past ? { [`${SERVICES}/Balance@Period`]: past.then } : {}),
    },
  );

describe.each(["ut11", "ka26"] as const)("%s: отчёт принципалу", (schema) => {
  it("строки — из регистра «к оформлению», с его ключом аналитики и соглашением", async () => {
    const s = trade(schema, [bal(KEY1, 2, 1000), bal(KEY2, 1, 100.5), bal(KEY2, -1, -20)]);
    const r = await s.run(CREATE, { principalRef: PR, rewardPercent: 10, rewardServiceRef: FEE });
    expect(r.isError, r.text).toBe(false);
    const d = s.writes[0]!.body as Row & { Товары: Row[] };
    expect(d).toMatchObject({
      Соглашение_Key: AGR,
      Партнер_Key: PARTNER,
      СуммаДокумента: 1100.5,
      СпособРасчетаВознаграждения: "ПроизвольнаяСумма",
      СуммаВознаграждения: 110.05,
      Услуга_Key: FEE,
      УдержатьВознаграждение: true,
    });
    expect(d.Товары.map((t) => [t["АналитикаУчетаНоменклатуры_Key"], t["СуммаПродажи"]])).toEqual([
      [KEY1, 1000],
      [KEY2, 100.5],
    ]);
    expect(r.notes).toContain("отрицательным остатком: 1");
    expect(s.fake.violations).toEqual([]);
  });

  it("за прошлый период: отчитанное позже второй раз не берётся", async () => {
    const moved = (RecordType: string, q: number, s: number): Row => ({
      Period: "2026-12-05T00:00:00",
      Active: true,
      RecordType,
      Организация_Key: ORG,
      АналитикаУчетаНоменклатуры_Key: KEY1,
      Соглашение_Key: AGR,
      Количество: q,
      СуммаВыручки: s,
    });
    const args = { principalRef: PR, to: "2026-11-30", rewardPercent: 10, rewardServiceRef: FEE };
    const november = [bal(KEY1, 2, 1000)];
    const total = async (now: Row[], later: Row[]) => {
      const p = await trade(schema, now, [], { then: november, later }).call(CREATE, args);
      return p.isError ? p.text : p.payload["СуммаДокумента"];
    };
    // Ноябрь отчитан 5 декабря целиком.
    expect(await total([], [moved("Expense", 2, 1000)])).toContain("нет продаж без отчёта");
    // То же, но в декабре продали ещё: декабрьские 500 в ноябрьский отчёт не попадают.
    expect(await total([bal(KEY1, 1, 500)], [moved("Receipt", 1, 500), moved("Expense", 2, 1000)])).toContain(
      "нет продаж без отчёта",
    );
    // Отчитана часть; ничего не отчитано.
    expect(await total([bal(KEY1, 1, 600)], [moved("Expense", 1, 400)])).toBe(600);
    expect(await total([bal(KEY1, 3, 1500)], [moved("Receipt", 1, 500)])).toBe(1000);
  });

  it("отрицательное вознаграждение из денег комитента не удерживается", async () => {
    const p = await trade(schema, [bal(KEY1, 1, 100)]).call(CREATE, {
      principalRef: PR,
      rewardAmount: -7,
      rewardServiceRef: FEE,
    });
    expect(p.payload).toMatchObject({ СуммаВознаграждения: -7, УдержатьВознаграждение: false });
  });

  it.each([
    [
      "без соглашения",
      [bal(KEY1, 1, 100, { Соглашение_Key: EMPTY })],
      [],
      { rewardPercent: 1, rewardServiceRef: FEE },
      "без соглашения",
    ],
    ["без вознаграждения", [bal(KEY1, 1, 100)], [], {}, "Укажите вознаграждение"],
    ["без услуги", [bal(KEY1, 1, 100)], [], { rewardPercent: 1 }, "rewardServiceRef"],
    [
      "товары на комиссии",
      [],
      [bal(KEY1, 1, 100, { ВидЗапасов_Key: VID })],
      { rewardPercent: 1 },
      "счёт-фактуру",
    ],
  ])("отказ: %s", async (_, services, goods, extra, text) => {
    const s = trade(schema, services, goods);
    const r = await s.call(CREATE, { principalRef: PR, ...extra });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(s.writes).toEqual([]);
  });

  it("чтение различает услуги и товары на комиссии", async () => {
    const { sc } = await trade(schema, [bal(KEY1, 1, 100)], [bal(KEY2, 3, 60, { ВидЗапасов_Key: VID })]).call(
      PENDING,
      {},
    );
    expect((sc["items"] as Row[]).map((i) => [i["kind"], i["amount"], i["principal"]])).toEqual([
      ["services", 100, "Перевозчик"],
      ["goods", 60, "Перевозчик"],
    ]);
  });
});

it("проведение: списано «к оформлению» меньше отчёта — не сверено", async () => {
  const ref = g("9", 7);
  const s = mini1C(
    "ka26",
    { Document_ОтчетКомитенту: [{ Ref_Key: ref, Товары: [{ СуммаПродажи: 100 }] }] },
    { [`${SERVICES}|${ref}`]: [{ RecordType: "Expense", СуммаВыручки: 60 }] },
  );
  expect(await verifyTradeReport(s.fake.conn, "Document_ОтчетКомитенту", ref, true)).toMatchObject({
    movementsVerified: false,
    movements: { expected: 100, found: 60 },
  });
});

describe("карточка услуги принципала и агентское соглашение", () => {
  const KIND = g("6", 1);
  const setup = (kind: Row, onSave?: (set: string, b: Row) => Row) =>
    mini1C(
      "ka26",
      {
        Catalog_ВидыНоменклатуры: [
          {
            Ref_Key: KIND,
            Description: "Агентские",
            IsFolder: false,
            DeletionMark: false,
            ТипНоменклатуры: "Услуга",
            ...kind,
          },
        ],
        Catalog_УпаковкиЕдиницыИзмерения: [
          { Ref_Key: g("6", 2), Description: "шт", Code: "796", DeletionMark: false },
        ],
        Catalog_СтавкиНДС: [{ Ref_Key: NOVAT, Description: "Без НДС", DeletionMark: false }],
        Catalog_Контрагенты: [{ Ref_Key: PR, Description: "П", Партнер_Key: PARTNER, DeletionMark: false }],
        Catalog_Организации: [{ Ref_Key: ORG, Description: "ТЕСТ", Code: "1", DeletionMark: false }],
        Catalog_Валюты: [{ Ref_Key: RUB, Description: "RUB", Code: "643", DeletionMark: false }],
      },
      {},
      onSave,
    );
  const args = { name: "Рейс", kind: KIND, isService: true, vatRate: "Без НДС", principalRef: PR };
  const good = {
    ОсобенностьУчета: "Партнером",
    РеквизитыДляКонтроляНоменклатуры: [{ ИмяРеквизита: "Принципал" }],
  };
  it("принципал записан; стёрт 1С — предупреждение", async () => {
    const s = setup(good);
    const r = await s.run("write.catalog.create_nomenclature", args);
    expect(s.writes[0]!.body, r.text).toMatchObject({
      ОсобенностьУчета: "Партнером",
      Принципал: PARTNER,
      Контрагент: PR,
    });
    const wiped = await setup(good, (_, b) => ({ ...b, Принципал: EMPTY })).run(
      "write.catalog.create_nomenclature",
      args,
    );
    expect(wiped.notes).toContain("не сохранила принципала");
  });
  it.each([
    [
      { ОсобенностьУчета: "БезОсобенностейУчета", РеквизитыДляКонтроляНоменклатуры: [] },
      "не для услуг принципала",
    ],
    [{ ...good, РеквизитыДляКонтроляНоменклатуры: [] }, "нет «Принципал»"],
  ])("вид, где 1С сотрёт принципала, — отказ до записи", async (kind, text) => {
    const s = setup(kind);
    expect((await s.call("write.catalog.create_nomenclature", args)).text).toContain(text);
    expect(s.writes).toEqual([]);
  });
  it("агентское соглашение: операция и дата; без даты и с клиентом — отказ", async () => {
    const a = { side: "supplier", counterpartyRef: PR, name: "Агентское", agency: true };
    const p = await setup(good).call("write.catalog.create_agreement", {
      ...a,
      date: "2026-01-01",
      rewardPercent: 5,
    });
    expect(p.payload, p.text).toMatchObject({
      ХозяйственнаяОперация: "ОказаниеАгентскихУслуг",
      ДатаНачалаДействия: "2026-01-01T00:00:00",
      ПроцентВознаграждения: 5,
    });
    expect((await setup(good).call("write.catalog.create_agreement", a)).text).toContain("укажите date");
    expect(
      (await setup(good).call("write.catalog.create_agreement", { ...a, side: "client", date: "2026-01-01" }))
        .text,
    ).toContain("side=supplier");
  });
});
