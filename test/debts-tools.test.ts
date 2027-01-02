import { afterEach, describe, expect, it, vi } from "vitest";
import { callServer } from "./helpers/call-tool.js";
import { fake1C, type FakeQuery } from "./helpers/fake-1c.js";

/**
 * Дебиторка, кредиторка, неоплаченные счета и деньги Бухгалтерии — целиком, через клиента MCP. Метрика: суммы равны
 * посчитанным вручную, а части долга всегда складываются в целое — по контрагенту и по всему отчёту.
 */
type Row = Record<string, unknown>;
const g = (p: string, n: number) => `${p.repeat(8)}-0000-0000-0000-${String(n).padStart(12, "0")}`;
const [CP, CONTRACT, DOC, ACC, BANK, INV] = ["c", "d", "e", "a", "b", "f"].map(
  (p) => (n: number) => g(p, n),
) as [
  (n: number) => string,
  (n: number) => string,
  (n: number) => string,
  (n: number) => string,
  (n: number) => string,
  (n: number) => string,
];
const ASOF = "2026-10-31";
const SALE = "Document_РеализацияТоваровУслуг";
const USD = g("9", 840);

afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

const CHART = ["50.01", "51", "52", "55.03", "57.03", "60.01", "62.01"].map((Code, i) => ({
  Ref_Key: ACC(i + 1),
  Code,
  Description: `Счёт ${Code}`,
  ЗапретитьИспользоватьВПроводках: false,
}));
const acc = (code: string) => CHART.find((a) => a.Code === code)!.Ref_Key;

/** Договоры: 1 — срок 30 дней, 2 — срока нет, 3 — 10 рабочих дней. */
const CONTRACTS = [
  { Ref_Key: CONTRACT(1), Description: "Со сроком", УстановленСрокОплаты: true, СрокОплаты: 30 },
  { Ref_Key: CONTRACT(2), Description: "Без срока", УстановленСрокОплаты: false, СрокОплаты: 0 },
  {
    Ref_Key: CONTRACT(3),
    Description: "Рабочие дни",
    УстановленСрокОплаты: true,
    СрокОплаты: 10,
    ВидДнейСрокаОплаты: "РабочиеДни",
  },
];
/** Документы расчётов: номер → дата. */
const DATES: Record<number, string> = {
  1: "2026-08-01", // срок 31.08 — просрочен на 61 день
  2: "2026-10-20", // срок 19.11 — ещё не наступил
  3: "2026-07-01", // 122 дня
  4: "2025-01-15", // старше года
  5: "2026-12-01", // позже даты отчёта
  6: "2026-10-31", // в день отчёта
};
interface Debt {
  cp: number;
  sum: number;
  doc?: number;
  contract?: number;
}
const DEBTS: Debt[] = [
  { cp: 1, sum: 1000, doc: 1, contract: 1 },
  { cp: 1, sum: 500.55, doc: 2, contract: 1 },
  { cp: 1, sum: -200, doc: 90, contract: 1 },
  { cp: 2, sum: 700, doc: 3, contract: 2 },
  { cp: 2, sum: 300, doc: 4, contract: 2 },
  { cp: 3, sum: 400, contract: 1 },
  // Аванс больше долга: контрагент ничего не должен.
  { cp: 4, sum: 100, doc: 1, contract: 1 },
  { cp: 4, sum: -150, doc: 91, contract: 1 },
  { cp: 5, sum: 250, doc: 5, contract: 1 },
  // Закрытый расчёт.
  { cp: 6, sum: 0, doc: 1, contract: 1 },
];

const guids = (f: string, field: string) =>
  [...f.matchAll(new RegExp(`${field} eq guid'([^']+)'`, "g"))].map((m) => m[1]!);
/** Отбор как в 1С: ссылки и даты; остальное условие запроса тестам не нужно. */
function filtered(rows: Row[], q: FakeQuery): Row[] {
  const f = q.params.get("$filter") ?? "";
  const refs = ["Ref_Key", "Account_Key", "Организация_Key"].map((k) => [k, guids(f, k)] as const);
  const bounds = [...f.matchAll(/(Date|Period) (ge|gt|le|lt) datetime'([^']+)'/g)];
  return rows.filter(
    (r) =>
      refs.every(([k, want]) => !want.length || r[k] === undefined || want.includes(String(r[k]))) &&
      bounds.every(([, field, op, at]) => {
        const v = String(r[field!]);
        return op === "ge" ? v >= at! : op === "gt" ? v > at! : op === "le" ? v <= at! : v < at!;
      }),
  );
}

const balance = (d: Debt, side: "receivable" | "payable"): Row => {
  const [debit, credit] = side === "receivable" ? [d.sum, 0] : [0, d.sum];
  return {
    Account_Key: acc(side === "receivable" ? "62.01" : "60.01"),
    ExtDimension1: CP(d.cp),
    ExtDimension1_Type: "StandardODATA.Catalog_Контрагенты",
    ExtDimension2: d.contract ? CONTRACT(d.contract) : "",
    ExtDimension2_Type: d.contract ? "StandardODATA.Catalog_ДоговорыКонтрагентов" : "StandardODATA.Undefined",
    ExtDimension3: d.doc ? DOC(d.doc) : "",
    ExtDimension3_Type: d.doc ? `StandardODATA.${SALE}` : "StandardODATA.Undefined",
    // Аванс — сальдо с другой стороны, а не отрицательное.
    СуммаBalanceDr: debit > 0 ? debit : credit < 0 ? -credit : 0,
    СуммаBalanceCr: credit > 0 ? credit : debit < 0 ? -debit : 0,
  };
};

function base(o: { debts?: Debt[]; rows?: Row[]; sets?: Record<string, Row[]> } = {}) {
  const queries: FakeQuery[] = [];
  const debts = o.debts ?? DEBTS;
  const sets: Record<string, Row[]> = {
    ChartOfAccounts_Хозрасчетный: CHART,
    Catalog_ДоговорыКонтрагентов: CONTRACTS,
    Catalog_Контрагенты: Array.from({ length: 30 }, (_, i) => ({
      Ref_Key: CP(i + 1),
      Description: `Клиент ${i + 1}`,
    })),
    [SALE]: Object.entries(DATES).map(([n, d]) => ({
      Ref_Key: DOC(Number(n)),
      Number: `00-${n} `,
      Date: `${d}T12:00:00`,
      Posted: true,
    })),
    ...o.sets,
  };
  const fake = fake1C(
    { READ_ONLY: "true" },
    {
      data: (q) => {
        queries.push(q);
        if (q.base === "AccountingRegister_Хозрасчетный" && q.fn === "Balance")
          return filtered(
            o.rows ?? [
              ...debts.map((d) => balance(d, "receivable")),
              ...debts.map((d) => balance(d, "payable")),
            ],
            q,
          );
        return sets[q.base] ? filtered(sets[q.base]!, q) : undefined;
      },
    },
  );
  const ask = async (name: string, args: Row = {}) => {
    const r = await callServer(fake.ctx, `read.analytics.${name}`, args);
    expect(r.isError, r.content?.[0]?.text).toBeFalsy();
    expect(fake.violations).toEqual([]);
    return r.structuredContent as Row;
  };
  return { ask, fake, queries };
}

interface Item extends Row {
  counterparty: string;
  amount: number;
  documents: Row[];
}
const cents = (v: unknown) => Math.round(Number(v ?? 0) * 100);
const total = (o: Row) => Object.values(o).reduce<number>((s, v) => s + cents(v), 0);

const SIDES = [
  ["get_debtors", "debtors", "totalReceivable"],
  ["get_creditors", "creditors", "totalPayable"],
] as const;

describe.each(SIDES)("%s: долг по контрагентам и срокам", (tool, list, sumKey) => {
  it("без сроков: чистый долг, аванс вычтен, ничего не должные не показаны", async () => {
    const { ask, queries } = base();
    const r = await ask(tool, { asOf: ASOF });
    expect((r[list] as Item[]).map((x) => [x.counterparty, x.amount])).toEqual([
      ["Клиент 1", 1300.55],
      ["Клиент 2", 1000],
      ["Клиент 3", 400],
      ["Клиент 5", 250],
    ]);
    expect(r[sumKey]).toBe(2950.55);
    expect(r["count"]).toBe(4);
    // Сальдо на конец дня — это сальдо на начало следующего.
    expect(queries.find((q) => q.fn === "Balance")!.args["Period"]).toContain("2026-11-01T00:00:00");
  });

  it("по срокам: каждый рубль долга — ровно в одной части", async () => {
    const { ask } = base();
    const r = await ask(tool, { asOf: ASOF, aging: true });
    const items = r[list] as Item[];
    const by = (n: number) => items.find((x) => x.counterparty === `Клиент ${n}`)!;
    expect(by(1)).toMatchObject({
      amount: 1300.55,
      debt: 1500.55,
      advances: 200,
      overdue: 1000,
      notDue: 500.55,
      overdueByDays: { "1-30": 0, "31-60": 0, "61-90": 1000, "90+": 0 },
      byAge: { "0-30": 500.55, "31-60": 0, "61-90": 0, "90+": 1000 },
      maxOverdueDays: 61,
      oldestDocumentDate: "2026-08-01",
    });
    expect(by(1).documents[0]).toMatchObject({
      number: "00-1",
      date: "2026-08-01",
      contract: "Со сроком",
      dueDate: "2026-08-31",
      overdueDays: 61,
      termSource: "contract",
      status: "overdue",
    });
    expect(by(2)).toMatchObject({ noTerm: 1000, overdue: 0, olderThanYear: 300 });
    expect(by(3)).toMatchObject({ withoutDocument: 400 });
    expect(by(5)).toMatchObject({ futureDated: 250, overdue: 0, notDue: 0 });
    for (const x of items) {
      expect(cents(x["debt"]) - cents(x["advances"]), x.counterparty).toBe(cents(x.amount));
      const parts = ["overdue", "notDue", "noTerm", "withoutDocument", "futureDated"];
      expect(
        parts.reduce((s, k) => s + cents(x[k]), 0),
        x.counterparty,
      ).toBe(cents(x["debt"]));
      expect(total(x["overdueByDays"] as Row), x.counterparty).toBe(cents(x["overdue"]));
    }
    const aging = r["aging"] as Row;
    const all = (k: string) => items.reduce((s, x) => s + cents(x[k]), 0);
    for (const [sum, part] of [
      ["totalOverdue", "overdue"],
      ["totalNotDue", "notDue"],
      ["totalNoTerm", "noTerm"],
      ["totalWithoutDocument", "withoutDocument"],
      ["totalFutureDated", "futureDated"],
      ["totalOlderThanYear", "olderThanYear"],
    ] as const)
      expect(cents(aging[sum]), sum).toBe(all(part));
    expect(aging).toMatchObject({ counterpartiesOverdue: 1, counterpartiesOlderThanYear: 1 });
    const note = String(r["note"]);
    for (const part of [
      "Долг 400 без документа расчётов",
      "срок оплаты не задан",
      "Долг старше года — 300 у 1",
      `позже ${ASOF} на 250`,
      tool === "get_debtors" ? "авансы покупателя" : "наши авансы поставщику",
    ])
      expect(note).toContain(part);
  });

  it("итоги и заметки не зависят от limit", async () => {
    const { ask } = base();
    const full = await ask(tool, { asOf: ASOF, aging: true });
    const one = await ask(tool, { asOf: ASOF, aging: true, limit: 1 });
    expect((one[list] as Item[]).map((x) => x.counterparty)).toEqual(["Клиент 1"]);
    for (const k of [sumKey, "count", "aging"]) expect(one[k], k).toEqual(full[k]);
  });

  it("overdueOnly: только просрочившие; сумма долга всех остаётся в итоге", async () => {
    const { ask } = base();
    const r = await ask(tool, { asOf: ASOF, overdueOnly: true });
    expect((r[list] as Item[]).map((x) => x.counterparty)).toEqual(["Клиент 1"]);
    expect(r["count"]).toBe(1);
    expect(r[sumKey]).toBe(2950.55);
    expect(r["aging"]).not.toHaveProperty("fallback");
  });

  it("defaultTermDays действует только там, где срока в договоре нет", async () => {
    const { ask } = base();
    const r = await ask(tool, { asOf: ASOF, aging: true, defaultTermDays: 10 });
    const items = r[list] as Item[];
    expect(items.find((x) => x.counterparty === "Клиент 1")).toMatchObject({ overdue: 1000 });
    const second = items.find((x) => x.counterparty === "Клиент 2")!;
    expect(second).toMatchObject({ overdue: 1000, noTerm: 0 });
    expect(second.documents.every((d) => d["termSource"] === "default")).toBe(true);
    expect(r["aging"]).toMatchObject({ defaultTermDays: 10, totalNoTerm: 0 });
  });
});

describe("кто просрочил, когда сроков в договорах нет", () => {
  const noTerms: Debt[] = [
    { cp: 1, sum: 100, doc: 2, contract: 2 }, // 11 дней — не старый
    { cp: 2, sum: 300, doc: 1, contract: 2 }, // 91 день
    { cp: 3, sum: 900, doc: 3, contract: 2 }, // 122 дня
  ];

  it("вместо пустого списка — долги старше 60 дней, и ответ об этом говорит", async () => {
    const r = await base({ debts: noTerms }).ask("get_debtors", { asOf: ASOF, overdueOnly: true });
    expect((r["debtors"] as Item[]).map((x) => x.counterparty)).toEqual(["Клиент 3", "Клиент 2"]);
    expect(r["aging"]).toMatchObject({ fallback: "byAge", totalOverdue: 0 });
    expect(r["note"]).toMatch(/^Просрочку не посчитать/);
  });

  it("просрочивших несколько — первым самый большой просроченный долг, а не самый большой долг", async () => {
    const debts: Debt[] = [
      { cp: 1, sum: 100, doc: 1, contract: 1 },
      { cp: 1, sum: 5000, doc: 2, contract: 1 },
      { cp: 2, sum: 300, doc: 3, contract: 1 },
    ];
    const r = await base({ debts }).ask("get_debtors", { asOf: ASOF, overdueOnly: true });
    expect((r["debtors"] as Item[]).map((x) => [x.counterparty, x["overdue"]])).toEqual([
      ["Клиент 2", 300],
      ["Клиент 1", 100],
    ]);
  });

  it("долг 61–90 дней тоже старше 60", async () => {
    const date = { Ref_Key: DOC(8), Number: "8", Date: "2026-08-20T00:00:00", Posted: true }; // 72 дня
    const r = await base({
      debts: [{ cp: 1, sum: 10, doc: 8, contract: 2 }],
      sets: { [SALE]: [date] },
    }).ask("get_debtors", { asOf: ASOF, overdueOnly: true });
    expect(r["debtors"]).toHaveLength(1);
  });

  it("всё свежее — список пуст, подмены нет", async () => {
    const r = await base({ debts: noTerms.slice(0, 1) }).ask("get_debtors", {
      asOf: ASOF,
      overdueOnly: true,
    });
    expect(r["debtors"]).toEqual([]);
    expect(r["aging"]).not.toHaveProperty("fallback");
  });
});

describe("границы и неполные данные", () => {
  it("срок сегодня — ещё не просрочка, вчера — уже; документ в день отчёта — возраст 0", async () => {
    const day = (date: string) => ({ Ref_Key: DOC(7), Number: "7", Date: `${date}T23:59:59`, Posted: true });
    const ask = async (date: string) => {
      const { ask } = base({
        debts: [{ cp: 1, sum: 10, doc: 7, contract: 1 }],
        sets: { [SALE]: [day(date)] },
      });
      return ((await ask("get_debtors", { asOf: ASOF, aging: true }))["debtors"] as Item[])[0]!;
    };
    expect(await ask("2026-10-01")).toMatchObject({ overdue: 0, notDue: 10 }); // срок 31.10
    expect(await ask("2026-09-30")).toMatchObject({ overdue: 10, maxOverdueDays: 1 }); // срок 30.10
    expect(await ask(ASOF)).toMatchObject({ notDue: 10, byAge: { "0-30": 10 } });
  });

  it("расчёты без документов: возраст не выдумывается ни для одной суммы", async () => {
    const debts = [1, 2].map((cp) => ({ cp, sum: 100 * cp, contract: 1 }));
    const r = await base({ debts }).ask("get_debtors", { asOf: ASOF, aging: true });
    expect(r["aging"]).toMatchObject({ totalWithoutDocument: 300, totalOverdue: 0, totalNotDue: 0 });
    expect(r["note"]).toContain("ведутся без документов расчётов");
  });

  it("срок в рабочих днях назван: дата оплаты приблизительная", async () => {
    const r = await base({ debts: [{ cp: 1, sum: 100, doc: 1, contract: 3 }] }).ask("get_debtors", {
      asOf: ASOF,
      aging: true,
    });
    expect(r["aging"]).toMatchObject({
      nonCalendarTerms: [{ contract: "Рабочие дни", dayKind: "РабочиеДни" }],
    });
    expect(r["note"]).toContain("«Рабочие дни» срок оплаты задан не в календарных днях");
  });

  it("документов больше показанных — остаток назван, суммы полные", async () => {
    const debts = Array.from({ length: 14 }, (_, i) => ({ cp: 1, sum: 10, doc: 100 + i, contract: 1 }));
    const docs = debts.map((d) => ({
      Ref_Key: DOC(d.doc),
      Number: "",
      Date: "2026-08-01T00:00:00",
      Posted: true,
    }));
    const r = await base({ debts, sets: { [SALE]: docs } }).ask("get_debtors", { asOf: ASOF, aging: true });
    const [x] = r["debtors"] as Item[];
    expect(x!.documents.length + Number(x!["documentsMore"])).toBe(14);
    expect(x).toMatchObject({ amount: 140, overdue: 140 });
  });

  it("поля срока не опубликованы — просрочка не посчитана, и это сказано", async () => {
    const { ask, fake } = base();
    const read = fake.conn.getMetadata.bind(fake.conn);
    fake.conn.getMetadata = async () => {
      const meta = await read();
      const entities = new Map(meta.entities);
      const set = entities.get("Catalog_ДоговорыКонтрагентов")!;
      entities.set("Catalog_ДоговорыКонтрагентов", {
        ...set,
        properties: set.properties.filter((p) => p.name !== "СрокОплаты"),
      });
      return { ...meta, entities };
    };
    const r = await ask("get_debtors", { asOf: ASOF, aging: true });
    expect(r["aging"]).toMatchObject({ totalOverdue: 0, totalNotDue: 0 });
    expect(r["note"]).toContain("Поля срока оплаты в справочнике договоров не опубликованы");
  });

  it("долгов нет — ноль, а не ошибка", async () => {
    const r = await base({ debts: [] }).ask("get_debtors", { asOf: ASOF, aging: true });
    expect(r).toMatchObject({ debtors: [], totalReceivable: 0, count: 0 });
  });
});

describe("get_unpaid_invoices", () => {
  const invoice = (n: number, sum: number, cp: number, date = "2026-10-05") => ({
    Ref_Key: INV(n),
    Number: `СЧ-${n}`,
    Date: `${date}T10:00:00`,
    Контрагент_Key: CP(cp),
    СуммаДокумента: sum,
    DeletionMark: false,
  });
  const pay = (n: number, sum: number, active = true, date = "2026-10-06") => ({
    СчетНаОплату: INV(n),
    Сумма: sum,
    Active: active,
    Period: `${date}T00:00:00`,
  });
  const sets = {
    Document_СчетНаОплатуПокупателю: [
      invoice(1, 1000, 1),
      invoice(2, 500, 2),
      invoice(3, 300, 4),
      invoice(4, 200, 3),
      invoice(5, 50.1, 4, "2026-10-04"),
      invoice(6, 9999, 1, "2026-09-30"),
    ],
    AccumulationRegister_ОплатаСчетов_RecordType: [
      pay(2, 200),
      pay(3, 300),
      pay(4, 150),
      pay(4, 100),
      // Предоплата до даты счёта учитывается, неактивная запись — нет.
      pay(1, 100, true, "2026-09-01"),
      pay(1, 900, false),
    ],
    [SALE]: [
      { СчетНаОплатуПокупателю_Key: INV(1), СуммаДокумента: 400, Date: "2026-10-07T00:00:00", Posted: true },
      { СчетНаОплатуПокупателю_Key: INV(1), СуммаДокумента: 100, Date: "2026-10-08T00:00:00", Posted: true },
      {
        СчетНаОплатуПокупателю_Key: "00000000-0000-0000-0000-000000000000",
        СуммаДокумента: 7,
        Date: "2026-10-09T00:00:00",
        Posted: true,
      },
    ],
  };
  const period = { from: "2026-10-01", to: ASOF };

  it("открытые: неоплаченные и частично оплаченные, остаток и долг покупателя по 62", async () => {
    vi.useFakeTimers({ now: new Date("2026-10-31T12:00:00"), toFake: ["Date"] });
    const r = await base({ sets }).ask("get_unpaid_invoices", period);
    expect(r["invoices"]).toEqual([
      expect.objectContaining({
        number: "СЧ-5",
        status: "unpaid",
        unpaid: 50.1,
        customerBalance: -50,
        ageDays: 27,
      }),
      expect.objectContaining({
        number: "СЧ-1",
        status: "partial",
        paid: 100,
        unpaid: 900,
        shipped: 500,
        customerBalance: 1300.55,
        counterparty: "Клиент 1",
      }),
      expect.objectContaining({ number: "СЧ-2", status: "partial", paid: 200, unpaid: 300 }),
    ]);
    expect(r).toMatchObject({ count: 3, totalAmount: 1550.1, totalPaid: 300, totalUnpaid: 1250.1 });
    expect(r["note"]).toContain("У 1 неоплаченных счетов покупатель по счёту 62 сейчас ничего не должен");
    expect(r["note"]).toContain("ссылка есть у 2 из 3 реализаций");
    expect((r["invoices"] as Row[])[0]).not.toHaveProperty("shipped");
  });

  it("все: переплата не уменьшает чужой остаток", async () => {
    const r = await base({ sets }).ask("get_unpaid_invoices", { ...period, status: "all", limit: 2 });
    expect(r).toMatchObject({ count: 5, totalAmount: 2050.1, totalPaid: 850, totalUnpaid: 1250.1 });
    expect((r["invoices"] as Row[]).length).toBe(2);
    expect(r["note"]).toContain("Показаны строки 1–2 из 5");
  });

  it("счета в разных валютах: итоги — в рублях, валюта названа у каждого счёта", async () => {
    const RUB = g("9", 643);
    const r = await base({
      sets: {
        ...sets,
        Catalog_Валюты: [
          { Ref_Key: RUB, Description: "RUB", Code: "643" },
          { Ref_Key: USD, Description: "USD", Code: "840" },
        ],
        Document_СчетНаОплатуПокупателю: [
          { ...invoice(1, 100_000, 1), ВалютаДокумента_Key: RUB },
          { ...invoice(7, 500, 2), ВалютаДокумента_Key: USD },
        ],
      },
    }).ask("get_unpaid_invoices", period);
    expect(r).toMatchObject({
      count: 2,
      totalAmount: 100_000,
      totalPaid: 100,
      totalUnpaid: 99_900,
      otherCurrencies: [{ currency: "USD", documents: 1, amount: 500 }],
    });
    expect((r["invoices"] as Row[]).map((i) => i["currency"])).toEqual(["RUB", "USD"]);
    expect(r["note"]).toContain("Итоги — в валюте RUB");
  });

  it("сальдо покупателя ровно ноль — тоже «ничего не должен»", async () => {
    const r = await base({
      sets: { ...sets, Document_СчетНаОплатуПокупателю: [invoice(7, 10, 6)] },
    }).ask("get_unpaid_invoices", period);
    expect(r["invoices"]).toMatchObject([{ customerBalance: 0 }]);
    expect(r["note"]).toContain("У 1 неоплаченных счетов");
  });

  it("период наоборот — отказ", async () => {
    const { fake } = base({ sets });
    const r = await callServer(fake.ctx, "read.analytics.get_unpaid_invoices", {
      from: "2026-10-31",
      to: "2026-10-01",
    });
    expect(r.isError).toBe(true);
    expect(r.content![0]!.text).toContain("Период задан наоборот");
  });
});

describe("get_cash_balance", () => {
  const line = (code: string, dr: number, cr = 0, holder?: number, cur?: number): Row => ({
    Account_Key: acc(code),
    ExtDimension1: holder ? BANK(holder) : "",
    ExtDimension1_Type: holder ? "StandardODATA.Catalog_БанковскиеСчета" : "StandardODATA.Undefined",
    Валюта_Key: cur ? USD : "00000000-0000-0000-0000-000000000000",
    СуммаBalanceDr: dr,
    СуммаBalanceCr: cr,
    ВалютнаяСуммаBalanceDr: cur ?? 0,
    ВалютнаяСуммаBalanceCr: 0,
  });
  const rows = [
    line("50.01", 100.1),
    line("51", 1000, 0, 1),
    line("51", 500, 0, 1), // то же место хранения — одна строка ответа
    line("51", 0, 50, 2),
    line("52", 9000, 0, 3, 100),
    line("55.03", 700, 0, 4),
    line("57.03", 30),
    line("51", 20, 20, 5), // пустой счёт в ответ не идёт
  ];
  const sets = {
    Catalog_БанковскиеСчета: [1, 2, 3, 4].map((n) => ({ Ref_Key: BANK(n), Description: `Банк ${n}` })),
    Catalog_Валюты: [{ Ref_Key: USD, Description: "USD" }],
  };

  it("итоги по видам денег, валюта отдельно, минус назван и не спрятан в итоге", async () => {
    const r = await base({ rows, sets }).ask("get_cash_balance", { asOf: ASOF });
    expect(r).toMatchObject({
      available: 10550.1,
      special: 700,
      inTransit: 30,
      byKind: { cash: 100.1, bank: 1450, currency: 9000, special: 700, transit: 30 },
    });
    const list = r["balances"] as Row[];
    expect(list).toHaveLength(6);
    expect(list.find((x) => x["holder"] === "Банк 1")).toMatchObject({ amount: 1500 });
    expect(list.find((x) => x["kind"] === "currency")).toMatchObject({
      currency: "USD",
      currencyAmount: 100,
    });
    const minus = list.find((x) => Number(x["amount"]) < 0)!;
    expect(minus).toMatchObject({ holder: "Банк 2", amount: -50, hint: expect.any(String) });
    expect(r["note"]).toContain("51 «Банк 2» -50");
    expect(list.reduce((s, x) => s + cents(x["amount"]), 0)).toBe(
      cents(r["available"]) + cents(r["special"]) + cents(r["inTransit"]),
    );
  });

  it("всё в плюсе — предупреждения о минусах нет", async () => {
    const r = await base({ rows: rows.slice(0, 1), sets }).ask("get_cash_balance");
    expect(r).toMatchObject({ available: 100.1, special: 0, inTransit: 0 });
    expect(r["note"]).not.toContain("Отрицательные");
  });
});
