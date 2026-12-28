import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { FAKE_BASE_URL, fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Последняя цена закупки по позициям (УТ 11): записи регистра «Закупки» (таблица «…_RecordType») с ключом аналитики
 * через $expand. Метрика приёмки: цена, дата, партнёр и документ последней подходящей записи совпадают с ручным
 * расчётом ниже; нулевая сумма и сторно цену не задают; каждая граница периода и каждая пачка меняют результат или
 * запрос; порядок ответа не зависит от порядка строк 1С. Данные синтетические, схема — снимок УТ 11.5.
 */

const RECORDS = "AccumulationRegister_Закупки_RecordType";
const TOOL = "read.analytics.get_last_purchase_prices";

beforeEach(() => {
  // Только Date: таймеры нужны клиенту.
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(new Date("2026-12-07T12:00:00"));
});
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

const uuid = (kind: string, i: number) => `${kind}0000000-0000-4000-8000-${String(i).padStart(12, "0")}`;
const I = (i: number) => uuid("a", i);
const P = (i: number) => uuid("f", i);
const D = (i: number) => uuid("e", i);
const CH = (i: number) => uuid("d", i);
const EMPTY = "00000000-0000-0000-0000-000000000000";

const PARTNERS = [
  { Ref_Key: P(1), Description: "Поставщик Альфа" },
  { Ref_Key: P(2), Description: "Поставщик Бета" },
];

interface Rec {
  item: number;
  period: string;
  recorder?: string;
  line?: string | number;
  quantity: number;
  sum: number;
  exVat?: number;
  partner?: number;
  operation?: string;
  type?: string;
  storno?: boolean;
  characteristic?: string;
}

const record = (r: Rec) => ({
  Period: r.period,
  Recorder: r.recorder ?? D(1),
  Recorder_Type: r.type ?? "StandardODATA.Document_ПриобретениеТоваровУслуг",
  LineNumber: String(r.line ?? 1),
  ХозяйственнаяОперация: r.operation ?? "ЗакупкаУПоставщика",
  АналитикаУчетаНоменклатуры_Key: uuid("c", r.item),
  АналитикаУчетаНоменклатуры: { Номенклатура_Key: I(r.item), Характеристика_Key: r.characteristic ?? EMPTY },
  Партнер_Key: r.partner ? P(r.partner) : EMPTY,
  Количество: r.quantity,
  Сумма: r.sum,
  СуммаБезНДС: r.exVat ?? r.sum,
  Сторно: r.storno ?? false,
});

const guidsIn = (text: string) =>
  [...text.matchAll(/guid'([0-9a-f-]{36})'/gi)].map((m) => m[1]!.toLowerCase());
const byRefs = <T extends { Ref_Key: string }>(rows: T[], filter: string) => {
  const refs = new Set(guidsIn(filter));
  return rows.filter((r) => refs.has(r.Ref_Key.toLowerCase()));
};
const bound = (filter: string, op: "ge" | "lt") =>
  new RegExp(`Period ${op} datetime'([^']+)'`).exec(filter)?.[1];

interface Item {
  item: string;
  itemRef: string;
  characteristicRef?: string;
  price: number;
  priceExVat: number;
  quantity: number;
  date: string;
  partner?: string;
  partnerRef?: string;
  documentRef: string;
  documentType: string;
  operation: string;
}
interface Result {
  database: string;
  from: string;
  to?: string;
  skippedZero: number;
  note?: string;
  items: Item[];
  notFound: string[];
}

async function setup({
  schema = "ut11",
  recs = [],
  hidden,
  itemCount = 120,
}: { schema?: FakeSchema; recs?: Rec[]; hidden?: string[]; itemCount?: number } = {}) {
  const registerQueries: FakeQuery[] = [];
  const itemRows = Array.from({ length: itemCount }, (_, k) => ({
    Ref_Key: I(k + 1),
    Description: `Товар ${k + 1}`,
    IsFolder: false,
  }));
  const rows = recs.map(record);
  const fake = fake1C(
    { READ_ONLY: "true" },
    {
      schema,
      ...(hidden ? { hidden } : {}),
      data: (q: FakeQuery) => {
        const filter = q.params.get("$filter") ?? "";
        if (q.base === RECORDS) {
          registerQueries.push(q);
          // Отбор выполняет 1С: номенклатура пачки и границы Period, порядок — Period desc.
          const refs = new Set(guidsIn(filter));
          const ge = bound(filter, "ge");
          const lt = bound(filter, "lt");
          return rows
            .filter((r) => refs.has(r.АналитикаУчетаНоменклатуры.Номенклатура_Key.toLowerCase()))
            .filter((r) => (!ge || r.Period >= ge) && (!lt || r.Period < lt))
            .sort((a, b) => (a.Period < b.Period ? 1 : a.Period > b.Period ? -1 : 0));
        }
        if (q.base === "Catalog_Партнеры") return byRefs(PARTNERS, filter);
        if (q.base === "Catalog_Номенклатура") return byRefs(itemRows, filter);
        if (q.base === "Catalog_ХарактеристикиНоменклатуры")
          return byRefs([{ Ref_Key: CH(1), Description: "Красный" }], filter);
        return undefined;
      },
    },
  );
  const [a, b] = InMemoryTransport.createLinkedPair();
  await createServer(fake.ctx).connect(a);
  const client = new Client({ name: "t", version: "1" });
  await client.connect(b);
  // Настоящий клиент: ответ проходит outputSchema.
  const call = async (args: Record<string, unknown>) => {
    const r = (await client.callTool({ name: TOOL, arguments: args })) as {
      isError?: boolean;
      structuredContent: Result;
      content: { text: string }[];
      _meta?: Record<string, string>;
    };
    return { ...r, text: r.content.map((c) => c.text).join("") };
  };
  return { call, fake, registerQueries };
}

describe("get_last_purchase_prices: последняя подходящая запись", () => {
  it("берёт самую позднюю из записей разных дат; цена, дата, поставщик и документ — как в записи", async () => {
    const { call, fake } = await setup({
      recs: [
        { item: 1, period: "2026-09-01T10:00:00", quantity: 10, sum: 1000, partner: 1, recorder: D(1) },
        {
          item: 1,
          period: "2026-11-15T12:30:00",
          quantity: 10,
          sum: 1200,
          exVat: 1000,
          partner: 2,
          recorder: D(2),
          characteristic: CH(1),
        },
        { item: 1, period: "2026-10-01T09:00:00", quantity: 4, sum: 500, partner: 1, recorder: D(3) },
        // Другая позиция не подмешивается.
        { item: 2, period: "2026-12-01T09:00:00", quantity: 2, sum: 90.5, partner: 1, recorder: D(4) },
      ],
    });
    const r = await call({ items: [I(1)] });
    expect(r.isError, r.text).toBeFalsy();
    const s = r.structuredContent;
    expect(s.items).toEqual([
      {
        item: "Товар 1",
        itemRef: I(1),
        characteristic: "Красный",
        characteristicRef: CH(1),
        price: 120,
        priceExVat: 100,
        quantity: 10,
        date: "2026-11-15",
        partner: "Поставщик Бета",
        partnerRef: P(2),
        documentRef: D(2),
        documentType: "Document_ПриобретениеТоваровУслуг",
        operation: "ЗакупкаУПоставщика",
      },
    ]);
    expect(s.notFound).toEqual([]);
    expect(s.skippedZero).toBe(0);
    expect(s.note).toBeUndefined();
    expect(s.from).toBe("2025-12-07");
    expect(s.to).toBeUndefined();
    expect(fake.violations).toEqual([]);
  });

  it("цена округляется до копеек: сумма / количество", async () => {
    const { call } = await setup({
      recs: [{ item: 1, period: "2026-11-01T00:00:00", quantity: 3, sum: 100, exVat: 83.33, partner: 1 }],
    });
    const { items } = (await call({ items: [I(1)] })).structuredContent;
    expect(items[0]).toMatchObject({ price: 33.33, priceExVat: 27.78, quantity: 3 });
  });

  it("нулевая сумма и сторно пропускаются: цену задаёт более ранняя запись; число — в skippedZero и note", async () => {
    const { call } = await setup({
      recs: [
        // Приём на комиссию: самый поздний, но суммы нет.
        { item: 1, period: "2026-12-01T10:00:00", quantity: 5, sum: 0, operation: "ПриемНаКомиссию" },
        // Сторно с положительной суммой — не цена.
        { item: 1, period: "2026-11-25T10:00:00", quantity: 5, sum: 700, storno: true },
        // Безвозмездная закупка у поставщика.
        { item: 1, period: "2026-11-24T10:00:00", quantity: 5, sum: 0 },
        { item: 1, period: "2026-11-20T10:00:00", quantity: 5, sum: 600, partner: 1, recorder: D(7) },
      ],
    });
    const r = await call({ items: [I(1)] });
    const s = r.structuredContent;
    expect(s.items[0]).toMatchObject({ price: 120, date: "2026-11-20", documentRef: D(7) });
    expect(s.skippedZero).toBe(3);
    expect(s.note).toContain("3");
    expect(s.note).toContain("нулевой суммой");
  });

  it("позиция без закупок и позиция только с нулевыми записями — в notFound, остальные на месте", async () => {
    const { call } = await setup({
      recs: [
        { item: 1, period: "2026-11-01T10:00:00", quantity: 1, sum: 10, partner: 1 },
        { item: 2, period: "2026-11-02T10:00:00", quantity: 1, sum: 0, operation: "ПриемНаКомиссию" },
      ],
    });
    const s = (await call({ items: [I(1), I(2), I(3)] })).structuredContent;
    expect(s.items.map((i) => i.itemRef)).toEqual([I(1)]);
    expect(s.notFound).toEqual([I(2), I(3)]);
    expect(s.skippedZero).toBe(1);
  });
});

describe("get_last_purchase_prices: период", () => {
  const recs: Rec[] = [
    { item: 1, period: "2025-12-06T23:00:00", quantity: 1, sum: 10, partner: 1, recorder: D(1) },
    { item: 1, period: "2026-03-10T10:00:00", quantity: 1, sum: 20, partner: 1, recorder: D(2) },
    { item: 1, period: "2026-11-20T15:00:00", quantity: 1, sum: 30, partner: 2, recorder: D(3) },
    { item: 1, period: "2026-11-21T00:00:00", quantity: 1, sum: 40, partner: 2, recorder: D(4) },
  ];
  const priceOf = async (args: object) => {
    const { call, registerQueries, fake } = await setup({ recs });
    const r = await call({ items: [I(1)], ...args });
    expect(fake.violations).toEqual([]);
    return { r, filter: registerQueries[0]?.params.get("$filter") ?? "" };
  };

  it("по умолчанию from — сегодня минус 365 дней: запись днём раньше не видна", async () => {
    const { r, filter } = await priceOf({});
    expect(r.structuredContent.from).toBe("2025-12-07");
    expect(filter).toContain("Period ge datetime'2025-12-07T00:00:00'");
    expect(filter).not.toContain("Period lt");
    expect(r.structuredContent.items[0]).toMatchObject({ price: 40, date: "2026-11-21" });
  });

  it("from сужает снизу: запись до границы не берётся, позиция уходит в notFound", async () => {
    const { r } = await priceOf({ from: "2026-12-01" });
    expect(r.structuredContent.items).toEqual([]);
    expect(r.structuredContent.notFound).toEqual([I(1)]);
    const wide = await priceOf({ from: "2025-12-06" });
    expect(wide.r.structuredContent.items[0]).toMatchObject({ price: 40 });
  });

  it("to — цена на дату: включительно по концу дня, следующая запись не видна", async () => {
    const { r, filter } = await priceOf({ to: "2026-11-20" });
    expect(filter).toContain("Period lt datetime'2026-11-21T00:00:00'");
    expect(r.structuredContent.to).toBe("2026-11-20");
    expect(r.structuredContent.items[0]).toMatchObject({
      price: 30,
      date: "2026-11-20",
      partner: "Поставщик Бета",
    });
    const early = await priceOf({ from: "2025-01-01", to: "2026-03-10" });
    expect(early.r.structuredContent.items[0]).toMatchObject({ price: 20, date: "2026-03-10" });
    const first = await priceOf({ from: "2025-01-01", to: "2025-12-06" });
    expect(first.r.structuredContent.items[0]).toMatchObject({ price: 10 });
  });

  it("неверные даты — отказ ввода без запросов к регистру", async () => {
    const { call, registerQueries } = await setup({ recs });
    const bad = await call({ items: [I(1)], from: "2026-12-01", to: "2026-11-01" });
    expect(bad.isError).toBe(true);
    expect(bad.text).toContain("позже конца");
    const early = await call({ items: [I(1)], to: "2025-01-01" });
    expect(early.isError).toBe(true);
    expect(early.text).toContain("задайте from");
    const nonexistent = await call({ items: [I(1)], from: "2026-02-30" });
    expect(nonexistent.isError).toBe(true);
    expect(registerQueries).toEqual([]);
  });
});

describe("get_last_purchase_prices: пачки, порядок, детерминизм", () => {
  it("25 позиций — 3 запроса к регистру по 10, 10 и 5, у каждого своё or-условие; справочники пачками по 20", async () => {
    const recs = Array.from({ length: 25 }, (_, k) => ({
      item: k + 1,
      period: "2026-11-01T10:00:00",
      quantity: 1,
      sum: 10 + k,
      partner: 1,
    }));
    const { call, fake, registerQueries } = await setup({ recs });
    const refs = Array.from({ length: 25 }, (_, k) => I(k + 1));
    const r = await call({ items: refs });
    expect(r.isError, r.text).toBeFalsy();
    expect(registerQueries).toHaveLength(3);
    const filters = registerQueries.map((q) => q.params.get("$filter") ?? "");
    const nav = "АналитикаУчетаНоменклатуры/Номенклатура_Key";
    expect(filters.map((f) => guidsIn(f))).toEqual([refs.slice(0, 10), refs.slice(10, 20), refs.slice(20)]);
    expect(filters[0]).toBe(
      `(${refs
        .slice(0, 10)
        .map((x) => `${nav} eq guid'${x}'`)
        .join(" or ")}) and Period ge datetime'2025-12-07T00:00:00'`,
    );
    // Последняя пачка из пяти — тоже в скобках; одна позиция в пачке — без них (как or() репозитория).
    expect(filters[2]).toMatch(/^\(.+\) and Period ge/);
    for (const q of registerQueries) {
      expect(q.params.get("$expand")).toBe("АналитикаУчетаНоменклатуры");
      expect(q.params.get("$orderby")).toBe("Period desc");
      expect(q.params.get("$select")).toContain(`${nav}`);
    }
    expect(r.structuredContent.items).toHaveLength(25);
    // Норма: 3 запроса регистра + 2 номенклатуры (25 / 20) + 1 партнёров (один поставщик).
    const count = (name: string) => fake.requests.filter((q) => q.resource.startsWith(name)).length;
    expect(count(RECORDS)).toBe(3);
    expect(count("Catalog_Номенклатура")).toBe(2);
    expect(count("Catalog_Партнеры")).toBe(1);
    expect(fake.violations).toEqual([]);
  });

  it("порядок items — как во входном списке, а не по дате; повторы и запись ссылки иначе не плодят строк", async () => {
    const { call } = await setup({
      recs: [
        { item: 1, period: "2026-11-30T10:00:00", quantity: 1, sum: 11, partner: 1 },
        { item: 2, period: "2026-10-01T10:00:00", quantity: 1, sum: 22, partner: 1 },
        { item: 3, period: "2026-11-01T10:00:00", quantity: 1, sum: 33, partner: 1 },
      ],
    });
    const r = await call({
      items: [I(3), I(2), I(9), I(1), `{${I(2).toUpperCase()}}`, I(3)],
    });
    const s = r.structuredContent;
    expect(s.items.map((i) => i.itemRef)).toEqual([I(3), I(2), I(1)]);
    expect(s.items.map((i) => i.price)).toEqual([33, 22, 11]);
    expect(s.notFound).toEqual([I(9)]);
  });

  it("одинаковый Period: больше количество; при равенстве — Recorder, затем номер строки числом; порядок строк 1С не влияет", async () => {
    const same = "2026-11-10T10:00:00";
    const variants: Rec[][] = [
      // Разное количество: выигрывает большее, хотя оно в списке раньше или позже.
      [
        { item: 1, period: same, quantity: 5, sum: 500, recorder: D(1) },
        { item: 1, period: same, quantity: 8, sum: 640, recorder: D(2) },
      ],
      // Равное количество, разные регистраторы: меньший Recorder.
      [
        { item: 2, period: same, quantity: 4, sum: 400, recorder: D(6) },
        { item: 2, period: same, quantity: 4, sum: 480, recorder: D(5) },
      ],
      // Один регистратор и количество: номер строки «2» раньше «10» (строка Int64 — число, а не текст).
      [
        { item: 3, period: same, quantity: 1, sum: 30, recorder: D(1), line: "10" },
        { item: 3, period: same, quantity: 1, sum: 20, recorder: D(1), line: "2" },
      ],
    ];
    const expected = [
      { price: 80, quantity: 8, documentRef: D(2) },
      { price: 120, quantity: 4, documentRef: D(5) },
      { price: 20, quantity: 1, documentRef: D(1) },
    ];
    for (const reverse of [false, true]) {
      const recs = variants.flatMap((v) => (reverse ? [...v].reverse() : v));
      const { call } = await setup({ recs });
      const s = (await call({ items: [I(1), I(2), I(3)] })).structuredContent;
      expect(s.items.map(({ price, quantity, documentRef }) => ({ price, quantity, documentRef }))).toEqual(
        expected,
      );
    }
  });

  it("100 позиций с названиями помещаются в ответ без обрезки", async () => {
    const recs = Array.from({ length: 100 }, (_, k) => ({
      item: k + 1,
      period: "2026-11-01T10:00:00",
      recorder: D(k + 1),
      quantity: 3,
      sum: 300 + k,
      partner: 1 + (k % 2),
    }));
    const { call, registerQueries } = await setup({ recs });
    const r = await call({ items: Array.from({ length: 100 }, (_, k) => I(k + 1)) });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent.items).toHaveLength(100);
    expect(registerQueries).toHaveLength(10);
    expect(r.text.length).toBeLessThan(50_000);
  });
});

describe("get_last_purchase_prices: отказы и подделка", () => {
  it("в Бухгалтерии регистра «Закупки» нет — отказ с адресом замены, запросов к регистру нет", async () => {
    const { call, fake } = await setup({ schema: "bp30" });
    const r = await call({ items: [I(1)] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Бухгалтерии");
    expect(r.text).toContain("get_purchases_breakdown");
    expect(fake.requests.filter((q) => q.resource.startsWith("AccumulationRegister_Закупки"))).toEqual([]);
    expect(fake.violations).toEqual([]);
  });

  it("в УТ регистр не опубликован — понятный отказ «не опубликовано», а не пустой ответ", async () => {
    const { call, fake } = await setup({
      hidden: [RECORDS, "AccumulationRegister_Закупки"],
      recs: [{ item: 1, period: "2026-11-01T10:00:00", quantity: 1, sum: 10 }],
    });
    const r = await call({ items: [I(1)] });
    expect(r.isError).toBe(true);
    expect(r._meta?.["odata-1c/errorKind"]).toBe("not_published");
    expect(r.text).toContain("Закупки");
    expect(fake.violations).toEqual([]);
  });

  it("неверный ввод: пустой список, не GUID, больше 100 позиций, неверная дата", async () => {
    const { call } = await setup({});
    for (const args of [
      { items: [] },
      { items: ["не-гуид"] },
      { items: Array.from({ length: 101 }, (_, k) => I(k + 1)) },
      { items: [I(1)], from: "01.12.2026" },
    ])
      expect((await call(args)).isError, JSON.stringify(args).slice(0, 60)).toBe(true);
  });

  it("подделка: поле после «/» проверяется по типу навигации — несуществующее поле даёт 400 и violation", async () => {
    const { fake } = await setup({});
    const get = async (filter: string) =>
      fetch(
        `${FAKE_BASE_URL}${RECORDS}?$format=json&$expand=${encodeURIComponent("АналитикаУчетаНоменклатуры")}` +
          `&$filter=${encodeURIComponent(filter)}`,
      );
    const good = await get(`АналитикаУчетаНоменклатуры/Номенклатура_Key eq guid'${I(1)}'`);
    expect(good.status).toBe(200);
    expect(fake.violations).toEqual([]);
    const bad = await get(`АналитикаУчетаНоменклатуры/НетТакогоПоля eq guid'${I(1)}'`);
    expect(bad.status).toBe(400);
    expect(fake.violations).toHaveLength(1);
    expect(fake.violations[0]).toContain("НетТакогоПоля");
  });
});
