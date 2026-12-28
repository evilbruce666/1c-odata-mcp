import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Незакрытые заказы поставщикам (УТ 11): регистр «Заказы поставщикам» + шапки заказов. Метрика приёмки: строки,
 * итоги и порядок совпадают с ручным расчётом ниже; каждый отбор меняет результат; страницы длинного списка через
 * настоящий клиент дают каждую строку ровно по разу. Данные синтетические, схема — снимок УТ 11.5.
 */

const REGISTER = "AccumulationRegister_ЗаказыПоставщикам";
const TOOL = "read.analytics.get_open_supplier_orders";

beforeEach(() => {
  // Только Date: таймеры нужны кэшу страниц и клиенту.
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(new Date("2026-12-07T12:00:00"));
});
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

const uuid = (kind: string, i: number) => `${kind}0000000-0000-4000-8000-${String(i).padStart(12, "0")}`;
const O = (i: number) => uuid("e", i);
const P = (i: number) => uuid("f", i);
const K = (i: number) => uuid("c", i);
const I = (i: number) => uuid("a", i);
const W = (i: number) => uuid("b", i);
const CH = (i: number) => uuid("d", i);
const EMPTY = "00000000-0000-0000-0000-000000000000";
const NO_DATE = "0001-01-01T00:00:00";

const PARTNERS = [
  { Ref_Key: P(1), Description: "Партнёр Альфа" },
  { Ref_Key: P(2), Description: "Партнёр Бета" },
];
const ITEMS = [
  { Ref_Key: I(1), Description: "Товар Первый", IsFolder: false },
  { Ref_Key: I(2), Description: "Товар Второй", IsFolder: false },
  { Ref_Key: I(3), Description: "Товар Третий", IsFolder: false },
];
const WAREHOUSES = [
  { Ref_Key: W(1), Description: "Склад Центральный", ТипСклада: "ОптовыйСклад", IsFolder: false },
  { Ref_Key: W(2), Description: "Склад Запасной", ТипСклада: "ОптовыйСклад", IsFolder: false },
];

const header = (
  n: number,
  number: string,
  date: string,
  partner: number,
  counterparty: number,
  arrival: string,
  wished: string,
) => ({
  Ref_Key: O(n),
  Number: number,
  Date: `${date}T10:00:00`,
  Партнер_Key: P(partner),
  Контрагент_Key: K(counterparty),
  ДатаПоступления: arrival,
  ЖелаемаяДатаПоступления: wished,
});

// Сегодня 2026-12-07. Ожидаемая дата — ДатаПоступления, а если она пустая, то желаемая.
const HEADERS = [
  // Дата поступления важнее желаемой (2026-11-20): ожидаем 2026-12-01 — просрочен.
  header(1, "ЗП-001", "2026-11-01", 1, 1, "2026-12-01T00:00:00", "2026-11-20T00:00:00"),
  // Дата поступления пустая — желаемая 2026-12-20: не просрочен.
  header(2, "ЗП-002", "2026-11-15", 2, 2, NO_DATE, "2026-12-20T00:00:00"),
  // Ни той, ни другой: без ожидаемой даты, не просрочен.
  header(3, "ЗП-003", "2026-10-10", 1, 1, NO_DATE, NO_DATE),
  // Вчера: просрочен на день.
  header(4, "ЗП-004", "2026-11-05", 2, 2, "2026-12-06T00:00:00", "2026-12-30T00:00:00"),
];

const row = (
  order: number,
  item: number,
  wh: number,
  line: number,
  ordered: number,
  notReceived: number,
  amount: number,
  ch = EMPTY,
) => ({
  ЗаказПоставщику_Key: O(order),
  Номенклатура_Key: I(item),
  Характеристика_Key: ch,
  КодСтроки: line,
  Склад_Key: W(wh),
  ЗаказаноBalance: ordered,
  КОформлениюBalance: notReceived,
  КПоступлениюBalance: 0,
  СуммаBalance: amount,
});

const BALANCE = [
  row(1, 1, 1, 1, 10, 10, 1000),
  row(1, 2, 2, 2, 5, 5, 250.5, CH(1)),
  row(2, 1, 1, 1, 4, 3, 120),
  row(3, 3, 2, 1, 2, 2, 80),
  row(4, 2, 1, 1, 7, 7, 70),
  // Закрытая строка: 1С отдаёт её только без отбора «КОформлению ≠ 0».
  row(1, 3, 1, 3, 1, 0, 0),
];

const guidsIn = (text: string) =>
  [...text.matchAll(/guid'([0-9a-f-]{36})'/gi)].map((m) => m[1]!.toLowerCase());

const byRefs = <T extends { Ref_Key: string }>(rows: T[], filter: string) => {
  const refs = new Set(guidsIn(filter));
  return rows.filter((r) => refs.has(r.Ref_Key.toLowerCase()));
};

interface Item {
  orderRef: string;
  orderNumber: string;
  orderDate?: string;
  partner?: string;
  partnerRef?: string;
  counterpartyRef?: string;
  item?: string;
  itemRef?: string;
  characteristic?: string;
  characteristicRef?: string;
  warehouse?: string;
  warehouseRef?: string;
  ordered: number;
  notReceived: number;
  amount: number;
  expectedDate?: string;
  overdue: boolean;
}
interface Orders {
  count: number;
  orders: number;
  totalOrdered: number;
  totalNotReceived: number;
  totalAmount: number;
  totalOverdue: number;
  items: Item[];
  note?: string;
  nextOffset?: number;
  truncated?: boolean;
}

async function setup({
  schema = "ut11",
  balance = BALANCE,
  headers = HEADERS,
  hidden,
}: {
  schema?: FakeSchema;
  balance?: ReturnType<typeof row>[];
  headers?: typeof HEADERS;
  hidden?: string[];
} = {}) {
  const registerQueries: FakeQuery[] = [];
  const fake = fake1C(
    { READ_ONLY: "true" },
    {
      schema,
      ...(hidden ? { hidden } : {}),
      data: (q: FakeQuery) => {
        const filter = q.params.get("$filter") ?? "";
        if (q.fn === "Balance" && q.base === REGISTER) {
          registerQueries.push(q);
          // Отбор выполняет 1С: без него закрытая строка попала бы в ответ.
          return filter.includes("КОформлениюBalance ne 0")
            ? balance.filter((r) => r.КОформлениюBalance !== 0)
            : balance;
        }
        if (q.base === "Document_ЗаказПоставщику") return byRefs(headers, filter);
        if (q.base === "Catalog_Партнеры") return byRefs(PARTNERS, filter);
        if (q.base === "Catalog_Номенклатура") return byRefs(ITEMS, filter);
        if (q.base === "Catalog_Склады") return byRefs(WAREHOUSES, filter);
        return undefined;
      },
    },
  );
  const [a, b] = InMemoryTransport.createLinkedPair();
  await createServer(fake.ctx).connect(a);
  const client = new Client({ name: "t", version: "1" });
  await client.connect(b);
  // Настоящий клиент: ответ проходит outputSchema.
  const call = async (args: Record<string, unknown> = {}) => {
    const r = (await client.callTool({ name: TOOL, arguments: args })) as {
      isError?: boolean;
      structuredContent: Orders;
      content: { text: string }[];
    };
    return { ...r, text: r.content.map((c) => c.text).join("") };
  };
  return { call, fake, registerQueries };
}

const numbers = (s: Orders) => s.items.map((i) => `${i.orderNumber}/${i.itemRef}`);

describe("get_open_supplier_orders: строки, итоги, названия", () => {
  it("строки нескольких заказов и складов совпадают с ручным расчётом, порядок по ожидаемой дате", async () => {
    const { call, fake } = await setup({ hidden: ["Catalog_ХарактеристикиНоменклатуры"] });
    const r = await call();
    expect(r.isError, r.text).toBeFalsy();
    const s = r.structuredContent;
    // Ожидаемые даты: ЗП-001 — 12-01 (две строки), ЗП-004 — 12-06, ЗП-002 — 12-20, ЗП-003 — без даты (в конце).
    expect(numbers(s)).toEqual([
      `ЗП-001/${I(1)}`,
      `ЗП-001/${I(2)}`,
      `ЗП-004/${I(2)}`,
      `ЗП-002/${I(1)}`,
      `ЗП-003/${I(3)}`,
    ]);
    // Закрытая строка (КОформлению = 0) не входит. 10+5+4+7+2; 10+5+3+7+2; 1000+250.5+120+70+80.
    expect(s.count).toBe(5);
    expect(s.orders).toBe(4);
    expect(s.totalOrdered).toBe(28);
    expect(s.totalNotReceived).toBe(27);
    expect(s.totalAmount).toBe(1520.5);
    // Просрочены ЗП-001 (10 + 5) и ЗП-004 (7).
    expect(s.totalOverdue).toBe(22);
    expect(s.items[0]).toEqual({
      orderRef: O(1),
      orderNumber: "ЗП-001",
      orderDate: "2026-11-01",
      partner: "Партнёр Альфа",
      partnerRef: P(1),
      counterpartyRef: K(1),
      item: "Товар Первый",
      itemRef: I(1),
      warehouse: "Склад Центральный",
      warehouseRef: W(1),
      ordered: 10,
      notReceived: 10,
      amount: 1000,
      expectedDate: "2026-12-01",
      overdue: true,
    });
    // Частично оформленная строка: заказано 4, осталось 3.
    expect(s.items[3]).toMatchObject({ ordered: 4, notReceived: 3, amount: 120, partner: "Партнёр Бета" });
    // Характеристика: справочник не опубликован — только ссылка, и об этом сказано.
    expect(s.items[1]).toMatchObject({ characteristicRef: CH(1), warehouse: "Склад Запасной" });
    expect(s.note).toContain("характеристик не опубликован");
    expect(fake.violations).toEqual([]);
  });

  it("запросов к 1С: регистр один, шапки одной пачкой, справочники по одному", async () => {
    const { call, fake, registerQueries } = await setup();
    await call();
    const count = (name: string) => fake.requests.filter((q) => q.resource.startsWith(name)).length;
    expect(registerQueries).toHaveLength(1);
    expect(count("Document_ЗаказПоставщику")).toBe(1);
    expect(count("Catalog_Партнеры")).toBe(1);
    expect(count("Catalog_Номенклатура")).toBe(1);
    expect(count("Catalog_Склады")).toBe(1);
  });

  it("запрос к регистру идёт с отбором КОформлениюBalance ne 0 на стороне 1С", async () => {
    const { call, registerQueries } = await setup();
    await call();
    expect(registerQueries[0]!.params.get("$filter")).toBe("КОформлениюBalance ne 0");
  });
});

describe("get_open_supplier_orders: ожидаемая дата и просрочка", () => {
  it("ДатаПоступления важнее желаемой; пустая — берётся желаемая; обе пустые — без даты и не просрочен", async () => {
    const { call } = await setup();
    const s = (await call()).structuredContent;
    const of = (n: string) => s.items.find((i) => i.orderNumber === n)!;
    expect(of("ЗП-001")).toMatchObject({ expectedDate: "2026-12-01", overdue: true });
    expect(of("ЗП-002")).toMatchObject({ expectedDate: "2026-12-20", overdue: false });
    expect(of("ЗП-003").expectedDate).toBeUndefined();
    expect(of("ЗП-003").overdue).toBe(false);
    expect(of("ЗП-004")).toMatchObject({ expectedDate: "2026-12-06", overdue: true });
  });

  it("просрочка считается от сегодняшней даты: на день раньше дата 12-06 ещё не прошла", async () => {
    vi.setSystemTime(new Date("2026-12-06T12:00:00"));
    const { call } = await setup();
    const s = (await call()).structuredContent;
    // Сегодня 12-06: ЗП-004 (12-06) не просрочен, ЗП-001 (12-01) — да.
    expect(s.items.filter((i) => i.overdue).map((i) => i.orderNumber)).toEqual(["ЗП-001", "ЗП-001"]);
    expect(s.totalOverdue).toBe(15);
  });
});

describe("get_open_supplier_orders: отборы", () => {
  it("warehouses оставляет строки склада и меняет итоги", async () => {
    const { call } = await setup();
    const s = (await call({ warehouses: [W(1)] })).structuredContent;
    expect(numbers(s)).toEqual([`ЗП-001/${I(1)}`, `ЗП-004/${I(2)}`, `ЗП-002/${I(1)}`]);
    expect(s.totalNotReceived).toBe(20);
    const other = (await call({ warehouses: [`{${W(2).toUpperCase()}}`] })).structuredContent;
    expect(numbers(other)).toEqual([`ЗП-001/${I(2)}`, `ЗП-003/${I(3)}`]);
  });

  it("partners оставляет заказы партнёра (по шапке) и меняет итоги", async () => {
    const { call } = await setup();
    const alpha = (await call({ partners: [P(1)] })).structuredContent;
    expect(numbers(alpha)).toEqual([`ЗП-001/${I(1)}`, `ЗП-001/${I(2)}`, `ЗП-003/${I(3)}`]);
    expect(alpha.orders).toBe(2);
    expect(alpha.totalAmount).toBe(1330.5);
    const beta = (await call({ partners: [P(2)] })).structuredContent;
    expect(beta.items.map((i) => i.orderNumber)).toEqual(["ЗП-004", "ЗП-002"]);
  });

  it("overdueOnly оставляет только просроченные, итоги — по ним", async () => {
    const { call } = await setup();
    const s = (await call({ overdueOnly: true })).structuredContent;
    expect(s.items.every((i) => i.overdue)).toBe(true);
    expect(numbers(s)).toEqual([`ЗП-001/${I(1)}`, `ЗП-001/${I(2)}`, `ЗП-004/${I(2)}`]);
    expect(s.totalNotReceived).toBe(22);
    expect(s.totalOverdue).toBe(22);
  });

  it("отбор без совпадений — пустой ответ с примечанием, а не отказ", async () => {
    const { call } = await setup();
    const r = await call({ partners: [P(9)] });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent.count).toBe(0);
    expect(r.structuredContent.note).toContain("нет");
  });

  it("строка заказа без шапки остаётся в итогах, об этом сказано", async () => {
    const { call } = await setup({ headers: HEADERS.slice(1) });
    const r = await call();
    const s = r.structuredContent;
    expect(s.count).toBe(5);
    expect(s.note).toContain("шапка заказа не прочитана");
    expect(s.items.some((i) => i.orderRef === O(1) && !i.partner && !i.expectedDate)).toBe(true);
  });
});

describe("get_open_supplier_orders: отказы", () => {
  it("регистр не опубликован — отказ с названием регистра", async () => {
    const { call, fake } = await setup({ hidden: [REGISTER] });
    const r = await call();
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Заказы поставщикам");
    expect(fake.violations).toEqual([]);
  });

  it("документ «Заказ поставщику» не опубликован — отказ с его названием", async () => {
    const { call } = await setup({ hidden: ["Document_ЗаказПоставщику"] });
    const r = await call();
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Заказ поставщику");
  });

  it("в Бухгалтерии — отказ", async () => {
    const { call } = await setup({ schema: "bp30" });
    const r = await call();
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Заказы поставщикам");
  });
});

describe("get_open_supplier_orders: страницы", () => {
  /** Заказ на каждую строку: номера разные, ожидаемые даты повторяются — порядок держат хвостовые ключи. */
  const many = (n: number) => {
    const headers = Array.from({ length: n }, (_, i) =>
      header(
        100 + i,
        `ЗП-${String(i).padStart(4, "0")}`,
        "2026-11-01",
        1 + (i % 2),
        1,
        i % 7 === 0 ? NO_DATE : `2026-12-${String(1 + (i % 28)).padStart(2, "0")}T00:00:00`,
        NO_DATE,
      ),
    );
    const balance = Array.from({ length: n }, (_, i) => row(100 + i, 1 + (i % 3), 1 + (i % 2), 1, 1, 1, 10));
    return { headers, balance };
  };

  async function allPages(args: object, n: number, data = many(n)) {
    const { call, fake, registerQueries } = await setup(data);
    const seen: string[] = [];
    let offset = 0;
    let first: Orders | undefined;
    for (let page = 0; page < 200; page++) {
      const r = await call({ ...args, offset });
      expect(r.isError, r.text).toBeFalsy();
      const s = r.structuredContent;
      first ??= s;
      // Итоги и count — по всему отбору на каждой странице.
      expect(s.count).toBe(n);
      expect(s.totalNotReceived).toBe(n);
      seen.push(...s.items.map((i) => i.orderRef));
      if (s.nextOffset === undefined) break;
      offset = s.nextOffset;
    }
    return { seen, first: first!, fake, registerQueries };
  }

  it("все страницы по limit — без пропусков и повторов, регистр читается один раз", async () => {
    const { seen, fake, registerQueries } = await allPages({ limit: 7 }, 45);
    expect(seen).toHaveLength(45);
    expect(new Set(seen).size).toBe(45);
    expect(registerQueries).toHaveLength(1);
    expect(fake.violations).toEqual([]);
  });

  it("список длиннее limit по умолчанию (200) читается до конца", async () => {
    const { seen } = await allPages({}, 330);
    expect(seen).toHaveLength(330);
    expect(new Set(seen).size).toBe(330);
  });

  it("порядок страниц тот же, что у одного большого ответа", async () => {
    const data = many(30);
    const { call } = await setup(data);
    const whole = (await call({ limit: 100 })).structuredContent.items.map((i) => i.orderRef);
    const parts: string[] = [];
    let offset = 0;
    for (let page = 0; page < 20; page++) {
      const s = (await call({ limit: 4, offset })).structuredContent;
      parts.push(...s.items.map((i) => i.orderRef));
      if (s.nextOffset === undefined) break;
      offset = s.nextOffset;
    }
    expect(parts).toEqual(whole);
  });
});

describe("КА 2.6: измерение «ЗаказПоставщику» составное", () => {
  it("ответ тот же, что в УТ; «_Key» не запрашивается; документ другого вида не попадает", async () => {
    const ut = await setup();
    const expected = (await ut.call()).structuredContent;

    const { call, fake } = await setup();
    const client = fake.conn.client;
    const meta = await fake.conn.getMetadata();
    const name = `${REGISTER}_RecordType`;
    const type = meta.entities.get(name)!;
    const order = type.properties.find((p) => p.name === "ЗаказПоставщику_Key")!;
    const properties = [
      ...type.properties.filter((p) => p !== order),
      { ...order, name: "ЗаказПоставщику", type: "Edm.String" },
      { ...order, name: "ЗаказПоставщику_Type", type: "Edm.String" },
    ];
    vi.spyOn(client, "getMetadata").mockResolvedValue({
      ...meta,
      entities: new Map([...meta.entities, [name, { ...type, properties }]]),
    });
    const real = client.getCollection.bind(client);
    const asked: string[] = [];
    vi.spyOn(client, "getCollection").mockImplementation(async (path: string) => {
      const url = decodeURIComponent(path);
      if (!url.startsWith(`${REGISTER}/Balance`)) return real(path);
      asked.push(url);
      const poly = ({ ЗаказПоставщику_Key, ...r }: ReturnType<typeof row>, doc: string) => ({
        ...r,
        ЗаказПоставщику: ЗаказПоставщику_Key,
        ЗаказПоставщику_Type: `StandardODATA.${doc}`,
      });
      return {
        value: [
          ...BALANCE.filter((r) => r.КОформлениюBalance !== 0).map((r) =>
            poly(r, "Document_ЗаказПоставщику"),
          ),
          poly(row(9, 1, 1, 1, 100, 100, 9999), "Document_ЗаказПереработчику"),
        ] as never[],
      };
    });

    const r = await call();
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent.items).toEqual(expected.items);
    expect(r.structuredContent.totalAmount).toBe(expected.totalAmount);
    expect(asked.length).toBeGreaterThan(0);
    for (const url of asked) {
      expect(url).toContain("ЗаказПоставщику,ЗаказПоставщику_Type");
      expect(url).not.toContain("ЗаказПоставщику_Key");
    }
  });
});
