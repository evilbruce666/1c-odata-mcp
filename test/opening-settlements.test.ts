import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as ORG } from "./helpers/metadata-snapshot.js";

/**
 * Ввод остатков расчётов: договоры, документы и движения — как на живых КА 2.6, УТ 11 и Рознице 3.0 (29.12.2026).
 * Данные вымышленные.
 */
const TOOL = "write.money.create_opening_settlements";
const TRADE = "Document_ВводОстатков";
const TRADE_NEW = "Document_ВводОстатковВзаиморасчетов";
const UNF = "Document_ВводНачальныхОстатков";
const id = (n: string) => `aaaaaaaa-0000-4000-8000-0000000${n}`;
const CP = id("0ca01");
const PARTNER = id("0cb01");
const BUY = id("0cc01");
const SUP = id("0cc02");
const BY_ORDERS = id("0cc03");
const MARKED = id("0cc04");
const FOREIGN = id("0cc05");
const CURRENCY = id("0cc06");
const DOC = id("0cd01");
const USD = id("0ce01");

const contract = (Ref_Key: string, kind: string, over: Record<string, unknown> = {}) => ({
  Ref_Key,
  Description: "Договор",
  DeletionMark: false,
  Организация_Key: ORG,
  Контрагент_Key: CP,
  Owner: CP,
  Партнер_Key: PARTNER,
  ТипДоговора: kind,
  ВидДоговора: kind,
  ПорядокРасчетов: "ПоДоговорамКонтрагентов",
  ВалютаВзаиморасчетов_Key: ORG,
  ВалютаРасчетов_Key: ORG,
  ...over,
});
const CONTRACTS = [
  contract(BUY, "СПокупателем"),
  contract(SUP, "СПоставщиком"),
  contract(BY_ORDERS, "СПокупателем", { ПорядокРасчетов: "ПоЗаказам" }),
  contract(MARKED, "СПокупателем", { DeletionMark: true }),
  contract(FOREIGN, "СПокупателем", { Организация_Key: id("0cf01") }),
  contract(CURRENCY, "СПокупателем", { ВалютаВзаиморасчетов_Key: USD, ВалютаРасчетов_Key: USD }),
];

const dirs: string[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

interface Options {
  /** Уже введённые документы: набор → строки. */
  entered?: Record<string, Array<Record<string, unknown>>>;
  /** Проведённый документ и его движения: регистр → суммы. */
  doc?: Record<string, unknown>;
  movements?: Record<string, number[]>;
  /** Первая запись дошла до 1С, а ответ потерян: дальше документ есть в базе. */
  lostReply?: boolean;
  /** Документ есть в 1С, но не в «Составе OData». */
  hidden?: string;
}

function setup(schema: FakeSchema, o: Options = {}) {
  const dir = mkdtempSync(join(tmpdir(), "1c-odata-opening-"));
  dirs.push(dir);
  const posts: Array<{ set: string; body: Record<string, unknown> }> = [];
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
        if (q.base === "Catalog_ДоговорыКонтрагентов")
          return CONTRACTS.filter((c) => (q.params.get("$filter") ?? "").includes(c.Ref_Key));
        if ([TRADE, TRADE_NEW, UNF].includes(q.base)) {
          const filter = q.params.get("$filter") ?? "";
          if (filter.includes("DeletionMark eq false"))
            return [
              ...(o.entered?.[q.base] ?? []),
              ...posts.filter((p) => p.set === q.base).map((p) => ({ Number: "0009", ...p.body })),
            ];
          // Сверка движений читает только строки расчётов; остальные чтения документа — синтетика с признаком проведения.
          return o.doc && (q.params.get("$select") ?? "").startsWith("РасчетыС")
            ? [{ Ref_Key: DOC, ...o.doc }]
            : undefined;
        }
        if (q.base.endsWith("_RecordType") && o.movements)
          return (o.movements[q.base.replace(/^AccumulationRegister_|_RecordType$/g, "")] ?? []).map(
            (Сумма) => ({
              Сумма,
              Active: true,
            }),
          );
        return undefined;
      },
    },
  );
  if (o.hidden) {
    const published = fake.conn.available.bind(fake.conn);
    fake.conn.available = async () => new Set([...(await published())].filter((n) => n !== o.hidden));
  }
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = decodeURIComponent(
      typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
    );
    const set = /odata\/standard\.odata\/([^?(/]+)/.exec(url)?.[1] ?? "";
    if (init?.method === "POST" && set.startsWith("Document_") && !/\/(Unp|P)ost/.test(url)) {
      posts.push({ set, body: JSON.parse(String(init.body)) as Record<string, unknown> });
      if (o.lostReply)
        throw Object.assign(new Error("The operation was aborted due to timeout"), { name: "TimeoutError" });
    }
    return inner(input, init);
  });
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
    return { ...r, sc: r.structuredContent ?? {}, text: r.content.map((c) => c.text).join("") };
  };
  const enter = (balance: string, line: Record<string, unknown>, over: Record<string, unknown> = {}) =>
    call(TOOL, { balance, date: "2026-12-31", lines: [line], ...over });
  return { call, enter, posts, fake };
}
const rowOf = (r: { sc: Record<string, unknown> }, table: string) =>
  ((r.sc["payload"] as Record<string, unknown>)[table] as Array<Record<string, unknown>>)[0]!;

describe("УТ, КА и ERP: «Ввод остатков»", () => {
  it.each([
    ["customer_debt", BUY, "ВводОстатковЗадолженностиКлиентов"],
    ["customer_advance", BUY, "ВводОстатковАвансовКлиентов"],
    ["supplier_debt", SUP, "ВводОстатковЗадолженностиПоставщикам"],
    ["supplier_advance", SUP, "ВводОстатковАвансовПоставщикам"],
  ])(
    "%s — своя операция, объект расчётов — договор, партнёр и контрагент — из договора",
    async (b, ref, op) => {
      const s = setup("ut11");
      const p = await s.enter(b, { contractRef: ref, amount: 150.5 });
      expect(p.isError, p.text.slice(0, 400)).toBeFalsy();
      const r = await s.enter(
        b,
        { contractRef: ref, amount: 150.5 },
        { confirm: true, operationId: p.sc["operationId"] },
      );
      expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
      expect(s.posts.map((x) => x.set)).toEqual([TRADE]);
      expect(s.posts[0]!.body).toMatchObject({
        Date: "2026-12-31T12:00:00",
        Организация_Key: ORG,
        ХозяйственнаяОперация: op,
        ОтражатьВОперативномУчете: true,
        РасчетыСПартнерами: [
          {
            Партнер_Key: PARTNER,
            Контрагент: CP,
            Договор_Key: ref,
            ОбъектРасчетов: ref,
            ОбъектРасчетов_Type: "StandardODATA.Catalog_ДоговорыКонтрагентов",
            Сумма: 150.5,
            СуммаРегл: 150.5,
            СуммаУпр: 150.5,
          },
        ],
      });
      expect(s.fake.violations).toEqual([]);
    },
  );

  it("срок оплаты и исходный документ — в строке; без срока — предупреждение о просрочке, у аванса срока нет", async () => {
    const s = setup("ut11");
    const r = await s.enter("customer_debt", {
      contractRef: BUY,
      amount: 10,
      dueDate: "2027-01-20",
      documentNumber: "15",
      documentDate: "2026-12-10",
    });
    expect(rowOf(r, "РасчетыСПартнерами")).toMatchObject({
      ДатаПлатежа: "2027-01-20T00:00:00",
      НомерРасчетногоДокумента: "15",
      ДатаРасчетногоДокумента: "2026-12-10T00:00:00",
    });
    expect(r.text).not.toContain("просроченные");
    const plain = await s.enter("customer_debt", { contractRef: BUY, amount: 10 });
    expect(rowOf(plain, "РасчетыСПартнерами")["ДатаПлатежа"]).toBe("2026-12-31T00:00:00");
    expect(plain.text).toContain("просроченные");
    const advance = await s.enter("customer_advance", {
      contractRef: BUY,
      amount: 10,
      dueDate: "2027-01-20",
    });
    expect(advance.isError).toBe(true);
    expect(advance.text).toContain("не для аванса");
  });

  it.each([
    ["договор по заказам", BY_ORDERS, "ПоЗаказам"],
    ["договор другого вида", SUP, "СПокупателем"],
    ["помеченный договор", MARKED, "помечен на удаление"],
    ["договор другой организации", FOREIGN, "другой организации"],
    ["валютный договор", CURRENCY, "в валюте"],
    ["неизвестный договор", id("0cc99"), "не найден"],
  ])("%s — отказ без записи", async (_n, ref, text) => {
    const s = setup("ut11");
    const r = await s.enter("customer_debt", { contractRef: ref, amount: 10 });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(s.posts).toEqual([]);
  });

  it("чужой контрагент и один договор двумя строками — отказ", async () => {
    const s = setup("ut11");
    const owner = await s.enter("customer_debt", { contractRef: BUY, amount: 1, counterpartyRef: USD });
    expect(owner.text).toContain("другому контрагенту");
    const twice = await s.call(TOOL, {
      balance: "customer_debt",
      date: "2026-12-31",
      lines: [
        { contractRef: BUY, amount: 1 },
        { contractRef: BUY.toUpperCase(), amount: 2 },
      ],
    });
    expect(twice.isError).toBe(true);
    expect(twice.text).toContain("сложите суммы");
  });

  it.each([
    ["тем же документом", TRADE, { Договор_Key: BUY }],
    ["новым документом 1С", TRADE_NEW, { Договор: BUY }],
    ["новым документом без договора в строке", TRADE_NEW, { Договор: "", ОбъектРасчетов: BUY }],
  ])("остаток уже введён %s — отказ, а с allowRepeat — запись с заметкой", async (_n, set, row) => {
    const s = setup("ut11", {
      entered: {
        [set]: [{ Ref_Key: DOC, Number: "0001", Date: "2026-12-31T12:00:00", РасчетыСПартнерами: [row] }],
      },
    });
    const r = await s.enter("customer_debt", { contractRef: BUY, amount: 10 });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("удвоит остаток");
    const again = await s.enter("customer_debt", { contractRef: BUY, amount: 10 }, { allowRepeat: true });
    expect(again.isError, again.text.slice(0, 300)).toBeFalsy();
    expect(JSON.stringify(again.sc["notes"])).toContain("суммы сложатся");
  });

  it("новый документ 1С закрыт в OData — ответ говорит, что повтор в нём не проверен", async () => {
    const line = { contractRef: BUY, amount: 10 };
    const closed = await setup("ut11", { hidden: TRADE_NEW }).enter("customer_debt", line);
    expect(closed.isError, closed.text.slice(0, 300)).toBeFalsy();
    expect(JSON.stringify(closed.sc["notes"])).toMatch(
      /Повтор проверен не полностью: Document_ВводОстатковВз/,
    );
    const open = await setup("ut11").enter("customer_debt", line);
    expect(JSON.stringify(open.sc["notes"])).not.toContain("не полностью");
  });

  it("ответ 1С потерян: повтор подтверждения находит свой документ, а не «чужой повтор», второго нет", async () => {
    const s = setup("ut11", { lostReply: true });
    const line = { contractRef: BUY, amount: 10 };
    const p = await s.enter("customer_debt", line);
    const go = { confirm: true, operationId: p.sc["operationId"] };
    expect((await s.enter("customer_debt", line, go)).isError).toBe(true);
    const again = await s.enter("customer_debt", line, go);
    expect(again.isError, again.text.slice(0, 300)).toBeFalsy();
    expect(s.posts).toHaveLength(1);
    const status = await s.call("write.operation.status", { operationId: p.sc["operationId"] });
    expect(status.sc["status"], status.text.slice(0, 300)).toBe("succeeded");
    // Новая операция с тем же договором — уже повтор.
    expect((await s.enter("customer_debt", line)).text).toContain("удвоит остаток");
  });

  it("проведение: движения равны строкам — сверено; проведён без движений — не сверено", async () => {
    const doc = {
      ХозяйственнаяОперация: "ВводОстатковЗадолженностиПоставщикам",
      РасчетыСПартнерами: [{ Сумма: 100 }, { Сумма: 50.1 }],
    };
    const good = setup("ut11", { doc, movements: { РасчетыСПоставщиками: [100, 0, 50.1] } });
    const ok = await good.call("write.document.post_document", { entitySet: TRADE, ref: DOC, confirm: true });
    expect(ok.isError, ok.text.slice(0, 400)).toBeFalsy();
    expect(ok.sc["movementsVerified"]).toBe(true);
    const empty = setup("ut11", { doc, movements: {} });
    const bad = await empty.call("write.document.post_document", {
      entitySet: TRADE,
      ref: DOC,
      confirm: true,
    });
    expect(bad.sc["movementsVerified"]).toBe(false);
    expect(bad.sc["verified"]).toBe(false);
    expect(bad.text).toContain("не совпали");
  });

  it("документ других остатков (товары) — расчёты не сверяются, и ответ так и говорит", async () => {
    const s = setup("ut11", {
      doc: { ХозяйственнаяОперация: "ВводОстатковСобственныхТоваров", РасчетыСПартнерами: [] },
    });
    const r = await s.call("write.document.post_document", { entitySet: TRADE, ref: DOC, confirm: true });
    expect(r.sc).not.toHaveProperty("movementsVerified");
    expect(r.text).toContain("остатков, движения которых коннектор сверяет, в документе нет");
  });
});

describe("Розница и УНФ: «Ввод начальных остатков»", () => {
  it.each([
    ["customer_debt", BUY, "РасчетыСПокупателями", false],
    ["customer_advance", BUY, "РасчетыСПокупателями", true],
    ["supplier_debt", SUP, "РасчетыСПоставщиками", false],
    ["supplier_advance", SUP, "РасчетыСПоставщиками", true],
  ])("%s — своя таблица и признак аванса, документ расчётов создаёт 1С", async (b, ref, table, advance) => {
    const s = setup("rtl30");
    const r = await s.enter(b, { contractRef: ref, amount: 70 });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({
      РазделУчета: "РасчетыСПоставщикамиИПокупателями",
      Автоформирование: true,
    });
    expect(rowOf(r, table)).toMatchObject({
      Контрагент_Key: CP,
      Договор_Key: ref,
      ПризнакАванса: advance,
      Сумма: 70,
      СуммаВал: 70,
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("срок оплаты — отказ; введённый аванс не мешает вводу долга, а введённый долг — повтор", async () => {
    const due = await setup("rtl30").enter("customer_debt", {
      contractRef: BUY,
      amount: 1,
      dueDate: "2027-01-20",
    });
    expect(due.isError).toBe(true);
    const entered = (ПризнакАванса: boolean) => ({
      entered: {
        [UNF]: [
          {
            Ref_Key: DOC,
            Number: "1",
            Date: "2026-12-31T12:00:00",
            РасчетыСПокупателями: [{ Договор_Key: BUY, ПризнакАванса }],
          },
        ],
      },
    });
    const line = { contractRef: BUY, amount: 1 };
    expect((await setup("rtl30", entered(true)).enter("customer_debt", line)).isError).toBeFalsy();
    expect((await setup("rtl30", entered(false)).enter("customer_debt", line)).text).toContain(
      "удвоит остаток",
    );
  });

  it("проведение сверяет обе таблицы со своими регистрами", async () => {
    const s = setup("rtl30", {
      doc: { РасчетыСПокупателями: [{ Сумма: 10 }], РасчетыСПоставщиками: [{ Сумма: 20 }] },
      movements: { РасчетыСПокупателями: [10], РасчетыСПоставщиками: [19] },
    });
    const r = await s.call("write.document.post_document", { entitySet: UNF, ref: DOC, confirm: true });
    expect(r.sc["movementsVerified"]).toBe(false);
    expect(r.text).toContain("РасчетыСПоставщиками: движения 19, в строках 20");
  });
});

it("Бухгалтерия — отказ с заменой", async () => {
  const s = setup("bp30");
  const r = await s.enter("customer_debt", { contractRef: BUY, amount: 1 });
  expect(r.isError).toBe(true);
  expect(r.text).toContain("Помощник");
  expect(s.posts).toEqual([]);
});
