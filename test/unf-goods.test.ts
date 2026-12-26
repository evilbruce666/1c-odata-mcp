import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { verifyUnfGoodsMovements, verifyUnfStockMovements } from "../src/tools/unf-sales.js";
import { verifyUnfMoneyMovements } from "../src/tools/unf-money.js";
import { fake1C, type FakeQuery } from "./helpers/fake-1c.js";

/**
 * Накладные 1С:Розница 3.0 (живая rtl, 17.12.2026): поступление, отгрузка и возвраты — приходная и расходная
 * накладные с видом операции; хозяйственную операцию и прочее 1С заполняет сама, договор — коннектор, единицу строки —
 * из номенклатуры. Сверка после проведения: склад по строкам, итог расчётов со знаком (возврат — минус).
 */

const CP = "aaaaaaaa-0000-4000-8000-0000000000c1";
const OTHER = "aaaaaaaa-0000-4000-8000-0000000000c2";
const C1 = "aaaaaaaa-0000-4000-8000-0000000000d1";
const C2 = "aaaaaaaa-0000-4000-8000-0000000000d2";
const W = "aaaaaaaa-0000-4000-8000-0000000000e1";
const DEP = "aaaaaaaa-0000-4000-8000-0000000000e2";
const ITEM = "aaaaaaaa-0000-4000-8000-0000000000f1";
const UNIT = "aaaaaaaa-0000-4000-8000-0000000000f2";
const R20 = "aaaaaaaa-0000-4000-8000-0000000000a1";
const SALE = "aaaaaaaa-0000-4000-8000-0000000000b1";
const EMPTY = "00000000-0000-0000-0000-000000000000";
const CHAR = "aaaaaaaa-0000-4000-8000-000000000071";
const W2 = "aaaaaaaa-0000-4000-8000-0000000000e3";
const INV = "aaaaaaaa-0000-4000-8000-000000000081";
const CHAR_OTHER = "aaaaaaaa-0000-4000-8000-000000000072";
const GTD = "aaaaaaaa-0000-4000-8000-000000000073";
const COUNTRY = "aaaaaaaa-0000-4000-8000-000000000074";

interface Post {
  set: string;
  body: Record<string, unknown>;
}

function setup(o: { contracts?: Record<string, unknown>[] } = {}) {
  const posts: Post[] = [];
  const contracts = o.contracts ?? [
    {
      Ref_Key: C1,
      Description: "Основной",
      ВидДоговора: "СПоставщиком",
      Организация_Key: EMPTY,
      Недействителен: false,
    },
    {
      Ref_Key: C2,
      Description: "С покупателем",
      ВидДоговора: "СПокупателем",
      Организация_Key: EMPTY,
      Недействителен: false,
    },
  ];
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-unf-goods-")),
    },
    {
      schema: "rtl30",
      data: (q: FakeQuery) => {
        const f = q.params.get("$filter") ?? "";
        if (q.fn) return undefined;
        if (q.base === "Catalog_ДоговорыКонтрагентов") return contracts;
        if (q.base === "Catalog_СтавкиНДС")
          return [
            { Ref_Key: R20, Description: "20%", ВидСтавкиНДС: "Общая", Ставка: 20 },
            {
              Ref_Key: "aaaaaaaa-0000-4000-8000-0000000000a2",
              Description: "Без НДС",
              ВидСтавкиНДС: "БезНДС",
              Ставка: 0,
            },
          ];
        if (q.base === "Catalog_СтруктурныеЕдиницы")
          return f.includes("Отдел")
            ? [{ Ref_Key: DEP, Description: "Отдел", ТипСтруктурнойЕдиницы: "Подразделение" }]
            : f.includes("Магазин")
              ? [{ Ref_Key: W2, Description: "Магазин", ТипСтруктурнойЕдиницы: "Розница", Code: "2" }]
              : [{ Ref_Key: W, Description: "Склад", ТипСтруктурнойЕдиницы: "Склад", Code: "1" }];
        if (q.base === "Document_ИнвентаризацияЗапасов")
          return [{ Ref_Key: INV, Number: "ИНВ-1", СтруктурнаяЕдиница_Key: W }];
        if (q.base === "Catalog_Номенклатура")
          return [
            {
              Ref_Key: ITEM,
              Description: "Товар",
              IsFolder: false,
              DeletionMark: false,
              ЕдиницаИзмерения_Key: UNIT,
              ТипНоменклатуры: "Запас",
              ИспользоватьХарактеристики: true,
              КатегорияНоменклатуры_Key: EMPTY,
            },
          ];
        if (q.base === "Catalog_ХарактеристикиНоменклатуры")
          return [
            {
              Ref_Key: CHAR,
              Description: "42",
              Owner: ITEM,
              Owner_Type: "StandardODATA.Catalog_Номенклатура",
              DeletionMark: false,
            },
            {
              Ref_Key: CHAR_OTHER,
              Description: "44",
              Owner: OTHER,
              Owner_Type: "StandardODATA.Catalog_Номенклатура",
              DeletionMark: false,
            },
          ].filter((c) => f.includes(c.Ref_Key));
        if (q.base === "Catalog_НомераГТД")
          return f.includes("МНОГО")
            ? [
                { Ref_Key: GTD, Code: "1/1" },
                { Ref_Key: CHAR, Code: "1/2" },
              ]
            : f.includes("НЕТ")
              ? []
              : [{ Ref_Key: GTD, Code: "10125160/210508/0001454/05" }];
        if (q.base === "Catalog_СтраныМира") return [{ Ref_Key: COUNTRY, Code: "156", Description: "КИТАЙ" }];
        if (q.base === "Catalog_Контрагенты") return [{ Ref_Key: CP, DeletionMark: false, IsFolder: false }];
        if (q.base === "Document_РасходнаяНакладная")
          return [
            {
              Ref_Key: /guid'([0-9a-f-]{36})'/.exec(f)?.[1] ?? SALE,
              Number: "АСФР-1",
              Контрагент_Key: f.includes(SALE) ? CP : OTHER,
              Договор_Key: C2,
              Posted: true,
            },
          ];
        return undefined;
      },
    },
  );
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = decodeURIComponent(
      typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
    );
    if ((init?.method ?? "GET").toUpperCase() === "POST") {
      const set = /odata\/standard\.odata\/([^?(]+)/.exec(url)?.[1] ?? "";
      posts.push({ set, body: JSON.parse(String(init?.body)) as Record<string, unknown> });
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
  return { call, posts, fake };
}

// Дата документа по умолчанию — «сейчас» с секундами: если секунда сменялась между предпросмотром и записью, тест падал.
beforeEach(() => void vi.useFakeTimers({ toFake: ["Date"] }));
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

const purchase = {
  counterpartyRef: CP,
  warehouse: "Склад",
  lines: [{ nomenclatureRef: ITEM, quantity: 3, price: 150, vatRate: "НДС20", content: "строка" }],
};

describe("накладные Розницы: тело документа", () => {
  it("поступление: вид операции, единственный договор вида, единица и ставка в строке; запись = предпросмотр", async () => {
    const s = setup();
    const preview = await s.call("write.purchase.create_purchase", purchase);
    expect(preview.isError, preview.text.slice(0, 500)).toBeFalsy();
    const payload = preview.sc["payload"] as Record<string, unknown>;
    expect(payload).toMatchObject({
      ВидОперации: "ПоступлениеОтПоставщика",
      Контрагент_Key: CP,
      Договор_Key: C1,
      СтруктурнаяЕдиница_Key: W,
      СуммаВключаетНДС: true,
    });
    expect(payload["Запасы"]).toEqual([
      {
        LineNumber: "1",
        Номенклатура_Key: ITEM,
        Количество: 3,
        Цена: 150,
        Сумма: 450,
        СтавкаНДС_Key: R20,
        СуммаНДС: 75,
        Всего: 450,
        ЕдиницаИзмерения: UNIT,
        ЕдиницаИзмерения_Type: "StandardODATA.Catalog_КлассификаторЕдиницИзмерения",
        Содержание: "строка",
      },
    ]);
    const done = await s.call("write.purchase.create_purchase", {
      ...purchase,
      confirm: true,
      operationId: preview.sc["operationId"],
    });
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Document_ПриходнаяНакладная"]);
    expect(s.posts[0]!.body).toMatchObject(payload);
    expect(s.fake.violations).toEqual([]);
  });

  it("отгрузка — расходная накладная, договор с покупателем; сумма без НДС — НДС сверху", async () => {
    const s = setup();
    const r = await s.call("write.sales.create_shipment", { ...purchase, sumIncludesVat: false });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({ ВидОперации: "ПродажаПокупателю", Договор_Key: C2 });
    expect((r.sc["payload"] as { Запасы: Array<Record<string, unknown>> }).Запасы[0]).toMatchObject({
      Сумма: 450,
      СуммаНДС: 90,
      Всего: 540,
    });
  });

  it("возврат от покупателя по основанию — ДокументОснование; основание чужого контрагента — отказ", async () => {
    const s = setup();
    const ok = await s.call("write.warehouse.create_return_from_customer", { ...purchase, basisRef: SALE });
    expect(ok.isError, ok.text.slice(0, 400)).toBeFalsy();
    expect(ok.sc["payload"]).toMatchObject({
      ВидОперации: "ВозвратОтПокупателя",
      ДокументОснование: SALE,
      ДокументОснование_Type: "StandardODATA.Document_РасходнаяНакладная",
    });
    const plain = await s.call("write.warehouse.create_return_from_customer", purchase);
    expect(plain.text).toContain("авансом");
    const other = await s.call("write.warehouse.create_return_from_customer", {
      ...purchase,
      basisRef: "aaaaaaaa-0000-4000-8000-0000000000b9",
    });
    expect(other.isError).toBe(true);
    expect(other.text).toContain("другого контрагента");
    expect(s.posts).toEqual([]);
  });
});

describe("накладные Розницы: отказы без записи", () => {
  it.each([
    ["без склада", { ...purchase, warehouse: undefined }, "warehouse"],
    ["подразделение вместо склада", { ...purchase, warehouse: "Отдел" }, "подразделение"],
    ["серии", { ...purchase, lines: [{ ...purchase.lines[0], seriesRef: ITEM }] }, "Серии"],
    ["параметр УТ", { ...purchase, agreementRef: C1 }, "agreementRef"],
    ["основание у поступления", { ...purchase, basisRef: SALE }, "только у возвратов"],
  ])("%s", async (_n, args, says) => {
    const s = setup();
    const r = await s.call("write.purchase.create_purchase", args as Record<string, unknown>);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(says);
    expect(s.posts).toEqual([]);
  });

  it("два договора вида — отказ со списком; счета Бухгалтерии в строке отгрузки — отказ", async () => {
    const s = setup({
      contracts: [
        { Ref_Key: C1, Description: "Первый", ВидДоговора: "СПоставщиком", Организация_Key: EMPTY },
        { Ref_Key: C2, Description: "Второй", ВидДоговора: "СПоставщиком", Организация_Key: EMPTY },
      ],
    });
    const two = await s.call("write.purchase.create_purchase", purchase);
    expect(two.isError).toBe(true);
    expect(two.text).toContain("несколько договоров");
    const acc = await s.call("write.sales.create_shipment", {
      ...purchase,
      lines: [{ ...purchase.lines[0], incomeAccount: "90.01.1" }],
    });
    expect(acc.isError).toBe(true);
    expect(acc.text).toContain("incomeAccount");
    expect(s.posts).toEqual([]);
  });
});

describe("сверка движений накладной Розницы", () => {
  const DOC = "aaaaaaaa-0000-4000-8000-000000000099";
  const run = async (
    operation: string,
    records: { stock: Record<string, unknown>[]; party: Record<string, unknown>[] },
    post = true,
  ) => {
    const fake = fake1C({}, { schema: "rtl30" });
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
      const url = decodeURIComponent(
        typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
      );
      const json = (v: unknown) =>
        new Response(JSON.stringify(v), { headers: { "Content-Type": "application/json" } });
      if (url.includes("Recorder="))
        return json({ RecordSet: url.includes("ЗапасыНаСкладах") ? records.stock : records.party });
      if (url.includes(`Document_ПриходнаяНакладная(guid'${DOC}')`))
        return json({
          Ref_Key: DOC,
          ВидОперации: operation,
          СтруктурнаяЕдиница_Key: W,
          СуммаДокумента: 300,
          Запасы: [{ Номенклатура_Key: ITEM, Количество: 2, СтруктурнаяЕдиница_Key: EMPTY }],
        });
      if (url.includes("Catalog_Номенклатура?"))
        return json({ value: [{ Ref_Key: ITEM, ТипНоменклатуры: "Запас" }] });
      return inner(input, init);
    });
    return verifyUnfGoodsMovements(fake.ctx.db(), "Document_ПриходнаяНакладная", DOC, post);
  };
  const stockIn = [
    { RecordType: "Receipt", СтруктурнаяЕдиница_Key: W, Номенклатура_Key: ITEM, Количество: 2 },
  ];

  it("поступление: склад +2 и долг поставщику 300 — сверено", async () => {
    const r = await run("ПоступлениеОтПоставщика", {
      stock: stockIn,
      party: [{ RecordType: "Receipt", ТипРасчетов: "Долг", Сумма: 300 }],
    });
    expect(r).toMatchObject({ movementsVerified: true });
  });

  it.each([
    ["по основанию — сторно долга", [{ RecordType: "Receipt", ТипРасчетов: "Долг", Сумма: -300 }]],
    ["без основания — аванс", [{ RecordType: "Expense", ТипРасчетов: "Аванс", Сумма: 300 }]],
  ])("возврат от покупателя %s — сверено", async (_n, party) => {
    const r = await run("ВозвратОтПокупателя", { stock: stockIn, party });
    expect(r).toMatchObject({ movementsVerified: true });
  });

  it("расхождение по складу и расчётам — verified=false с перечнем", async () => {
    const r = await run("ПоступлениеОтПоставщика", {
      stock: [{ ...stockIn[0], Количество: 1 }],
      party: [{ RecordType: "Receipt", ТипРасчетов: "Долг", Сумма: 200 }],
    });
    expect(r).toMatchObject({ movementsVerified: false, verified: false });
    expect((r as { movements: { mismatches: string[] } }).movements.mismatches).toHaveLength(2);
  });

  it("после отмены проведения записи остались — не сверено", async () => {
    const r = await run("ПоступлениеОтПоставщика", { stock: stockIn, party: [] }, false);
    expect(r).toMatchObject({ movementsVerified: false });
  });
});

describe("заказы и счёт Розницы", () => {
  it("заказ покупателя: номенклатура строки составная, склад резерва и дата отгрузки в шапке", async () => {
    const s = setup();
    const r = await s.call("write.sales.create_customer_order", { ...purchase, date: "2026-12-17" });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    const p = r.sc["payload"] as Record<string, unknown> & { Запасы: Array<Record<string, unknown>> };
    expect(p).toMatchObject({
      ВидОперации: "ЗаказНаПродажу",
      Договор_Key: C2,
      СтруктурнаяЕдиницаРезерв_Key: W,
      ДатаОтгрузки: "2026-12-17T00:00:00",
    });
    expect(p).not.toHaveProperty("СтруктурнаяЕдиница_Key");
    expect(p.Запасы[0]).toMatchObject({
      Номенклатура: ITEM,
      Номенклатура_Type: "StandardODATA.Catalog_Номенклатура",
    });
    expect(p.Запасы[0]).not.toHaveProperty("Номенклатура_Key");
    expect(s.fake.violations).toEqual([]);
  });

  it("заказ поставщику: дата поступления; счёт на оплату — без склада и вида операции, склад — отказ", async () => {
    const s = setup();
    const order = await s.call("write.purchase.create_supplier_order", { ...purchase, date: "2026-12-17" });
    expect(order.sc["payload"]).toMatchObject({
      ВидОперации: "ЗаказНаЗакупку",
      Договор_Key: C1,
      СтруктурнаяЕдиницаРезерв_Key: W,
      ДатаПоступления: "2026-12-17T00:00:00",
    });
    const { warehouse: _w, ...noWarehouse } = purchase;
    const inv = await s.call("write.sales.create_invoice", noWarehouse);
    expect(inv.isError, inv.text.slice(0, 400)).toBeFalsy();
    expect(inv.sc["payload"]).toMatchObject({ Договор_Key: C2 });
    expect(inv.sc["payload"]).not.toHaveProperty("ВидОперации");
    expect(inv.sc["payload"]).not.toHaveProperty("СтруктурнаяЕдиница_Key");
    expect(s.posts).toEqual([]);
  });
});

describe("деньги Розницы: касса и банк по расчётам", () => {
  const pay = { operationKind: "ОплатаПокупателя", amount: 400, counterpartyRef: CP };

  it("поступление в кассу по накладной: вид операции Розницы, договор, документ расчётов — не аванс", async () => {
    const s = setup();
    const r = await s.call("write.money.create_cash_receipt", { ...pay, settlementDocRef: SALE });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    const p = r.sc["payload"] as Record<string, unknown> & {
      РасшифровкаПлатежа: Array<Record<string, unknown>>;
    };
    expect(p).toMatchObject({ ВидОперации: "ОтПокупателя", Контрагент_Key: CP, СуммаДокумента: 400 });
    expect(p.РасшифровкаПлатежа).toEqual([
      {
        LineNumber: "1",
        Договор_Key: C2,
        СуммаПлатежа: 400,
        СуммаРасчетов: 400,
        ПризнакАванса: false,
        Документ: SALE,
        Документ_Type: "StandardODATA.Document_РасходнаяНакладная",
      },
    ]);
    const done = await s.call("write.money.create_cash_receipt", {
      ...pay,
      settlementDocRef: SALE,
      confirm: true,
      operationId: r.sc["operationId"],
    });
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.posts.map((x) => x.set)).toEqual(["Document_ПоступлениеВКассу"]);
    expect(s.fake.violations).toEqual([]);
  });

  it("поступление на счёт без накладной — аванс с предупреждением; вид операции по умолчанию — от покупателя", async () => {
    const s = setup();
    const r = await s.call("write.money.create_payment", { amount: 50, counterpartyRef: CP });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({ ВидОперации: "ОтПокупателя" });
    expect((r.sc["payload"] as { РасшифровкаПлатежа: unknown[] }).РасшифровкаПлатежа[0]).toMatchObject({
      ПризнакАванса: true,
    });
    expect(r.text).toContain("авансом");
  });

  it.each([
    ["write.money.create_cash_payment", { operationKind: "ПрочийРасход", amount: 10 }, "не создаётся"],
    [
      "write.money.create_bank_writeoff",
      { operationKind: "ОплатаПоставщику", amount: 10, counterpartyRef: CP, corrAccount: "60.01" },
      "corrAccount",
    ],
  ])("%s — отказ без записи", async (name, args, says) => {
    const s = setup();
    const r = await s.call(name, args);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(says);
    expect(s.posts).toEqual([]);
  });

  it("settlementDocRef в Бухгалтерии — отказ", async () => {
    const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true" }, { schema: "bp30" });
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({
      name: "write.money.create_cash_receipt",
      arguments: { ...pay, settlementDocRef: SALE },
    })) as { isError?: boolean; content: { text: string }[] };
    expect(r.isError).toBe(true);
    expect(r.content.map((c) => c.text).join("")).toContain("только для Розницы");
  });

  it.each([
    ["оплата покупателя: деньги +, расчёты −", "Document_ПоступлениеВКассу", "ОтПокупателя", 1, -1],
    ["оплата поставщику: деньги −, расчёты −", "Document_РасходСоСчета", "Поставщику", -1, -1],
    ["возврат покупателю: деньги −, расчёты +", "Document_РасходИзКассы", "Покупателю", -1, 1],
  ])("сверка: %s", async (_n, set, op, money, party) => {
    const fake = fake1C({}, { schema: "rtl30" });
    const DOC = "aaaaaaaa-0000-4000-8000-000000000088";
    const inner = globalThis.fetch;
    const rec = (sign: number) => [{ RecordType: sign > 0 ? "Receipt" : "Expense", Сумма: 400 }];
    vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
      const url = decodeURIComponent(
        typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
      );
      const json = (v: unknown) =>
        new Response(JSON.stringify(v), { headers: { "Content-Type": "application/json" } });
      if (url.includes("Recorder="))
        return json({ RecordSet: url.includes("ДенежныеСредства") ? rec(money) : rec(party) });
      if (url.includes(`${set}(guid'${DOC}')`))
        return json({ Ref_Key: DOC, ВидОперации: op, СуммаДокумента: 400 });
      return inner(input, init);
    });
    expect(await verifyUnfMoneyMovements(fake.ctx.db(), set, DOC, true)).toMatchObject({
      movementsVerified: true,
    });
    vi.unstubAllGlobals();
  });
});

describe("строка поступления Розницы: характеристика, ГТД, страна", () => {
  const line = (extra: Record<string, unknown>) => ({
    ...purchase,
    lines: [{ ...purchase.lines[0], ...extra }],
  });

  it("всё три — в строке документа; запись = предпросмотр", async () => {
    const s = setup();
    const args = line({
      characteristicRef: CHAR,
      customsDeclaration: "10125160/210508/0001454/05",
      country: "156",
    });
    const r = await s.call("write.purchase.create_purchase", args);
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect((r.sc["payload"] as { Запасы: Array<Record<string, unknown>> }).Запасы[0]).toMatchObject({
      Характеристика_Key: CHAR,
      НомерГТД_Key: GTD,
      СтранаПроисхождения_Key: COUNTRY,
    });
    const done = await s.call("write.purchase.create_purchase", {
      ...args,
      confirm: true,
      operationId: r.sc["operationId"],
    });
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.posts[0]!.body).toMatchObject(r.sc["payload"] as Record<string, unknown>);
    expect(s.fake.violations).toEqual([]);
  });

  it.each([
    ["характеристика другой номенклатуры", { characteristicRef: CHAR_OTHER }, "другой номенклатуре"],
    ["характеристики нет", { characteristicRef: "aaaaaaaa-0000-4000-8000-000000000079" }, "не найдена"],
    ["ГТД нет в справочнике", { customsDeclaration: "НЕТ" }, "нет в справочнике"],
    ["ГТД неоднозначен", { customsDeclaration: "МНОГО" }, "несколько"],
  ])("%s — отказ без записи", async (_n, extra, says) => {
    const s = setup();
    const r = await s.call("write.purchase.create_purchase", line(extra));
    expect(r.isError).toBe(true);
    expect(r.text).toContain(says);
    expect(s.posts).toEqual([]);
  });

  it("Бухгалтерия: ГТД и страна — в строке «Товары»; без них строка прежняя", async () => {
    const fake = fake1C(
      {
        READ_ONLY: "false",
        ODATA_WRITABLE: "true",
        ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-bp-gtd-")),
      },
      {
        schema: "bp30",
        data: (q) => {
          if (q.base === "Catalog_НомераГТД") return [{ Ref_Key: GTD, Code: "1/1" }];
          if (q.base === "Catalog_СтраныМира")
            return [{ Ref_Key: COUNTRY, Code: "156", Description: "КИТАЙ" }];
          return undefined;
        },
      },
    );
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const call = async (extra: Record<string, unknown>) =>
      (await client.callTool({
        name: "write.purchase.create_purchase",
        arguments: {
          counterpartyRef: CP,
          lines: [{ nomenclatureRef: ITEM, quantity: 1, price: 1, ...extra }],
        },
      })) as {
        isError?: boolean;
        structuredContent?: { payload?: { Товары: Array<Record<string, unknown>> } };
        content: { text: string }[];
      };
    const plain = await call({});
    const withExtras = await call({ customsDeclaration: "1/1", country: "156" });
    expect(
      withExtras.isError,
      withExtras.content
        .map((c) => c.text)
        .join("")
        .slice(0, 300),
    ).toBeFalsy();
    const row = withExtras.structuredContent!.payload!.Товары[0]!;
    expect(row).toMatchObject({ НомерГТД_Key: GTD, СтранаПроисхождения_Key: COUNTRY });
    expect(plain.structuredContent!.payload!.Товары[0]).not.toHaveProperty("НомерГТД_Key");
    expect(plain.structuredContent!.payload!.Товары[0]).not.toHaveProperty("СтранаПроисхождения_Key");
    expect(fake.violations).toEqual([]);
  });

  it("в Бухгалтерии характеристика — отказ (их там нет), а не тихая потеря", async () => {
    const fake = fake1C(
      {
        READ_ONLY: "false",
        ODATA_WRITABLE: "true",
        ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-bp-rl-")),
      },
      { schema: "bp30" },
    );
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({
      name: "write.purchase.create_purchase",
      arguments: {
        counterpartyRef: CP,
        lines: [{ nomenclatureRef: ITEM, quantity: 1, price: 1, characteristicRef: CHAR }],
      },
    })) as { isError?: boolean; content: { text: string }[] };
    expect(r.isError).toBe(true);
    expect(r.content.map((c) => c.text).join("")).toContain("characteristicRef");
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});

describe("склад Розницы: перемещение, оприходование, списание, инвентаризация", () => {
  const line = { nomenclatureRef: ITEM, quantity: 2, price: 100 };

  it("перемещение: вид «Перемещение», склад-получатель; запись = предпросмотр", async () => {
    const s = setup();
    const args = {
      fromWarehouse: "Склад",
      toWarehouse: "Магазин",
      lines: [{ nomenclatureRef: ITEM, quantity: 2 }],
    };
    const r = await s.call("write.warehouse.create_transfer", args);
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({
      ВидОперации: "Перемещение",
      СтруктурнаяЕдиница_Key: W,
      СтруктурнаяЕдиницаПолучатель_Key: W2,
    });
    const done = await s.call("write.warehouse.create_transfer", {
      ...args,
      confirm: true,
      operationId: r.sc["operationId"],
    });
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Document_ПеремещениеЗапасов"]);
    expect(s.fake.violations).toEqual([]);
  });

  it("оприходование по инвентаризации — основание; инвентаризация — учёт и факт в строке", async () => {
    const s = setup();
    const sur = await s.call("write.warehouse.create_surplus", {
      warehouse: "Склад",
      inventoryRef: INV,
      lines: [line],
    });
    expect(sur.isError, sur.text.slice(0, 400)).toBeFalsy();
    expect(sur.sc["payload"]).toMatchObject({
      ДокументОснование: INV,
      ДокументОснование_Type: "StandardODATA.Document_ИнвентаризацияЗапасов",
    });
    expect((sur.sc["payload"] as { Запасы: Array<Record<string, unknown>> }).Запасы[0]).toMatchObject({
      Количество: 2,
      Цена: 100,
      Сумма: 200,
    });
    const inv = await s.call("write.warehouse.create_inventory", {
      warehouse: "Склад",
      lines: [{ nomenclatureRef: ITEM, factQuantity: 3, accountingQuantity: 2, price: 100 }],
    });
    expect((inv.sc["payload"] as { Запасы: Array<Record<string, unknown>> }).Запасы[0]).toMatchObject({
      Количество: 3,
      КоличествоУчет: 2,
      Сумма: 300,
      СуммаУчет: 200,
    });
    expect(s.posts).toEqual([]);
  });

  it.each([
    [
      "write.warehouse.create_transfer",
      { fromWarehouse: "Склад", toWarehouse: "Склад", lines: [line] },
      "совпадают",
    ],
    [
      "write.warehouse.create_writeoff",
      { warehouse: "Склад", expenseItem: "Порча", lines: [line] },
      "expenseItem",
    ],
    [
      "write.warehouse.create_transfer",
      { fromWarehouse: "Склад", toWarehouse: "Магазин", status: "Принято", lines: [line] },
      "status",
    ],
  ])("%s — отказ без записи", async (name, args, says) => {
    const s = setup();
    const r = await s.call(name, args as Record<string, unknown>);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(says);
    expect(s.posts).toEqual([]);
  });

  it("сверка перемещения: расход со склада и приход на склад-получатель", async () => {
    const fake = fake1C({}, { schema: "rtl30" });
    const DOC = "aaaaaaaa-0000-4000-8000-000000000098";
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
      const url = decodeURIComponent(
        typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
      );
      const json = (v: unknown) =>
        new Response(JSON.stringify(v), { headers: { "Content-Type": "application/json" } });
      if (url.includes("Recorder="))
        return json({
          RecordSet: [
            { RecordType: "Expense", СтруктурнаяЕдиница_Key: W, Номенклатура_Key: ITEM, Количество: 2 },
            { RecordType: "Receipt", СтруктурнаяЕдиница_Key: W2, Номенклатура_Key: ITEM, Количество: 2 },
          ],
        });
      if (url.includes(`Document_ПеремещениеЗапасов(guid'${DOC}')`))
        return json({
          Ref_Key: DOC,
          СтруктурнаяЕдиница_Key: W,
          СтруктурнаяЕдиницаПолучатель_Key: W2,
          Запасы: [{ Номенклатура_Key: ITEM, Количество: 2 }],
        });
      return inner(input, init);
    });
    expect(
      await verifyUnfStockMovements(fake.ctx.db(), "Document_ПеремещениеЗапасов", DOC, true),
    ).toMatchObject({
      movementsVerified: true,
    });
    vi.unstubAllGlobals();
  });
});

describe("сверка установки цен Розницы", () => {
  it("записи регистра — по ДокументУстановки через cast (составное поле); цена совпала", async () => {
    const { verifyPriceMovements } = await import("../src/odata/pricing.js");
    const fake = fake1C({}, { schema: "rtl30" });
    const DOC = "aaaaaaaa-0000-4000-8000-000000000097";
    const KIND = "aaaaaaaa-0000-4000-8000-000000000096";
    const urls: string[] = [];
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
      const url = decodeURIComponent(
        typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
      );
      const json = (v: unknown) =>
        new Response(JSON.stringify(v), { headers: { "Content-Type": "application/json" } });
      if (url.includes(`Document_УстановкаЦенНоменклатуры(guid'${DOC}')`))
        return json({ Posted: true, Запасы: [{ Номенклатура_Key: ITEM, ВидЦены_Key: KIND, Цена: 799 }] });
      if (url.includes("InformationRegister_ЦеныНоменклатуры?")) {
        urls.push(url);
        return json({
          value: [{ Period: "2026-12-17T10:00:00", ВидЦен_Key: KIND, Номенклатура_Key: ITEM, Цена: 799 }],
        });
      }
      return inner(input, init);
    });
    const r = await verifyPriceMovements(fake.ctx.db(), "Document_УстановкаЦенНоменклатуры", DOC, true);
    expect(r).toMatchObject({
      movementsVerified: true,
      movements: { mechanism: "unf", expected: 1, found: 1 },
    });
    expect(urls[0]).toContain(`ДокументУстановки eq cast(guid'${DOC}', 'Document_УстановкаЦенНоменклатуры')`);
    vi.unstubAllGlobals();
  });
});

describe("счёт поставщика Розницы", () => {
  it("СчетНаОплатуПоставщика: договор с поставщиком, входящий номер и дата в шапке, без склада", async () => {
    const s = setup();
    const { warehouse: _w, ...noWarehouse } = purchase;
    const r = await s.call("write.purchase.create_supplier_invoice", {
      ...noWarehouse,
      incomingNumber: "ZZ-77",
      incomingDate: "2026-12-16",
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({
      Договор_Key: C1,
      НомерВходящегоДокумента: "ZZ-77",
      ДатаВходящегоДокумента: "2026-12-16T00:00:00",
    });
    expect(r.sc["payload"]).not.toHaveProperty("СтруктурнаяЕдиница_Key");
    expect(s.fake.violations).toEqual([]);
  });
});

describe("возврат денег в Рознице — только по накладной возврата (ревью 17.12.2026)", () => {
  it.each([
    ["write.money.create_cash_payment", "Покупателю"],
    ["write.money.create_bank_writeoff", "ВозвратПокупателю"],
    ["write.money.create_cash_receipt", "ОтПоставщика"],
  ])("%s %s без settlementDocRef — отказ до записи", async (name, operationKind) => {
    const s = setup();
    const r = await s.call(name, { operationKind, amount: 40, counterpartyRef: CP });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("накладной возврата");
    expect(s.posts).toEqual([]);
  });
});
