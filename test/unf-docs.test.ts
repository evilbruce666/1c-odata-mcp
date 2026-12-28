import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C } from "./helpers/fake-1c.js";
import { EMPTY, mini1C, type Row } from "./helpers/mini-1c.js";

/**
 * Счета-фактуры и авансовый отчёт Розницы (живая rtl, 17.12.2026): счёт-фактура — на основании проведённой накладной,
 * сумма без НДС, как пишет форма; второй выданный на ту же накладную 1С не записывает — отказ до записи. Авансовый
 * отчёт — сотрудник и строки «Расходы» с номенклатурой-услугой; счетов Бухгалтерии там нет — отказ.
 */

const BUY = "aaaaaaaa-0000-4000-8000-000000000b01";
const SALE = "aaaaaaaa-0000-4000-8000-000000000b02";
const ORG = "aaaaaaaa-0000-4000-8000-000000000b03";
const CP = "aaaaaaaa-0000-4000-8000-000000000b04";
const C = "aaaaaaaa-0000-4000-8000-000000000b05";
const CUR = "aaaaaaaa-0000-4000-8000-000000000b06";
const EMP = "aaaaaaaa-0000-4000-8000-000000000b07";
const SVC = "aaaaaaaa-0000-4000-8000-000000000b08";
const R20 = "aaaaaaaa-0000-4000-8000-0000000000a1";
const GOODS = "aaaaaaaa-0000-4000-8000-000000000b09";

const dirs: string[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

function setup(o: { issued?: Array<Record<string, unknown>> } = {}) {
  const dir = mkdtempSync(join(tmpdir(), "1c-odata-unf-docs-"));
  dirs.push(dir);
  const head = (ref: string, op: string) => ({
    Ref_Key: ref,
    Number: "АСФР-1",
    Date: "2026-12-10T10:00:00",
    Posted: true,
    ВидОперации: op,
    Организация_Key: ORG,
    Контрагент_Key: CP,
    Договор_Key: C,
    ВалютаДокумента_Key: CUR,
    СуммаДокумента: 1200,
    Запасы: [{ LineNumber: "1", СуммаНДС: 200 }],
  });
  const fake = fake1C(
    { READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_WRITE_JOURNAL_DIR: dir },
    {
      schema: "rtl30",
      data: (q) => {
        if (q.base === "Document_ПриходнаяНакладная") return [head(BUY, "ПоступлениеОтПоставщика")];
        if (q.base === "Document_РасходнаяНакладная") return [head(SALE, "ПродажаПокупателю")];
        if (q.base === "Document_СчетФактура") return o.issued ?? [];
        if (q.base === "Document_СчетФактураПолученный") return [];
        if (q.base === "Catalog_Организации") return [{ Ref_Key: ORG, Description: "Ассоль" }];
        if (q.base === "Catalog_Сотрудники") return [{ Ref_Key: EMP, Description: "Иванов", Code: "1" }];
        if (q.base === "Catalog_СтавкиНДС")
          return [{ Ref_Key: R20, Description: "20%", ВидСтавкиНДС: "Общая", Ставка: 20 }];
        if (q.base === "Catalog_Номенклатура")
          return [
            {
              Ref_Key: SVC,
              Description: "Такси",
              IsFolder: false,
              DeletionMark: false,
              ТипНоменклатуры: "Услуга",
            },
            {
              Ref_Key: GOODS,
              Description: "Товар",
              IsFolder: false,
              DeletionMark: false,
              ТипНоменклатуры: "Запас",
            },
          ];
        return undefined;
      },
    },
  );
  const posts: Array<{ set: string; body: Record<string, unknown> }> = [];
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = decodeURIComponent(
      typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
    );
    if ((init?.method ?? "GET").toUpperCase() === "POST")
      posts.push({
        set: /odata\/standard\.odata\/([^?(]+)/.exec(url)?.[1] ?? "",
        body: JSON.parse(String(init?.body)) as Record<string, unknown>,
      });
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
  const run = async (name: string, args: Record<string, unknown>) => {
    const preview = await call(name, args);
    if (preview.isError) return preview;
    return call(name, { ...args, confirm: true, operationId: preview.sc["operationId"] });
  };
  return { call, run, posts, fake };
}

describe("счета-фактуры Розницы", () => {
  it("полученный: реквизиты из накладной, сумма без НДС, документ основания строкой", async () => {
    const s = setup();
    const r = await s.run("write.purchase.create_received_invoice", {
      baseDocumentRef: BUY,
      incomingNumber: "17",
      incomingDate: "2026-12-09",
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Document_СчетФактураПолученный"]);
    expect(s.posts[0]!.body).toMatchObject({
      ВидОперации: "Поступление",
      Организация_Key: ORG,
      Контрагент_Key: CP,
      Договор_Key: C,
      ВалютаДокумента_Key: CUR,
      НомерВходящегоДокумента: "17",
      ДатаВходящегоДокумента: "2026-12-09T00:00:00",
      СуммаДокумента: 1000,
      СуммаНДСДокумента: 200,
      ДокументыОснования: [
        {
          LineNumber: "1",
          ДокументОснование: BUY,
          ДокументОснование_Type: "StandardODATA.Document_ПриходнаяНакладная",
        },
      ],
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("выданный: второй на ту же накладную — отказ до записи; основание другого вида — отказ", async () => {
    const s = setup({
      issued: [
        {
          Ref_Key: "aaaaaaaa-0000-4000-8000-000000000b10",
          Number: "СФ-1",
          ДокументыОснования: [{ ДокументОснование: SALE }],
        },
      ],
    });
    const dup = await s.call("write.sales.create_issued_invoice", { baseDocumentRef: SALE });
    expect(dup.isError).toBe(true);
    expect(dup.text).toContain("СФ-1");
    const wrong = await s.call("write.sales.create_issued_invoice", {
      baseDocumentRef: SALE,
      baseDocumentEntity: "Document_ПриходнаяНакладная",
    });
    expect(wrong.isError).toBe(true);
    expect(s.posts).toEqual([]);
    const free = setup();
    const ok = await free.call("write.sales.create_issued_invoice", { baseDocumentRef: SALE });
    expect(ok.isError, ok.text.slice(0, 300)).toBeFalsy();
    expect(ok.sc["payload"]).toMatchObject({ ВидОперации: "Продажа", СуммаДокумента: 1000 });
  });
});

describe("авансовый отчёт Розницы", () => {
  const expense = {
    content: "Такси",
    amount: 600,
    vatRate: "НДС20",
    nomenclatureRef: SVC,
    documentNumber: "77",
  };

  it("сотрудник и строка «Расходы»: услуга, НДС из суммы, входящий номер", async () => {
    const s = setup();
    const r = await s.run("write.money.create_advance_report", {
      person: "Иванов",
      purpose: "Поездка",
      expenses: [expense],
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(s.posts[0]!.set).toBe("Document_АвансовыйОтчет");
    expect(s.posts[0]!.body).toMatchObject({
      Сотрудник_Key: EMP,
      СуммаВключаетНДС: true,
      НазначениеАванса: "Поездка",
      Расходы: [
        {
          LineNumber: "1",
          Номенклатура_Key: SVC,
          Количество: 1,
          Сумма: 600,
          СтавкаНДС_Key: R20,
          СуммаНДС: 100,
          Всего: 600,
          Содержание: "Такси",
          НомерВходящегоДокумента: "77",
        },
      ],
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("счёт затрат, товар вместо услуги, строка без номенклатуры — отказ без записи", async () => {
    const s = setup();
    const acc = await s.call("write.money.create_advance_report", {
      person: "Иванов",
      expenses: [{ ...expense, expenseAccount: "26" }],
    });
    expect(acc.isError).toBe(true);
    expect(acc.text).toContain("expenseAccount");
    const goods = await s.call("write.money.create_advance_report", {
      person: "Иванов",
      expenses: [{ ...expense, nomenclatureRef: GOODS }],
    });
    expect(goods.isError).toBe(true);
    const none = await s.call("write.money.create_advance_report", {
      person: "Иванов",
      expenses: [{ content: "x", amount: 1 }],
    });
    expect(none.isError).toBe(true);
    expect(none.text).toContain("nomenclatureRef");
    expect(s.posts).toEqual([]);
  });
});

// ─── Отказы, состав документа и сверка после проведения ──────────────────────

const UNIT = "aaaaaaaa-0000-4000-8000-000000000b11";
const DOC = "aaaaaaaa-0000-4000-8000-000000000b12";
const INVOICE_IN = "Document_СчетФактураПолученный";
const ADVANCE = "Document_АвансовыйОтчет";
const SETTLEMENTS = "AccumulationRegister_РасчетыСПодотчетниками";
const invoiceBase = (over: Row = {}) => ({
  Ref_Key: BUY,
  Number: "АСФР-1",
  Date: "2026-12-10T10:00:00",
  Posted: true,
  ВидОперации: "ПоступлениеОтПоставщика",
  Организация_Key: ORG,
  Контрагент_Key: CP,
  Договор_Key: C,
  ВалютаДокумента_Key: CUR,
  СуммаДокумента: 1200,
  Запасы: [{ LineNumber: "1", СуммаНДС: 200 }, { LineNumber: "2" }],
  ...over,
});

const world = (db: Record<string, Row[]> = {}) =>
  mini1C("rtl30", {
    Catalog_Организации: [{ Ref_Key: ORG, Description: "Ассоль" }],
    Catalog_Сотрудники: [{ Ref_Key: EMP, Description: "Иванов" }],
    Catalog_СтавкиНДС: [{ Ref_Key: R20, ВидСтавкиНДС: "БезНДС", Ставка: 0 }],
    Catalog_Номенклатура: [
      { Ref_Key: SVC, Description: "Такси", ТипНоменклатуры: "Услуга", ЕдиницаИзмерения_Key: UNIT },
      { Ref_Key: GOODS, Description: "Группа", ТипНоменклатуры: "Услуга", IsFolder: true },
    ],
    Document_ПриходнаяНакладная: [invoiceBase()],
    ...db,
  });

describe("счета-фактуры Розницы: отказы и предупреждения", () => {
  const tool = "write.purchase.create_received_invoice";

  it("основания нет, оно другого вида или не проведено — отказ без записи", async () => {
    for (const [base, text] of [
      [[], "не найдено"],
      [[invoiceBase({ ВидОперации: "ВозвратОтПокупателя" })], "ВозвратОтПокупателя"],
      [[invoiceBase({ Posted: false })], "не проведено"],
    ] as const) {
      const m = world({ Document_ПриходнаяНакладная: [...base] });
      const r = await m.run(tool, { baseDocumentRef: BUY, incomingNumber: "1" });
      expect(r.isError).toBe(true);
      expect(r.text).toContain(text);
      expect(m.writes).toEqual([]);
    }
  });

  it("полученный уже есть — предупреждение, а не отказ; дата входящего — из накладной, код операции 02", async () => {
    const m = world({
      [INVOICE_IN]: [
        {
          Ref_Key: DOC,
          Number: "СФП-9",
          DeletionMark: false,
          Контрагент_Key: CP,
          ДокументыОснования: [{ ДокументОснование: BUY.toUpperCase() }],
        },
      ],
    });
    const r = await m.run(tool, {
      baseDocumentRef: BUY,
      incomingNumber: "17",
      operationCode: "02",
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.notes).toContain("СФП-9");
    expect(r.notes).toContain("не задвоится ли");
    expect(m.writes[0]!.body).toMatchObject({
      ДатаВходящегоДокумента: "2026-12-10T00:00:00",
      КодВидаОперации: "02",
      СуммаДокумента: 1000,
      СуммаНДСДокумента: 200,
    });
  });
});

describe("счёт-фактура выданный Розницы", () => {
  it("дата выставления — дата документа, комментарий в документе, входящих реквизитов нет", async () => {
    const m = world({
      Document_РасходнаяНакладная: [invoiceBase({ Ref_Key: SALE, ВидОперации: "ПродажаПокупателю" })],
    });
    const r = await m.run("write.sales.create_issued_invoice", {
      baseDocumentRef: SALE,
      date: "2026-12-11",
      comment: "к отгрузке",
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(m.writes[0]!.body).toMatchObject({
      ВидОперации: "Продажа",
      ДатаВыставления: "2026-12-11T00:00:00",
      Комментарий: "к отгрузке",
    });
    expect(m.writes[0]!.body).not.toHaveProperty("НомерВходящегоДокумента");
  });
});

describe("авансовый отчёт Розницы: отказы и строки", () => {
  const tool = "write.money.create_advance_report";
  const line = { content: "Такси", amount: 500, vatRate: "БезНДС", nomenclatureRef: SVC };

  it("сотрудника нет, номенклатура — группа или не найдена — отказ без записи", async () => {
    for (const [db, args, text] of [
      [{ Catalog_Сотрудники: [] }, { person: "Петров", expenses: [line] }, "Сотрудник «Петров» не найден"],
      [{}, { person: "Иванов", expenses: [{ ...line, nomenclatureRef: GOODS }] }, GOODS],
      [{}, { person: "Иванов", expenses: [{ ...line, nomenclatureRef: DOC }] }, DOC],
    ] as const) {
      const m = world(structuredClone(db) as Record<string, Row[]>);
      const r = await m.run(tool, args);
      expect(r.isError).toBe(true);
      expect(r.text).toContain(text);
      expect(m.writes).toEqual([]);
    }
  });

  it("строка без НДС: налог ноль, единица из номенклатуры, дата документа расхода — полночь", async () => {
    const m = world();
    const r = await m.run(tool, {
      person: "Иванов",
      comment: "за декабрь",
      expenses: [{ ...line, documentDate: "2026-12-03", documentKind: "Чек" }],
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(m.writes[0]!.body).toMatchObject({
      Комментарий: "за декабрь",
      Расходы: [
        {
          СуммаНДС: 0,
          Всего: 500,
          ЕдиницаИзмерения: UNIT,
          ВидДокВходящий: "Чек",
          ДатаВходящегоДокумента: "2026-12-03T00:00:00",
        },
      ],
    });
  });

  it("пустая единица измерения в строку не пишется", async () => {
    const m = world({
      Catalog_Номенклатура: [
        { Ref_Key: SVC, Description: "Такси", ТипНоменклатуры: "Услуга", ЕдиницаИзмерения_Key: EMPTY },
      ],
    });
    const r = await m.call(tool, { person: "Иванов", expenses: [line] });
    expect((r.payload["Расходы"] as Row[])[0]).not.toHaveProperty("ЕдиницаИзмерения");
  });
});

/** Поддельная 1С с проведением: Post и Unpost меняют признак и версию, движения — из registers. */
function posting(set: string, movements: Row[]) {
  const stored: Row = {
    Ref_Key: DOC,
    Posted: false,
    DataVersion: "1",
    DeletionMark: false,
    СуммаДокумента: 600.1,
  };
  const m = mini1C("rtl30", { [set]: [stored] }, { [`${SETTLEMENTS}|${DOC}`]: movements });
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
    const action = /\/(Post|Unpost)\?/.exec(decodeURIComponent(String(input)))?.[1];
    if (!action) return inner(input, init);
    Object.assign(stored, { Posted: action === "Post", DataVersion: `${String(stored["DataVersion"])}+` });
    return new Response("", { status: 200 });
  });
  return (post = true) => m.run("write.document.post_document", { entitySet: set, ref: DOC, post });
}

describe("документы Розницы: сверка после проведения", () => {
  const settlement = (type: string, sum: number, active = true) => ({
    RecordType: type,
    Сумма: sum,
    Active: active,
  });

  it("авансовый отчёт гасит долг на сумму документа — сошлось до копейки", async () => {
    const run = posting(ADVANCE, [
      settlement("Expense", 400.03),
      settlement("Expense", 200.07),
      settlement("Expense", 999, false),
    ]);
    const r = await run();
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc).toMatchObject({ movementsVerified: true, movements: { found: 2 } });
  });

  it("погашено не столько или движений нет — не сошлось, суммы названы", async () => {
    const r = await posting(ADVANCE, [settlement("Expense", 600.1), settlement("Receipt", 0.1)])();
    expect(r.sc).toMatchObject({ movementsVerified: false, verified: false });
    expect(r.sc["movements"]).toMatchObject({
      mismatches: ["погашение долга подотчётника 600, сумма документа 600.1"],
    });
    expect((await posting(ADVANCE, [])()).sc).toMatchObject({ movementsVerified: false });
  });

  it("отмена проведения: записей не осталось — сошлось, остались — нет", async () => {
    expect((await posting(ADVANCE, [])(false)).sc).toMatchObject({ movementsVerified: true });
    const left = await posting(ADVANCE, [settlement("Expense", 600.1)])(false);
    expect(left.sc).toMatchObject({ movementsVerified: false });
    expect(left.sc["note"]).toContain("Проведение отменено");
  });

  it("счёт-фактура: движений не ищет, о чём и сказано", async () => {
    const r = await posting(INVOICE_IN, [])();
    expect(r.sc["movementsNote"]).toContain("проверено состояние документа");
    expect(r.sc).not.toHaveProperty("movementsVerified");
  });
});
