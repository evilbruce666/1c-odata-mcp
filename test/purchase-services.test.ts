import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Поступление услуг в Бухгалтерии (create_purchase с services). Так 1С заполняет строку «Услуги» на рабочих БП 3.0
 * (15.12.2026: ip и ooo, 1643 документа): вид операции «Услуги», счёт затрат (26) и субконто по видам субконто
 * счёта (статья затрат), такой же счёт и субконто НУ, подразделение затрат, НДС 19.04, «Принимается к вычету»,
 * «Принимаются» в УСН; товаров и услуг в одном документе нет. Счёт затрат задаёт пользователь: регистр счетов
 * номенклатуры его для услуг не хранит.
 */

const g = (p: string, n: number) => `${p.repeat(8)}-0000-0000-0000-${String(n).padStart(12, "0")}`;
const A26 = g("a", 26);
const A2001 = g("a", 20);
const A4401 = g("a", 44);
const A9721 = g("a", 97);
const A4402 = g("a", 45);
const A1904 = g("a", 19);
const A1903 = g("a", 18);
const A6001 = g("a", 60); // 60.01 — счёт расчётов по умолчанию
const K_COST = g("b", 1);
const K_GROUP = g("b", 2);
const K_RBP = g("b", 3);
const COST = g("c", 1);
const COST2 = g("c", 2);
const GROUP = g("c", 3);
const DEPT = g("c", 4);
const SVC = g("d", 1);
const CP = g("e", 1);
const DOC = g("f", 1);
const SET = "Document_ПоступлениеТоваровУслуг";

const kind = (n: number, key: string) => ({ LineNumber: String(n), ExtDimensionType_Key: key });
const ACCOUNTS = [
  { Ref_Key: A26, Code: "26", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [kind(1, K_COST)] },
  {
    Ref_Key: A2001,
    Code: "20.01",
    ЗапретитьИспользоватьВПроводках: false,
    ExtDimensionTypes: [kind(2, K_COST), kind(1, K_GROUP)],
  },
  {
    Ref_Key: A4401,
    Code: "44.01",
    ЗапретитьИспользоватьВПроводках: false,
    ExtDimensionTypes: [kind(1, K_COST)],
  },
  {
    Ref_Key: A9721,
    Code: "97.21",
    ЗапретитьИспользоватьВПроводках: false,
    ExtDimensionTypes: [kind(1, K_RBP)],
  },
  { Ref_Key: A4402, Code: "44.02", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [] },
  { Ref_Key: g("a", 1), Code: "44", ЗапретитьИспользоватьВПроводках: true, ExtDimensionTypes: [] },
  { Ref_Key: A1904, Code: "19.04", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [] },
  { Ref_Key: A1903, Code: "19.03", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [] },
  { Ref_Key: A6001, Code: "60.01", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [] },
  // Счёт расчётов из настроек договора подделки (синтетическая ссылка).
  {
    Ref_Key: "11111111-1111-4111-8111-111111111111",
    Code: "60.01",
    ЗапретитьИспользоватьВПроводках: false,
    ExtDimensionTypes: [],
  },
];
const KINDS = [
  { Ref_Key: K_COST, PredefinedDataName: "СтатьиЗатрат", Description: "Статьи затрат" },
  { Ref_Key: K_GROUP, PredefinedDataName: "НоменклатурныеГруппы", Description: "Номенклатурные группы" },
  { Ref_Key: K_RBP, PredefinedDataName: "РасходыБудущихПериодов", Description: "Расходы будущих периодов" },
];
const CATALOG: Record<string, Array<Record<string, unknown>>> = {
  Catalog_СтатьиЗатрат: [
    { Ref_Key: COST, Description: "Аренда", Code: "00001", DeletionMark: false },
    { Ref_Key: COST2, Description: "Связь", Code: "00002", DeletionMark: false },
  ],
  Catalog_НоменклатурныеГруппы: [{ Ref_Key: GROUP, Description: "Основная", Code: "1", DeletionMark: false }],
  Catalog_ПодразделенияОрганизаций: [{ Ref_Key: DEPT, Description: "Офис", Code: "1", DeletionMark: false }],
};

/** Отбор справочника, как в 1С: по ссылке, коду или названию. */
function byFilter(rows: Array<Record<string, unknown>>, q: FakeQuery) {
  const f = q.params.get("$filter") ?? "";
  const ref = /Ref_Key eq guid'([^']+)'/.exec(f)?.[1];
  const code = /Code eq '([^']*)'/.exec(f)?.[1];
  const name = /Description eq '([^']*)'/.exec(f)?.[1];
  const part = /substringof\('([^']*)',\s*Description\)/.exec(f)?.[1];
  return rows.filter(
    (r) =>
      (!ref || r["Ref_Key"] === ref) &&
      (code === undefined || r["Code"] === code) &&
      (name === undefined || r["Description"] === name) &&
      (part === undefined || String(r["Description"]).toLowerCase().includes(part.toLowerCase())),
  );
}

/** Запись регистра «Счета учёта номенклатуры» на все позиции: НДС по приобретённым ценностям — vat. */
const nomAccounts = (vat: string) => [
  {
    Организация_Key: "00000000-0000-0000-0000-000000000000",
    Номенклатура_Key: "00000000-0000-0000-0000-000000000000",
    ВидНоменклатуры_Key: "00000000-0000-0000-0000-000000000000",
    Склад_Key: "00000000-0000-0000-0000-000000000000",
    ТипСклада: "",
    СчетУчета_Key: "00000000-0000-0000-0000-000000000000",
    СчетУчетаНДСПоПриобретеннымЦенностям_Key: vat,
    СчетУчетаНДСПоРеализации_Key: "00000000-0000-0000-0000-000000000000",
    СчетДоходовОтРеализации_Key: "00000000-0000-0000-0000-000000000000",
    СчетРасходовОтРеализации_Key: "00000000-0000-0000-0000-000000000000",
  },
];

function setup(o: { schema?: FakeSchema; doc?: Record<string, unknown>; nomVat?: string } = {}) {
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-svc-")),
    },
    {
      schema: o.schema ?? "bp30",
      data: (q) => {
        if (q.fn) return undefined;
        if (q.base === "ChartOfAccounts_Хозрасчетный") {
          const code = /Code eq '([^']*)'/.exec(q.params.get("$filter") ?? "")?.[1];
          return code === undefined ? ACCOUNTS : ACCOUNTS.filter((a) => a.Code === code);
        }
        if (q.base === "ChartOfCharacteristicTypes_ВидыСубконтоХозрасчетные") return KINDS;
        if (CATALOG[q.base]) return byFilter(CATALOG[q.base]!, q);
        if (q.base === SET && o.doc) return [o.doc];
        if (q.base === "InformationRegister_СчетаУчетаНоменклатуры")
          return o.nomVat ? nomAccounts(o.nomVat) : [];
        return undefined;
      },
    },
  );
  const tools = (
    createServer(fake.ctx) as unknown as {
      _registeredTools: Record<
        string,
        {
          inputSchema: { parse: (v: unknown) => Record<string, unknown> };
          handler: (
            a: unknown,
            e: unknown,
          ) => Promise<{
            isError?: boolean;
            structuredContent?: Record<string, unknown>;
            content?: { text: string }[];
          }>;
        }
      >;
    }
  )._registeredTools;
  const call = async (name: string, args: Record<string, unknown>) => {
    const t = tools[name]!;
    const r = await t.handler(t.inputSchema.parse(args), {});
    return {
      err: !!r.isError,
      sc: r.structuredContent ?? {},
      text: r.content?.map((c) => c.text).join("") ?? "",
    };
  };
  return { call, fake };
}

const payloadOf = (r: { sc: Record<string, unknown> }) => r.sc["payload"] as Record<string, unknown>;
const svc = (extra: Record<string, unknown> = {}) => ({
  nomenclatureRef: SVC,
  price: 1000,
  content: "Аренда офиса за ноябрь",
  expenseAccount: "26",
  costItem: "Аренда",
  ...extra,
});
const base = { counterpartyRef: CP };

describe("create_purchase с services — Бухгалтерия", () => {
  it("счёт 26 со статьёй затрат: строка «Услуги» как у 1С, вид операции «Услуги», без товаров", async () => {
    const s = setup();
    const r = await s.call("write.purchase.create_purchase", {
      ...base,
      services: [svc({ vatRate: "НДС20", department: "Офис" })],
    });
    expect(r.err, r.text).toBe(false);
    const p = payloadOf(r);
    expect(p).toMatchObject({
      ВидОперации: "Услуги",
      СуммаДокумента: 1000,
    });
    expect(p).not.toHaveProperty("Товары");
    expect(p["Услуги"]).toEqual([
      {
        LineNumber: 1,
        Номенклатура_Key: SVC,
        Содержание: "Аренда офиса за ноябрь",
        Количество: 1,
        Цена: 1000,
        Сумма: 1000,
        СтавкаНДС: "НДС20",
        СчетЗатрат_Key: A26,
        Субконто1: COST,
        Субконто1_Type: "StandardODATA.Catalog_СтатьиЗатрат",
        Субконто2_Type: "StandardODATA.Undefined",
        Субконто3_Type: "StandardODATA.Undefined",
        ПодразделениеЗатрат_Key: DEPT,
        СчетЗатратНУ_Key: A26,
        СубконтоНУ1: COST,
        СубконтоНУ1_Type: "StandardODATA.Catalog_СтатьиЗатрат",
        СубконтоНУ2_Type: "StandardODATA.Undefined",
        СубконтоНУ3_Type: "StandardODATA.Undefined",
        СчетУчетаНДС_Key: A1904,
        СпособУчетаНДС: "ПринимаетсяКВычету",
        ОтражениеВУСН: "Принимаются",
      },
    ]);
    expect(s.fake.violations).toEqual([]);
  });

  it("20.01: номенклатурная группа и статья — по порядку видов субконто счёта; без группы — отказ", async () => {
    const s = setup();
    const r = await s.call("write.purchase.create_purchase", {
      ...base,
      services: [svc({ expenseAccount: "20.01", itemGroup: "Основная", costItem: COST2 })],
    });
    expect(r.err, r.text).toBe(false);
    expect((payloadOf(r)["Услуги"] as Record<string, unknown>[])[0]).toMatchObject({
      СчетЗатрат_Key: A2001,
      Субконто1: GROUP,
      Субконто1_Type: "StandardODATA.Catalog_НоменклатурныеГруппы",
      Субконто2: COST2,
      Субконто2_Type: "StandardODATA.Catalog_СтатьиЗатрат",
      СубконтоНУ2: COST2,
    });
    // Счёт НДС — и при «Без НДС», как в строках 1С.
    expect((payloadOf(r)["Услуги"] as Record<string, unknown>[])[0]).toMatchObject({
      СчетУчетаНДС_Key: A1904,
    });
    const no = await s.call("write.purchase.create_purchase", {
      ...base,
      services: [svc({ expenseAccount: "20.01" })],
    });
    expect(no.err).toBe(true);
    expect(no.text).toContain("номенклатурная группа (itemGroup)");
  });

  it("отказы до записи: нет статьи, чужое субконто, неподдерживаемый вид, группа счетов, лишняя статья", async () => {
    const s = setup();
    const cases: Array<[Record<string, unknown>, string]> = [
      [{ costItem: undefined }, "статья затрат (costItem)"],
      [{ expenseAccount: "97.21" }, "«Расходы будущих периодов», его коннектор не заполняет"],
      [{ expenseAccount: "44" }, "группа"],
      [{ expenseAccount: "44.02" }, "нет субконто «Статья затрат» — costItem не применится"],
      [{ expenseAccount: "99.99" }, "не найден в плане счетов"],
      [{ costItem: "Нет такой" }, "не найдено"],
    ];
    for (const [extra, text] of cases) {
      const r = await s.call("write.purchase.create_purchase", { ...base, services: [svc(extra)] });
      expect(r.err, JSON.stringify(extra)).toBe(true);
      expect(r.text).toContain(text);
    }
    expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });

  it("товары и услуги вместе и ни того ни другого — отказ", async () => {
    const s = setup();
    const both = await s.call("write.purchase.create_purchase", {
      ...base,
      lines: [{ nomenclatureRef: SVC, quantity: 1, price: 1 }],
      services: [svc()],
    });
    expect(both.err).toBe(true);
    expect(both.text).toContain("отдельными документами");
    const none = await s.call("write.purchase.create_purchase", base);
    expect(none.err).toBe(true);
    expect(none.text).toContain("lines (товары) или services (услуги)");
  });

  it("Управление торговлей: services — отказ с подсказкой", async () => {
    const s = setup({ schema: "ut11" });
    const r = await s.call("write.purchase.create_purchase", { ...base, services: [svc()] });
    expect(r.err).toBe(true);
    expect(r.text).toContain("только для Бухгалтерии");
  });
});

describe("правка поступления услуг: замкнутый путь", () => {
  const row = (n: number, extra: Record<string, unknown> = {}) => ({
    Ref_Key: DOC,
    LineNumber: String(n),
    Номенклатура_Key: SVC,
    Содержание: `Услуга ${n}`,
    Количество: 1,
    Цена: 100,
    Сумма: 100,
    СтавкаНДС: "БезНДС",
    СуммаНДС: 0,
    СчетЗатрат_Key: A26,
    ПодразделениеЗатрат_Key: DEPT,
    Субконто1: COST,
    Субконто1_Type: "StandardODATA.Catalog_СтатьиЗатрат",
    Субконто2: "",
    Субконто2_Type: "StandardODATA.Undefined",
    Субконто3: "",
    Субконто3_Type: "StandardODATA.Undefined",
    СчетЗатратНУ_Key: A26,
    СубконтоНУ1: COST,
    СубконтоНУ1_Type: "StandardODATA.Catalog_СтатьиЗатрат",
    СубконтоНУ2: "",
    СубконтоНУ2_Type: "StandardODATA.Undefined",
    СубконтоНУ3: "",
    СубконтоНУ3_Type: "StandardODATA.Undefined",
    СчетУчетаНДС_Key: "00000000-0000-0000-0000-000000000000",
    СпособУчетаНДС: "ПринимаетсяКВычету",
    ОтражениеВУСН: "Принимаются",
    ...extra,
  });
  const doc = (rows: Array<Record<string, unknown>>) => ({
    Ref_Key: DOC,
    Posted: false,
    DeletionMark: false,
    DataVersion: "1",
    Date: "2026-12-01T00:00:00",
    ВидОперации: "Услуги",
    Организация_Key: g("9", 1),
    Контрагент_Key: CP,
    СуммаДокумента: rows.reduce((a, r) => a + Number(r["Сумма"]), 0),
    СуммаВключаетНДС: true,
    Товары: [],
    Услуги: rows,
  });
  const twice = async (s: ReturnType<typeof setup>, name: string, args: Record<string, unknown>) => {
    const p = await s.call(name, args);
    if (p.err) return p;
    return s.call(name, { ...args, confirm: true, operationId: p.sc["operationId"] });
  };

  it("добавленная строка берёт счёт и статью у прежних строк; без счёта товаров", async () => {
    const s = setup({ doc: doc([row(1)]) });
    const r = await s.call("write.document.add_document_line", {
      entitySet: SET,
      ref: DOC,
      line: { nomenclatureRef: SVC, quantity: 2, price: 50, content: "Ещё" },
    });
    expect(r.err, r.text).toBe(false);
    const rows = (r.sc["fields"] as Record<string, unknown>)["Услуги"] as Record<string, unknown>[];
    expect(rows[1]).toMatchObject({
      СчетЗатрат_Key: A26,
      Субконто1: COST,
      ПодразделениеЗатрат_Key: DEPT,
      Сумма: 100,
    });
    for (const x of rows) expect(x).not.toHaveProperty("СчетУчета_Key");
    expect(s.fake.violations).toEqual([]);
  });

  it("строки с разной статьёй — новая строка: отказ; замена своих строк — без отказа", async () => {
    const s = setup({
      doc: doc([row(1), row(2, { Субконто1: COST2, СубконтоНУ1: COST2, Номенклатура_Key: g("d", 2) })]),
    });
    const add = await s.call("write.document.add_document_line", {
      entitySet: SET,
      ref: DOC,
      line: { nomenclatureRef: g("d", 3), quantity: 1, price: 1 },
    });
    expect(add.err).toBe(true);
    expect(add.text).toContain("разные счета затрат или статьи");
    const remove = await twice(s, "write.document.remove_document_line", {
      entitySet: SET,
      ref: DOC,
      lineNumber: 2,
    });
    expect(remove.err, remove.text).toBe(false);
    expect(s.fake.violations).toEqual([]);
  });

  it("замена строк целиком: прежняя услуга сохраняет аналитику, новая — берёт общую", async () => {
    const s = setup({ doc: doc([row(1)]) });
    const r = await s.call("write.document.update_document_lines", {
      entitySet: SET,
      ref: DOC,
      lines: [
        { nomenclatureRef: SVC, quantity: 3, price: 100 },
        { nomenclatureRef: g("d", 9), quantity: 1, price: 10, content: "Новая" },
      ],
    });
    expect(r.err, r.text).toBe(false);
    const rows = (r.sc["fields"] as Record<string, unknown>)["Услуги"] as Record<string, unknown>[];
    expect(rows.map((x) => [x["Сумма"], x["СчетЗатрат_Key"], x["Субконто1"], x["Содержание"]])).toEqual([
      [300, A26, COST, "Услуга 1"],
      [10, A26, COST, "Новая"],
    ]);
    expect(s.fake.violations).toEqual([]);
  });

  it("правка цены, когда одна услуга в двух строках: аналитика — у строк документа", async () => {
    const s = setup({ doc: doc([row(1), row(2)]) });
    const r = await s.call("write.document.update_document_lines", {
      entitySet: SET,
      ref: DOC,
      lines: [
        { nomenclatureRef: SVC, quantity: 1, price: 150 },
        { nomenclatureRef: SVC, quantity: 1, price: 250 },
      ],
    });
    expect(r.err, r.text).toBe(false);
    const rows = (r.sc["fields"] as Record<string, unknown>)["Услуги"] as Record<string, unknown>[];
    expect(
      rows.map((x) => [x["Сумма"], x["СчетЗатрат_Key"], x["Субконто1"], x["ПодразделениеЗатрат_Key"]]),
    ).toEqual([
      [150, A26, COST, DEPT],
      [250, A26, COST, DEPT],
    ]);
    expect(s.fake.violations).toEqual([]);
  });

  it("замена услуги другой номенклатурой: аналитика — у прежней строки", async () => {
    const s = setup({ doc: doc([row(1)]) });
    const r = await s.call("write.document.update_document_lines", {
      entitySet: SET,
      ref: DOC,
      lines: [{ nomenclatureRef: g("d", 7), quantity: 1, price: 80, content: "Другая" }],
    });
    expect(r.err, r.text).toBe(false);
    const rows = (r.sc["fields"] as Record<string, unknown>)["Услуги"] as Record<string, unknown>[];
    expect(rows[0]).toMatchObject({
      Номенклатура_Key: g("d", 7),
      СчетЗатрат_Key: A26,
      Субконто1: COST,
      СчетУчетаНДС_Key: A1904,
    });
  });

  it("удаление строки не трогает счёт НДС соседней", async () => {
    const s = setup({ doc: doc([row(1), row(2)]) });
    const r = await s.call("write.document.remove_document_line", {
      entitySet: SET,
      ref: DOC,
      lineNumber: 1,
    });
    expect(r.err, r.text).toBe(false);
    const rows = (r.sc["fields"] as Record<string, unknown>)["Услуги"] as Record<string, unknown>[];
    expect(rows).toHaveLength(1);
    // Как было в документе (пусто), а не 19.04.
    expect(rows[0]!["СчетУчетаНДС_Key"]).toBe("00000000-0000-0000-0000-000000000000");
  });

  it("счёт НДС из регистра номенклатуры — один и тот же при создании и при добавлении строки", async () => {
    const s = setup({ doc: doc([row(1)]), nomVat: A1903 });
    const made = await s.call("write.purchase.create_purchase", { ...base, services: [svc()] });
    expect((payloadOf(made)["Услуги"] as Record<string, unknown>[])[0]).toMatchObject({
      СчетУчетаНДС_Key: A1903,
    });
    const add = await s.call("write.document.add_document_line", {
      entitySet: SET,
      ref: DOC,
      line: { nomenclatureRef: SVC, quantity: 1, price: 1 },
    });
    expect(add.err, add.text).toBe(false);
    const rows = (add.sc["fields"] as Record<string, unknown>)["Услуги"] as Record<string, unknown>[];
    expect(rows[1]).toMatchObject({ СчетУчетаНДС_Key: A1903 });
  });

  it("товары и услуги в одном поступлении — правка строк отказывает; счёт в строке поступления — отказ", async () => {
    const mixed = {
      ...doc([row(1)]),
      Товары: [{ Ref_Key: DOC, LineNumber: "1", Номенклатура_Key: SVC, Количество: 1, Цена: 5, Сумма: 5 }],
    };
    const s = setup({ doc: mixed });
    for (const [name, args] of [
      ["write.document.update_document_lines", { lines: [{ nomenclatureRef: SVC, quantity: 1, price: 1 }] }],
      ["write.document.add_document_line", { line: { nomenclatureRef: SVC, quantity: 1, price: 1 } }],
      ["write.document.remove_document_line", { lineNumber: 1 }],
    ] as const) {
      const r = await s.call(name, { entitySet: SET, ref: DOC, ...args });
      expect(r.err, name).toBe(true);
      expect(r.text).toContain("и «Товары», и «Услуги»");
    }
    const one = setup({ doc: doc([row(1)]) });
    const acc = await one.call("write.document.update_document_lines", {
      entitySet: SET,
      ref: DOC,
      lines: [{ nomenclatureRef: SVC, quantity: 1, price: 1, expenseAccount: "44.01" }],
    });
    expect(acc.err).toBe(true);
    expect(acc.text).toContain("incomeAccount и expenseAccount не применяются");
    // Товарное поступление: отказ с текстом про товары, а не про услуги.
    const goods = setup({
      doc: {
        ...doc([]),
        ВидОперации: "Товары",
        Товары: [{ Ref_Key: DOC, LineNumber: "1", Номенклатура_Key: SVC, Количество: 1, Цена: 5, Сумма: 5 }],
      },
    });
    const g2 = await goods.call("write.document.add_document_line", {
      entitySet: SET,
      ref: DOC,
      line: { nomenclatureRef: SVC, quantity: 1, price: 1, expenseAccount: "90.02.1" },
    });
    expect(g2.err).toBe(true);
    expect(g2.text).toContain("поступления товаров");
    expect(g2.text).not.toContain("services");
    expect([...s.fake.requests, ...one.fake.requests].filter((q) => q.method !== "GET")).toEqual([]);
  });

  it("копия поступления услуг — строки со счетами и статьёй, без лишних полей", async () => {
    const s = setup({ doc: doc([row(1)]) });
    const r = await s.call("write.document.copy_document", { entitySet: SET, ref: DOC });
    expect(r.err, r.text).toBe(false);
    expect((payloadOf(r)["Услуги"] as Record<string, unknown>[])[0]).toMatchObject({
      СчетЗатрат_Key: A26,
      Субконто1: COST,
    });
    expect(s.fake.violations).toEqual([]);
  });
});
