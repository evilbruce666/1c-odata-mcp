import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { characteristicOwner, characteristicsSavedNote, seriesWithout } from "../src/tools/characteristic.js";
import { linkOrderRows, withOrderCharacteristics, type SalesLine } from "../src/tools/trade-sales.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Характеристики номенклатуры в УТ 11, КА 2 и ERP 2. Метрика приёмки: чужая, помеченная или ненужная характеристика до
 * 1С не доходит; своя попадает и в «Товары», и в «Серии»; неуказанная — заметка со списком, а не отказ; правка строк её
 * не теряет; Бухгалтерия и Розница работают как раньше. Схемы — ut11 (описание справочника перенесено из полной схемы
 * КА 2.6: в живой УТ он не опубликован) и ka26. Имена выдуманы.
 */

const g = (p: string, n: number) => `${p.repeat(8)}-0000-4000-8000-${String(n).padStart(12, "0")}`;
const EMPTY = "00000000-0000-0000-0000-000000000000";
const [ORG, WH, WH2, CP, PARTNER, AGR] = [g("b", 1), g("a", 1), g("a", 2), g("e", 1), g("e", 2), g("e", 4)];
const [NOVAT, RUB, SERIES] = [g("d", 1), g("a", 9), g("5", 1)];
const [KIND, KIND2] = [g("1", 1), g("1", 2)];
/** Туфли — свои характеристики; футболка и майка — общие для вида; носки — вида KIND2; сумка — без учёта. */
const [SHOE, SHIRT, VEST, SOCK, BAG, BOOT] = [1, 2, 3, 4, 5, 6].map((i) => g("c", i)) as [
  string,
  string,
  string,
  string,
  string,
  string,
];
const [C42, C43, C_OLD, C_RED, C_WOOL, C_BOOT] = [1, 2, 3, 4, 5, 6].map((i) => g("f", i)) as [
  string,
  string,
  string,
  string,
  string,
  string,
];
const PRICE_C = g("7", 1);

const item = (ref: string, name: string, usage: string, extra: Record<string, unknown> = {}) => ({
  Ref_Key: ref,
  Description: name,
  ТипНоменклатуры: "Товар",
  IsFolder: false,
  DeletionMark: false,
  ВидНоменклатуры_Key: KIND,
  ИспользованиеХарактеристик: usage,
  ВладелецХарактеристик_Key: EMPTY,
  ...extra,
});
const ITEMS = [
  item(SHOE, "Туфли", "ИндивидуальныеДляНоменклатуры"),
  item(SHIRT, "Футболка", "ОбщиеДляВидаНоменклатуры", { ВладелецХарактеристик_Key: KIND }),
  item(VEST, "Майка", "ОбщиеДляВидаНоменклатуры"),
  item(SOCK, "Носки", "ОбщиеСДругимВидомНоменклатуры", { ВладелецХарактеристик_Key: KIND2 }),
  item(BAG, "Сумка", "НеИспользовать"),
  item(BOOT, "Сапоги", "ИндивидуальныеДляНоменклатуры"),
];
const char = (
  ref: string,
  name: string,
  owner: string,
  set: "Номенклатура" | "ВидыНоменклатуры",
  extra: Record<string, unknown> = {},
): Record<string, unknown> => ({
  Ref_Key: ref,
  Description: name,
  Owner: owner,
  Owner_Type: `StandardODATA.Catalog_${set}`,
  DeletionMark: false,
  ХарактеристикаНоменклатурыДляЦенообразования_Key: EMPTY,
  ...extra,
});
const CHARS = [
  char(C42, "42", SHOE, "Номенклатура", { ХарактеристикаНоменклатурыДляЦенообразования_Key: PRICE_C }),
  char(C43, "43", SHOE, "Номенклатура"),
  char(C_OLD, "40", SHOE, "Номенклатура", { DeletionMark: true }),
  char(C_RED, "Красный", KIND, "ВидыНоменклатуры"),
  char(C_WOOL, "Шерсть", KIND2, "ВидыНоменклатуры"),
  char(C_BOOT, "41", BOOT, "Номенклатура"),
];
const TABLES: Record<string, Record<string, unknown>[]> = {
  Catalog_Организации: [{ Ref_Key: ORG, Description: "ТЕСТ", Code: "1" }],
  Catalog_Склады: [
    { Ref_Key: WH, Description: "Основной", Code: "1" },
    { Ref_Key: WH2, Description: "Второй", Code: "2" },
  ],
  Catalog_Контрагенты: [{ Ref_Key: CP, Description: "ZZ-TEST", Code: "1", Партнер_Key: PARTNER }],
  Catalog_СтавкиНДС: [{ Ref_Key: NOVAT, Description: "Без НДС", Code: "1" }],
  Catalog_Валюты: [{ Ref_Key: RUB, Description: "RUB", Code: "643" }],
  Catalog_ВидыЦен: [
    {
      Ref_Key: g("e", 7),
      Description: "Закупочная",
      Code: "1",
      Статус: "Действует",
      ВалютаЦены_Key: RUB,
      ВлияющиеВидыЦен: [],
    },
  ],
  ChartOfCharacteristicTypes_СтатьиДоходов: [{ Ref_Key: g("e", 8), Description: "Излишки", Code: "1" }],
  ChartOfCharacteristicTypes_СтатьиРасходов: [{ Ref_Key: g("e", 9), Description: "Брак", Code: "1" }],
  Catalog_СоглашенияСКлиентами: [
    { Ref_Key: AGR, Description: "Основное", Организация_Key: ORG, Статус: "Действует" },
  ],
  Catalog_ВидыНоменклатуры: [{ Ref_Key: KIND, Description: "Одежда", ИспользоватьСерии: false }],
};

/** Отбор, как его выполнила бы 1С: ссылка, код или наименование, владелец составного типа, пометка. */
function pick(rows: readonly Record<string, unknown>[], filter: string): Record<string, unknown>[] {
  const owners = [...filter.matchAll(/Owner eq cast\(guid'([0-9a-f-]{36})', '([^']+)'\)/gi)].map(
    (m) => `${m[1]!.toLowerCase()} StandardODATA.${m[2]}`,
  );
  const refs = [...filter.matchAll(/Ref_Key eq guid'([0-9a-f-]{36})'/gi)].map((m) => m[1]!.toLowerCase());
  const s = /(Code|Description) eq '((?:[^']|'')*)'/.exec(filter);
  return rows.filter(
    (r) =>
      (!owners.length || owners.includes(`${String(r["Owner"])} ${String(r["Owner_Type"])}`)) &&
      (!refs.length || refs.includes(String(r["Ref_Key"]))) &&
      (!s || String(r[s[1]!]) === s[2]) &&
      (!filter.includes("DeletionMark eq false") || r["DeletionMark"] !== true),
  );
}

const dirs: string[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

type Row = Record<string, unknown>;
function setup(
  schema: FakeSchema = "ut11",
  o: {
    hidden?: string[];
    data?: (q: FakeQuery) => Row[] | undefined;
    /** 1С сбрасывает характеристику строк при записи. */
    dropOnSave?: boolean;
    chars?: Row[];
    /** Движения регистров при чтении набора записей: имя регистра → записи. */
    records?: Record<string, Row[]>;
  } = {},
) {
  const dir = mkdtempSync(join(tmpdir(), "1c-odata-char-"));
  dirs.push(dir);
  const queries: FakeQuery[] = [];
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_REQUIRE_PREVIEW: "false",
      ODATA_WRITE_JOURNAL_DIR: dir,
    },
    {
      schema,
      ...(o.hidden ? { hidden: o.hidden } : {}),
      data: (q) => {
        queries.push(q);
        const own = o.data?.(q);
        if (own) return own;
        if (q.fn) return undefined;
        const f = q.params.get("$filter") ?? "";
        if (q.base === "Catalog_Номенклатура") return pick(ITEMS, f);
        if (q.base === "Catalog_ХарактеристикиНоменклатуры") return pick(o.chars ?? CHARS, f);
        // Последний проведённый документ: налогообложение НДС берётся из него.
        if (/^Document_/.test(q.base) && f.includes("Posted eq true"))
          return [
            {
              Number: "1",
              Date: "2026-12-01T00:00:00",
              НалогообложениеНДС: "ПродажаНеОблагаетсяНДС",
              ПеремещениеПодДеятельность: "ПродажаНеОблагаетсяНДС",
              СборкаПодДеятельность: "ПродажаНеОблагаетсяНДС",
            },
          ];
        return TABLES[q.base] ? pick(TABLES[q.base]!, f) : undefined;
      },
    },
  );
  const docs = new Map<string, Row>();
  const posts: Array<{ set: string; body: Row }> = [];
  const patches: Row[] = [];
  const inner = globalThis.fetch;
  const json = (status: number, body: unknown) =>
    new Response(JSON.stringify(body), { status, headers: { "Content-Type": "application/json" } });
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = decodeURIComponent(
      typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
    );
    const path = url.replace(/^.*?standard\.odata\//, "");
    const method = (init?.method ?? "GET").toUpperCase();
    const ref = /^\w+[^(]*\(guid'([0-9a-f-]{36})'\)/i.exec(path)?.[1]?.toLowerCase();
    const register = /^(AccumulationRegister_[^(]+)\(Recorder=/.exec(path)?.[1];
    if (register && o.records) {
      const rows = o.records[register] ?? [];
      return rows.length
        ? json(200, { RecordSet: rows.map((r) => ({ ...r, Active: true })) })
        : json(404, { "odata.error": { code: "9", message: { lang: "ru", value: "не найден" } } });
    }
    const saved = (body: Row): Row =>
      o.dropOnSave
        ? {
            ...body,
            Товары: ((body["Товары"] as Row[]) ?? []).map((r) => ({ ...r, Характеристика_Key: EMPTY })),
          }
        : body;
    if (method === "POST" && !ref) {
      const res = await inner(input, init);
      if (!res.ok) return res;
      const body = JSON.parse(String(init?.body)) as Row;
      posts.push({ set: /^[^(?]+/.exec(path)![0], body });
      docs.set(String(body["Ref_Key"]).toLowerCase(), saved(body));
      return json(201, { ...saved(body), DataVersion: "v1" });
    }
    if (method === "PATCH" && ref) {
      const res = await inner(input, init);
      if (!res.ok) return res;
      const body = JSON.parse(String(init?.body)) as Row;
      patches.push(body);
      docs.set(ref, { ...docs.get(ref), ...saved(body) });
      return json(200, { ...docs.get(ref), Ref_Key: ref });
    }
    if (method === "GET" && ref && docs.has(ref))
      return json(200, { Posted: false, DataVersion: "v1", ...docs.get(ref), Ref_Key: ref });
    return inner(input, init);
  });
  const call = async (name: string, args: Row) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name, arguments: args })) as {
      isError?: boolean;
      structuredContent?: Row;
      content: { text: string }[];
    };
    const sc = r.structuredContent ?? {};
    return {
      isError: !!r.isError,
      sc,
      text: r.content.map((c) => c.text).join(""),
      notes: ((sc["notes"] as string[] | undefined) ?? []).join("\n"),
      payload: (sc["payload"] ?? sc["fields"] ?? {}) as Row & { Товары: Row[]; Серии: Row[] },
    };
  };
  const run = async (name: string, args: Row) => {
    const preview = await call(name, args);
    if (preview.isError) return preview;
    const operationId = preview.sc["operationId"];
    return call(name, { ...args, confirm: true, ...(operationId ? { operationId } : {}) });
  };
  const reads = (base: string) => queries.filter((q) => q.base === base).length;
  return { call, run, posts, patches, docs, fake, queries, reads };
}
type S = ReturnType<typeof setup>;

const SHIP = "write.sales.create_shipment";
const SALE = "Document_РеализацияТоваровУслуг";
const line = (ref: string, characteristicRef?: string, extra: Row = {}) => ({
  nomenclatureRef: ref,
  quantity: 2,
  price: 50,
  ...(characteristicRef ? { characteristicRef } : {}),
  ...extra,
});
const base = { organization: "ТЕСТ", counterpartyRef: CP, warehouse: "Основной" };
/** Запись не ушла, запросы — по схеме. */
const nothingWritten = (s: S) => {
  expect(s.fake.requests.filter((r) => r.method !== "GET")).toEqual([]);
  expect(s.fake.violations).toEqual([]);
};

/** Все документы, где у строки есть характеристика: инструмент и его аргументы для строк. */
const RETURN_BASIS = {
  data: (q: FakeQuery) =>
    /^Document_(Реализация|Приобретение)ТоваровУслуг$/.test(q.base) &&
    !(q.params.get("$filter") ?? "").includes("Posted eq true")
      ? [{ Ref_Key: g("9", 1), Posted: true }]
      : undefined,
};
const DOCS: Array<[string, (lines: Row[]) => Row]> = [
  [SHIP, (lines) => ({ ...base, lines })],
  ["write.purchase.create_purchase", (lines) => ({ ...base, lines })],
  ["write.sales.create_customer_order", (lines) => ({ ...base, lines })],
  ["write.purchase.create_supplier_order", (lines) => ({ ...base, lines })],
  ["write.warehouse.create_return_from_customer", (lines) => ({ ...base, basisRef: g("9", 1), lines })],
  ["write.warehouse.create_return_to_supplier", (lines) => ({ ...base, basisRef: g("9", 1), lines })],
  [
    "write.warehouse.create_transfer",
    (lines) => ({ organization: "ТЕСТ", fromWarehouse: "Основной", toWarehouse: "Второй", lines }),
  ],
  [
    "write.warehouse.create_surplus",
    (lines) => ({
      organization: "ТЕСТ",
      warehouse: "Основной",
      priceKind: "Закупочная",
      incomeItem: "Излишки",
      lines,
    }),
  ],
  [
    "write.warehouse.create_writeoff",
    (lines) => ({ organization: "ТЕСТ", warehouse: "Основной", expenseItem: "Брак", lines }),
  ],
  [
    "write.warehouse.create_inventory",
    (lines) => ({
      warehouse: "Основной",
      lines: lines.map(({ quantity, ...l }) => ({ ...l, factQuantity: quantity, accountingQuantity: 1 })),
    }),
  ],
];

describe("строки документов: characteristicRef", () => {
  it.each((["ut11", "ka26"] as const).flatMap((schema) => DOCS.map(([t, a]) => [schema, t, a] as const)))(
    "%s %s: своя характеристика — в строке, запись = предпросмотр; чужая — отказ до записи",
    async (schema, tool, args) => {
      const s = setup(schema, RETURN_BASIS);
      const input = args([line(SHOE, C42), line(SHIRT, C_RED), line(BAG)]);
      const p = await s.call(tool, input);
      expect(p.isError, p.text.slice(0, 500)).toBe(false);
      expect(p.payload.Товары.map((r) => r["Характеристика_Key"])).toEqual([C42, C_RED, undefined]);
      expect(p.notes).toContain("«Туфли» — «42», «Футболка» — «Красный»");
      expect(p.notes).not.toContain("characteristicRef в строке не указан");
      const bad = await s.call(tool, args([line(SHOE, C_BOOT)]));
      expect(bad.isError).toBe(true);
      expect(bad.text).toContain("не принадлежит «Туфли»");
      expect(bad.text).toContain("Ничего не записано.");
      nothingWritten(s);
      const done = await s.run(tool, input);
      expect(done.isError, done.text.slice(0, 500)).toBe(false);
      expect((s.posts[0]!.body["Товары"] as Row[])[0]!["Характеристика_Key"]).toBe(C42);
      expect(s.fake.violations).toEqual([]);
    },
  );

  it.each([
    ["нет такой", SHOE, g("f", 99), "не найдена"],
    ["помечена на удаление", SHOE, C_OLD, "помечена на удаление"],
    ["другой номенклатуры", BOOT, C42, "не принадлежит «Сапоги»"],
    ["вида, а у позиции свои", SHOE, C_RED, "не принадлежит «Туфли»"],
    ["своего вида, а характеристики общие с другим", SOCK, C_RED, "не принадлежит «Носки»"],
    ["позиция без учёта по характеристикам", BAG, C42, "не ведётся"],
  ])("%s — отказ без записи", async (_n, ref, c, says) => {
    const s = setup();
    const r = await s.call(SHIP, { ...base, lines: [line(ref, c)] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(says);
    expect(r.text).toContain("Ничего не записано.");
    nothingWritten(s);
  });

  it("владелец: вид из карточки или вид номенклатуры, другой вид — тоже принимаются", async () => {
    const s = setup();
    const r = await s.call(SHIP, {
      ...base,
      lines: [line(SHIRT, C_RED), line(VEST, C_RED), line(SOCK, C_WOOL)],
    });
    expect(r.isError, r.text.slice(0, 300)).toBe(false);
  });

  it("не указана — заметка с товаром и списком (помеченных нет), а не отказ", async () => {
    const s = setup();
    const r = await s.call(SHIP, { ...base, lines: [line(SHOE), line(SHIRT), line(BAG)] });
    expect(r.isError, r.text.slice(0, 300)).toBe(false);
    expect(r.notes).toContain(`«Туфли»: «42» (${C42}), «43» (${C43})`);
    expect(r.notes).toContain(`«Футболка»: «Красный» (${C_RED})`);
    expect(r.notes).not.toContain(C_OLD);
    expect(r.notes).not.toContain("Сумка");
    for (const row of r.payload.Товары) expect(row).not.toHaveProperty("Характеристика_Key");
    nothingWritten(s);
  });

  it("список в заметке: до 10 характеристик и до 10 товаров, у товара без характеристик — подсказка завести", async () => {
    const many = Array.from({ length: 15 }, (_, i) => char(g("8", i + 1), `р${i}`, SHOE, "Номенклатура"));
    const s = setup("ut11", { chars: many });
    const r = await s.call(SHIP, { ...base, lines: [line(SHOE), line(BOOT)] });
    expect(r.notes.match(/88888888-/g)).toHaveLength(10);
    expect(r.notes).toContain("и другие");
    expect(r.notes).toContain("«Сапоги»: характеристик ещё нет — write.catalog.create_characteristic");
  });

  it("чтения: товары без учёта — одно чтение карточек, справочник характеристик не читается", async () => {
    const s = setup();
    await s.call(SHIP, { ...base, lines: [line(BAG), line(BAG)] });
    // Карточки для проверки и названия предпросмотра.
    expect(s.reads("Catalog_Номенклатура")).toBe(2);
    expect(s.reads("Catalog_ХарактеристикиНоменклатуры")).toBe(0);
  });

  it("чтения: 40 строк с характеристиками и без — по одному запросу на справочник, не по одному на строку", async () => {
    const s = setup();
    const lines = Array.from({ length: 20 }, () => [line(SHOE, C42), line(SHIRT)]).flat();
    const r = await s.call(SHIP, { ...base, lines });
    expect(r.isError, r.text.slice(0, 300)).toBe(false);
    // Характеристики по ссылкам и список владельцев для заметки.
    expect(s.reads("Catalog_ХарактеристикиНоменклатуры")).toBe(2);
  });

  it("справочник не опубликован: без характеристики — заметка без списка, с ней — отказ", async () => {
    const s = setup("ut11", { hidden: ["Catalog_ХарактеристикиНоменклатуры"] });
    const bare = await s.call(SHIP, { ...base, lines: [line(SHOE)] });
    expect(bare.isError, bare.text.slice(0, 300)).toBe(false);
    expect(bare.notes).toContain("не опубликован");
    const named = await s.call(SHIP, { ...base, lines: [line(SHOE, C42)] });
    expect(named.isError).toBe(true);
    nothingWritten(s);
  });

  it("серии: характеристика и в «Товарах», и в «Сериях» — реализация и перемещение", async () => {
    const s = setup();
    const lines = [line(SHOE, C42, { seriesRef: SERIES })];
    for (const [tool, args] of [DOCS[0]!, DOCS[6]!]) {
      const r = await s.call(tool, args(lines));
      expect(r.isError, r.text.slice(0, 300)).toBe(false);
      expect(r.payload.Товары[0]!["Характеристика_Key"]).toBe(C42);
      expect(r.payload.Серии[0]).toMatchObject({ Серия_Key: SERIES, Характеристика_Key: C42 });
    }
    nothingWritten(s);
  });

  it("1С сбросила характеристику при записи — предупреждение в ответе", async () => {
    const s = setup("ut11", { dropOnSave: true });
    const r = await s.run(SHIP, { ...base, lines: [line(SHOE, C42)] });
    expect(r.isError, r.text.slice(0, 300)).toBe(false);
    expect(r.notes).toContain("сохранила характеристику в 0 строках из 1");
    expect(characteristicsSavedNote([{ Характеристика_Key: C42 }], {})).toBeUndefined();
  });

  it("счёт клиенту в УТ строк не хранит — отказ, а не молчаливая потеря", async () => {
    const s = setup();
    const r = await s.call("write.sales.create_invoice", { counterpartyRef: CP, lines: [line(SHOE, C42)] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("characteristicRef");
    nothingWritten(s);
  });
});

describe("create_characteristic: УТ и КА", () => {
  const CHAR = "write.catalog.create_characteristic";
  it.each([
    ["ut11", SHOE, "Номенклатура", SHOE, KIND],
    ["ka26", SHOE, "Номенклатура", SHOE, KIND],
    ["ut11", SHIRT, "ВидыНоменклатуры", KIND, KIND],
    ["ut11", VEST, "ВидыНоменклатуры", KIND, KIND],
    ["ka26", SOCK, "ВидыНоменклатуры", KIND2, KIND2],
  ] as const)("%s: %s — владелец %s", async (schema, ref, set, owner, kind) => {
    const s = setup(schema);
    const p = await s.call(CHAR, { nomenclatureRef: ref, name: "Новая" });
    const r = await s.run(CHAR, { nomenclatureRef: ref, name: "Новая" });
    expect(r.isError, r.text.slice(0, 300)).toBe(false);
    expect(s.posts[0]).toMatchObject({
      set: "Catalog_ХарактеристикиНоменклатуры",
      body: {
        Description: "Новая",
        НаименованиеПолное: "Новая",
        Owner: owner,
        Owner_Type: `StandardODATA.Catalog_${set}`,
        ВидНоменклатуры_Key: kind,
      },
    });
    expect(p.notes.includes("станет доступна всем позициям")).toBe(set === "ВидыНоменклатуры");
    expect(s.fake.violations).toEqual([]);
  });

  it.each([
    ["дубль у номенклатуры", { nomenclatureRef: SHOE, name: "42" }, C42],
    ["дубль у вида", { nomenclatureRef: VEST, name: "Красный" }, C_RED],
    ["учёт не ведётся", { nomenclatureRef: BAG, name: "42" }, "не ведётся"],
    ["артикула нет", { nomenclatureRef: SHOE, name: "44", article: "A" }, "article"],
    ["позиции нет", { nomenclatureRef: g("c", 99), name: "44" }, "не найдена"],
  ])("%s — отказ без записи", async (_n, args, says) => {
    const s = setup();
    const r = await s.call(CHAR, args);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(says);
    expect(r.text).toContain("Ничего не записано.");
    nothingWritten(s);
  });

  it("то же название у другого владельца или у помеченной — не дубль", async () => {
    const s = setup();
    for (const args of [
      { nomenclatureRef: BOOT, name: "42" },
      { nomenclatureRef: SHOE, name: "40" },
    ])
      expect((await s.call(CHAR, args)).isError).toBe(false);
  });

  it("владелец: вид не указан, неизвестное значение — причина, а не пустая ссылка", () => {
    const card = (usage: string, extra: Row = {}) =>
      characteristicOwner({ Ref_Key: SHOE, ИспользованиеХарактеристик: usage, ...extra } as never);
    expect(card("ОбщиеСДругимВидомНоменклатуры", { ВидНоменклатуры_Key: KIND })).toHaveProperty("reason");
    expect(card("ОбщиеДляВидаНоменклатуры", { ВладелецХарактеристик_Key: EMPTY })).toHaveProperty("reason");
    expect(card("Новое")).toHaveProperty("reason");
    expect(card("")).toHaveProperty("reason");
  });
});

describe("правка строк", () => {
  const create = async (s: S, tool: string, args: Row) => {
    const r = await s.run(tool, args);
    expect(r.isError, r.text.slice(0, 400)).toBe(false);
    return String(s.posts.at(-1)!.body["Ref_Key"]);
  };
  const TRANSFER = "Document_ПеремещениеТоваров";
  const KINDS: Array<[string, string, (l: Row[]) => Row]> = [
    [SALE, SHIP, DOCS[0]![1]],
    [TRANSFER, "write.warehouse.create_transfer", DOCS[6]![1]],
  ];

  it.each(KINDS)(
    "%s: замена без характеристики — отказ с перечнем, с ней — запись",
    async (set, tool, args) => {
      const s = setup();
      const ref = await create(s, tool, args([line(SHOE, C42), line(BAG)]));
      const UPDATE = "write.document.update_document_lines";
      const lost = await s.call(UPDATE, { entitySet: set, ref, lines: [line(SHOE), line(BAG)] });
      expect(lost.isError).toBe(true);
      expect(lost.text).toContain(`«Туфли» — «42» (${C42})`);
      expect(lost.text).toContain("Ничего не записано.");
      expect(s.patches).toEqual([]);
      const ok = await s.call(UPDATE, {
        entitySet: set,
        ref,
        lines: [line(SHOE, C43), line(BAG)],
        confirm: true,
      });
      expect(ok.isError, ok.text.slice(0, 400)).toBe(false);
      expect(ok.sc["verified"]).toBe(true);
      expect((s.patches[0]!["Товары"] as Row[])[0]!["Характеристика_Key"]).toBe(C43);
      // Товар убран из документа целиком — терять нечего.
      const gone = await s.call(UPDATE, { entitySet: set, ref, lines: [line(BAG)] });
      expect(gone.isError, gone.text.slice(0, 300)).toBe(false);
    },
  );

  it.each(KINDS)(
    "%s: добавление — характеристика проверяется, не указана — заметка",
    async (set, tool, args) => {
      const s = setup();
      const ref = await create(s, tool, args([line(BAG)]));
      const ADD = "write.document.add_document_line";
      const bad = await s.call(ADD, { entitySet: set, ref, line: line(SHOE, C_BOOT) });
      expect(bad.isError).toBe(true);
      const bare = await s.call(ADD, { entitySet: set, ref, line: line(SHOE) });
      expect(bare.notes).toContain("characteristicRef в строке не указан");
      const ok = await s.run(ADD, { entitySet: set, ref, line: line(SHOE, C42) });
      expect(ok.isError, ok.text.slice(0, 400)).toBe(false);
      expect((s.patches[0]!["Товары"] as Row[]).map((r) => r["Характеристика_Key"])).toEqual([
        undefined,
        C42,
      ]);
    },
  );

  it.each(KINDS)("%s: удаление строки убирает серии только её характеристики", async (set, tool, args) => {
    const s = setup();
    const ref = await create(
      s,
      tool,
      args([line(SHOE, C42, { seriesRef: SERIES }), line(SHOE, C43, { seriesRef: g("5", 2) })]),
    );
    const r = await s.run("write.document.remove_document_line", { entitySet: set, ref, lineNumber: 1 });
    expect(r.isError, r.text.slice(0, 400)).toBe(false);
    expect(s.patches[0]!["Серии"]).toMatchObject([{ Серия_Key: g("5", 2), Характеристика_Key: C43 }]);
  });

  it("1С сбросила характеристику при правке — verified=false", async () => {
    const s = setup("ut11", { dropOnSave: true });
    const ref = await create(s, SHIP, { ...base, lines: [line(BAG)] });
    const r = await s.call("write.document.update_document_lines", {
      entitySet: SALE,
      ref,
      lines: [line(SHOE, C42)],
      confirm: true,
    });
    expect(r.sc["verified"]).toBe(false);
    expect(r.text).toContain("Характеристика_Key");
  });

  it("серии без характеристики у строки с ней: одна строка товара — убираются, две — неоднозначно", () => {
    const row = (c: string) => ({ Номенклатура_Key: SHOE, Характеристика_Key: c });
    const old = [{ Номенклатура_Key: SHOE, Серия_Key: SERIES }];
    expect(seriesWithout(old, row(C42), [])).toEqual([]);
    expect(seriesWithout(old, row(C42), [row(C43)])).toBe("ambiguous");
    expect(seriesWithout([{ ...row(C43), Серия_Key: SERIES }], row(C42), [row(C43)])).toBeUndefined();
    expect(seriesWithout([{ ...row(C42), Серия_Key: SERIES }], row(C42), [row(C42)])).toBe("ambiguous");
  });
});

describe("реализация по заказу", () => {
  const ORDER = g("9", 5);
  const orderRow = (ref: string, c: string, code: number) => ({
    Номенклатура_Key: ref,
    Характеристика_Key: c,
    Количество: 5,
    КодСтроки: code,
  });
  const withOrder = (rows: Row[]) => {
    const s = setup();
    s.docs.set(ORDER, {
      Posted: true,
      DeletionMark: false,
      Партнер_Key: PARTNER,
      Контрагент_Key: CP,
      Организация_Key: ORG,
      Соглашение_Key: AGR,
      Статус: "КОтгрузке",
      Товары: rows,
    });
    return s;
  };

  it("не указана, строка товара в заказе одна — из заказа, в «Товары» и «Серии», с заметкой", async () => {
    const s = withOrder([orderRow(SHOE, C42, 7), orderRow(BAG, EMPTY, 8)]);
    const r = await s.call(SHIP, {
      ...base,
      orderRef: ORDER,
      lines: [line(SHOE, undefined, { seriesRef: SERIES }), line(BAG)],
    });
    expect(r.isError, r.text.slice(0, 400)).toBe(false);
    expect(r.payload.Товары[0]).toMatchObject({ Характеристика_Key: C42, КодСтроки: 7 });
    expect(r.payload.Серии[0]).toMatchObject({ Характеристика_Key: C42 });
    expect(r.payload.Товары[1]).not.toHaveProperty("Характеристика_Key");
    expect(r.notes).toContain("взята из заказа клиента");
    expect(r.notes).toContain("«42»");
    expect(r.notes).not.toContain("characteristicRef в строке не указан");
  });

  it("строк товара несколько: указанная сопоставляется со своей, неуказанная — отказ со списком", async () => {
    const s = withOrder([orderRow(SHOE, C42, 1), orderRow(SHOE, C43, 2)]);
    const r = await s.call(SHIP, { ...base, orderRef: ORDER, lines: [line(SHOE, C43)] });
    expect(r.isError, r.text.slice(0, 400)).toBe(false);
    expect(r.payload.Товары[0]).toMatchObject({ Характеристика_Key: C43, КодСтроки: 2 });
    const bare = await s.call(SHIP, { ...base, orderRef: ORDER, lines: [line(SHOE)] });
    expect(bare.isError).toBe(true);
    expect(bare.text).toContain(C42);
    expect(bare.text).toContain(C43);
    nothingWritten(s);
  });

  it("характеристика не та, что в заказе, — отказ, а не «нет в заказе»", () => {
    const order = {
      ref: ORDER,
      agreement: undefined,
      contract: undefined,
      settlement: undefined,
      deal: undefined,
      asInvoice: false,
      rows: [orderRow(SHOE, C42, 1)],
    };
    const row = { Номенклатура_Key: SHOE, Характеристика_Key: C43, Количество: 1 };
    expect(() => linkOrderRows([row], order)).toThrow(/как в заказе/);
    const given: SalesLine = { ...line(SHOE, C43), vatRate: "БезНДС" };
    const { lines, taken } = withOrderCharacteristics([given], order);
    expect(lines[0]).toBe(given);
    expect(taken.size).toBe(0);
  });
});

describe("сборка: комплект и комплектующие", () => {
  const ASM = "write.warehouse.create_assembly";
  const args = {
    organization: "ТЕСТ",
    warehouse: "Основной",
    kitRef: SHOE,
    quantity: 1,
    components: [{ nomenclatureRef: SHIRT, quantity: 2, characteristicRef: C_RED }],
  };
  it.each(["ut11", "ka26"] as const)("%s: характеристики — в шапке и строках", async (schema) => {
    const s = setup(schema);
    const r = await s.run(ASM, { ...args, kitCharacteristicRef: C42 });
    expect(r.isError, r.text.slice(0, 400)).toBe(false);
    expect(s.posts[0]!.body).toMatchObject({
      Номенклатура_Key: SHOE,
      Характеристика_Key: C42,
      Товары: [{ Номенклатура_Key: SHIRT, Характеристика_Key: C_RED }],
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("не указана — заметка; чужая у комплекта — отказ", async () => {
    const s = setup();
    const bare = await s.call(ASM, args);
    expect(bare.isError, bare.text.slice(0, 300)).toBe(false);
    expect(bare.notes).toContain("«Туфли»: «42»");
    expect(bare.payload).not.toHaveProperty("Характеристика_Key");
    const bad = await s.call(ASM, { ...args, kitCharacteristicRef: C_BOOT });
    expect(bad.isError).toBe(true);
    nothingWritten(s);
  });

  it.each(["bp30", "rtl30"] as const)("%s — отказ, а не тихая потеря", async (schema) => {
    const s = setup(schema);
    for (const extra of [
      { kitCharacteristicRef: C42, components: [{ nomenclatureRef: SHIRT, quantity: 1 }] },
      {},
    ]) {
      const r = await s.call(ASM, { ...args, ...extra });
      expect(r.isError).toBe(true);
      expect(r.text).toContain("characteristicRef");
    }
    nothingWritten(s);
  });
});

describe("сверка проведения: ключ с характеристикой", () => {
  const post = async (records: Record<string, Row[]>) => {
    const s = setup("ut11", { records });
    const ref = g("9", 7);
    s.docs.set(ref, {
      Posted: true,
      Date: "2026-12-23T00:00:00",
      ХозяйственнаяОперация: "РеализацияКлиенту",
      Статус: "Отгружено",
      СуммаДокумента: 0,
      Валюта_Key: RUB,
      Товары: [C42, C43].map((c, i) => ({
        Склад_Key: WH,
        Номенклатура_Key: SHOE,
        Характеристика_Key: c,
        Количество: i + 1,
      })),
      // Одна серия у двух характеристик.
      Серии: [C42, C43].map((c, i) => ({ Серия_Key: SERIES, Характеристика_Key: c, Количество: i + 1 })),
    });
    const { verifySalesMovements } = await import("../src/tools/trade-sales.js");
    return (await verifySalesMovements(s.fake.conn, SALE, ref, true))!;
  };
  const stock = (list: Array<[string, number]>) =>
    list.map(([c, n]) => ({
      RecordType: "Expense",
      Склад_Key: WH,
      Номенклатура_Key: SHOE,
      Характеристика_Key: c,
      ВНаличии: n,
    }));
  const [STOCK, REG] = ["AccumulationRegister_ТоварыНаСкладах", "AccumulationRegister_ДвиженияСерийТоваров"];

  it("совпало — и с характеристикой в регистре серий, и без неё", async () => {
    for (const series of [
      [C42, C43].map((c, i) => ({ Серия_Key: SERIES, Характеристика_Key: c, Количество: i + 1 })),
      [{ Серия_Key: SERIES, Количество: 3 }],
    ]) {
      const r = await post({
        [STOCK!]: stock([
          [C42, 1],
          [C43, 2],
        ]),
        [REG!]: series,
      });
      expect(r["movementsVerified"], JSON.stringify(r)).toBe(true);
    }
  });

  it("списана другая характеристика — расхождение, хотя по товару количество то же", async () => {
    const r = await post({ [STOCK!]: stock([[C42, 3]]), [REG!]: [{ Серия_Key: SERIES, Количество: 3 }] });
    expect(r["movementsVerified"]).toBe(false);
    expect(JSON.stringify(r)).toContain(C43);
  });
});

describe("цены по характеристикам", () => {
  const SET = "write.pricing.create_price_setting";
  const price = (characteristicRef: string, itemRef = SHOE) => ({ itemRef, price: 100, characteristicRef });
  const call = (s: S, mechanism: string, lines: Row[]) =>
    s.call(SET, { priceKind: "Закупочная", mechanism, date: "2026-12-23", lines });
  /** Регистры цен без записей: проверяется состав документа. */
  const prices = {
    data: (q: FakeQuery) => (q.base.startsWith("InformationRegister_ЦеныНоменклатуры") ? [] : undefined),
  };

  it("прежний механизм: характеристика номенклатуры; чужая — отказ", async () => {
    const s = setup("ut11", prices);
    const r = await call(s, "legacy", [price(C42)]);
    expect(r.isError, r.text.slice(0, 400)).toBe(false);
    expect(r.sc["prices"]).toMatchObject([{ characteristicRef: C42, characteristic: "42" }]);
    const bad = await call(s, "legacy", [price(C42, BOOT)]);
    expect(bad.isError).toBe(true);
    expect(bad.text).toContain("не принадлежит «Сапоги»");
    nothingWritten(s);
  });

  it("2.5: в строку — характеристика для ценообразования; пустая — отказ с причиной", async () => {
    const s = setup("ut11", prices);
    const done = await s.run(SET, {
      priceKind: "Закупочная",
      mechanism: "2.5",
      date: "2026-12-23",
      lines: [price(C42)],
    });
    expect(done.isError, done.text.slice(0, 400)).toBe(false);
    expect((s.posts[0]!.body["Товары2_5"] as Row[])[0]!["ХарактеристикаЦО_Key"]).toBe(PRICE_C);
    expect(done.sc["prices"]).toMatchObject([{ characteristicRef: C42 }]);
    const empty = await call(s, "2.5", [price(C43)]);
    expect(empty.isError).toBe(true);
    expect(empty.text).toContain("не заполнена характеристика для ценообразования");
    expect(empty.text).toContain("Ничего не записано.");
    expect(s.fake.violations).toEqual([]);
  });

  it("2.5: текущая цена ищется по характеристике для ценообразования; общая на две — повтор", async () => {
    const shared = CHARS.map((c) => ({ ...c, ХарактеристикаНоменклатурыДляЦенообразования_Key: PRICE_C }));
    const s = setup("ut11", {
      chars: shared,
      data: (q) =>
        q.base === "InformationRegister_ЦеныНоменклатуры25_RecordType"
          ? q.fn === "SliceLast"
            ? [
                {
                  Period: "2026-11-01T00:00:00",
                  Номенклатура_Key: SHOE,
                  ВидЦены_Key: g("e", 7),
                  ХарактеристикаЦО_Key: PRICE_C,
                  Цена: 80,
                },
              ]
            : []
          : undefined,
    });
    const r = await call(s, "2.5", [price(C42)]);
    expect(r.sc["prices"], r.text.slice(0, 400)).toMatchObject([{ current: 80, price: 100 }]);
    const twice = await call(s, "2.5", [price(C42), price(C43)]);
    expect(twice.isError).toBe(true);
    expect(twice.text).toContain("повторяется");
  });

  it.each([
    ["legacy", "Характеристика_Key", "InformationRegister_ЦеныНоменклатуры_RecordType", C42, "42"],
    [
      "2.5",
      "ХарактеристикаЦО_Key",
      "InformationRegister_ЦеныНоменклатуры25_RecordType",
      PRICE_C,
      "Размер 42",
    ],
  ])(
    "get_prices, %s: название характеристики рядом со ссылкой",
    async (mechanism, field, register, ref, name) => {
      const s = setup("ut11", {
        data: (q) =>
          q.base === register && q.fn === "SliceLast"
            ? [
                {
                  Period: "2026-11-01T00:00:00",
                  Номенклатура_Key: SHOE,
                  ВидЦены_Key: g("e", 7),
                  [field]: ref,
                  Цена: 80,
                },
              ]
            : q.base === "Catalog_ХарактеристикиНоменклатурыДляЦенообразования"
              ? [{ Ref_Key: PRICE_C, Description: "Размер 42" }]
              : undefined,
      });
      const r = await s.call("read.analytics.get_prices", { mechanism, items: [SHOE] });
      expect(r.isError, r.text.slice(0, 300)).toBe(false);
      expect(r.sc["items"]).toMatchObject([{ characteristicRef: ref, characteristic: name }]);
      expect(String(r.sc["note"] ?? "").includes("для ценообразования")).toBe(mechanism === "2.5");
      expect(s.fake.violations).toEqual([]);
    },
  );
});

describe("list_items withCharacteristics", () => {
  const LIST = "read.catalog.list_items";
  const data = {
    data: (q: FakeQuery) =>
      q.base === "Catalog_Номенклатура" && (q.params.get("$filter") ?? "").includes("IsFolder eq true")
        ? []
        : undefined,
  };
  const byName = (r: { sc: Row }) =>
    new Map((r.sc["items"] as Row[]).map((i) => [i["name"], i["characteristics"] as Row[] | undefined]));

  it.each(["ut11", "ka26"] as const)(
    "%s: свои и общие, помеченных нет, без учёта — поля нет",
    async (schema) => {
      const s = setup(schema, data);
      const r = await s.call(LIST, { withCharacteristics: true });
      expect(r.isError, r.text.slice(0, 300)).toBe(false);
      const items = byName(r);
      expect(items.get("Туфли")).toEqual([
        { name: "42", ref: C42 },
        { name: "43", ref: C43 },
      ]);
      expect(items.get("Майка")).toEqual([{ name: "Красный", ref: C_RED }]);
      expect(items.get("Носки")).toEqual([{ name: "Шерсть", ref: C_WOOL }]);
      expect(items.get("Сумка")).toBeUndefined();
      // Владельцы — одним запросом.
      expect(s.reads("Catalog_ХарактеристикиНоменклатуры")).toBe(1);
      expect(s.fake.violations).toEqual([]);
    },
  );

  it("предел 50 на позицию — characteristicsMore и пояснение; без параметра справочник не читается", async () => {
    const many = Array.from({ length: 60 }, (_, i) => char(g("8", i + 1), `р${i}`, SHOE, "Номенклатура"));
    const s = setup("ut11", { ...data, chars: many });
    const plain = await s.call(LIST, { query: "Туфли" });
    expect(byName(plain).get("Туфли")).toBeUndefined();
    expect(s.reads("Catalog_ХарактеристикиНоменклатуры")).toBe(0);
    const r = await s.call(LIST, { query: "Туфли", withCharacteristics: true });
    expect(byName(r).get("Туфли")).toHaveLength(50);
    expect(r.sc["items"]).toMatchObject([{ characteristicsMore: true }]);
    expect(r.sc["note"]).toContain("не все характеристики");
  });

  it("Розница: характеристики позиции и её категории, по флагу карточки", async () => {
    const CATEGORY = g("2", 1);
    const s = setup("rtl30", {
      data: (q) =>
        q.base === "Catalog_Номенклатура"
          ? (q.params.get("$filter") ?? "").includes("IsFolder eq true")
            ? []
            : pick(
                [SHOE, BAG].map((ref, i) => ({
                  Ref_Key: ref,
                  Description: `Т${i}`,
                  IsFolder: false,
                  DeletionMark: false,
                  ИспользоватьХарактеристики: ref === SHOE,
                  КатегорияНоменклатуры_Key: CATEGORY,
                })),
                q.params.get("$filter") ?? "",
              )
          : undefined,
      chars: [
        CHARS[0]!,
        {
          ...char(C_RED, "Красный", CATEGORY, "Номенклатура"),
          Owner_Type: "StandardODATA.Catalog_КатегорииНоменклатуры",
        },
      ],
    });
    const r = await s.call(LIST, { withCharacteristics: true });
    expect(r.isError, r.text.slice(0, 300)).toBe(false);
    expect(byName(r).get("Т0")).toHaveLength(2);
    expect(byName(r).get("Т1")).toBeUndefined();
    expect(s.fake.violations).toEqual([]);
  });

  it("Бухгалтерия: характеристик нет — отказ с причиной", async () => {
    const s = setup("bp30");
    const r = await s.call(LIST, { withCharacteristics: true });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("нет учёта по характеристикам");
  });
});

describe("Бухгалтерия и Розница: characteristicRef — явный отказ", () => {
  const l = line(SHOE, C42);
  const doc = { entitySet: SALE, ref: g("9", 9) };
  const goods = { counterpartyRef: CP, contractRef: g("e", 3), lines: [l] };
  const stock = { warehouse: "Synthetic", lines: [l] };
  const transfer = { fromWarehouse: "Synthetic", toWarehouse: "Synthetic", lines: [l] };
  const inventory = {
    lines: [{ nomenclatureRef: SHOE, characteristicRef: C42, factQuantity: 1, accountingQuantity: 1 }],
  };
  const TOOLS: Array<[string, Row]> = [
    ["write.sales.create_invoice", goods],
    [SHIP, goods],
    ["write.purchase.create_supplier_invoice", goods],
    ["write.warehouse.create_return_from_customer", goods],
    ["write.warehouse.create_return_to_supplier", goods],
    ["write.warehouse.create_transfer", transfer],
    ["write.warehouse.create_surplus", stock],
    ["write.warehouse.create_writeoff", stock],
    ["write.warehouse.create_inventory", { warehouse: "Synthetic", ...inventory }],
  ];
  it.each([
    ...TOOLS.map(([t, a]) => ["bp30", t, a] as const),
    ["bp30", "write.sales.create_act", goods] as const,
    ["bp30", "write.document.update_document_lines", { ...doc, lines: [l] }] as const,
    ["bp30", "write.document.add_document_line", { ...doc, line: l }] as const,
    [
      "bp30",
      "write.document.add_document_line",
      { ...doc, entitySet: "Document_ПеремещениеТоваров", line: l },
    ] as const,
    ...TOOLS.map(([t, a]) => ["rtl30", t, a] as const),
    ["rtl30", "write.sales.create_customer_order", goods] as const,
    ["rtl30", "write.purchase.create_supplier_order", goods] as const,
    [
      "rtl30",
      "write.document.add_document_line",
      { ...doc, entitySet: "Document_РасходнаяНакладная", line: l },
    ] as const,
  ])("%s %s", async (schema, tool, args) => {
    const s = setup(schema);
    s.docs.set(doc.ref, { ВидОперации: "ПродажаПокупателю", Товары: [], Запасы: [] });
    const r = await s.call(tool, args);
    expect(r.isError, r.text.slice(0, 300)).toBe(true);
    expect(r.text).toContain("characteristicRef");
    expect(r.text).toContain("Ничего не записано.");
    nothingWritten(s);
  });
});
