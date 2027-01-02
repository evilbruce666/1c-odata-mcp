import { mkdtempSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { SALES_DOCS, tradeSalesEditKind, tradeSalesSet, type SalesKind } from "../src/tools/trade-sales.js";
import { ODataError } from "../src/odata/errors.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Продажи и закупки Управления торговлей. Состав — как у документов, которые приняла и провела копия рабочей УТ 11.5
 * (21.11.2026): налогообложение НДС, график оплаты и склад в строке коннектор ставит сам (1С через OData их не
 * заполняет), серии — статус 2 и таблица «Серии» со складом. Проведение сверяется по складу, расчётам и сериям.
 */

const g = (p: string, n: number) => `${p.repeat(8)}-0000-0000-0000-${String(n).padStart(12, "0")}`;
const ORG = g("b", 1);
const WH = g("a", 1);
const CP = g("e", 1);
const PARTNER = g("e", 2);
const CONTRACT = g("e", 3);
const AGR = g("e", 4);
const AGR2 = g("e", 5);
const ITEM = g("c", 1);
const SVC = g("c", 2);
const SERIES = g("c", 3);
const NOVAT = g("d", 1);
const VAT20 = g("d", 2);
const RUB = g("a", 9);
const BASE_SALE = g("9", 1);
const BASE_PUR = g("9", 2);

const TABLES: Record<string, Record<string, unknown>[]> = {
  Catalog_Организации: [{ Ref_Key: ORG, Description: "ТЕСТ", Code: "1" }],
  Catalog_Склады: [{ Ref_Key: WH, Description: "Основной", Code: "1" }],
  Catalog_Контрагенты: [{ Ref_Key: CP, Description: "ZZ-TEST", Code: "1", Партнер_Key: PARTNER }],
  Catalog_СтавкиНДС: [
    { Ref_Key: NOVAT, Description: "Без НДС", Code: "1" },
    { Ref_Key: VAT20, Description: "20%", Code: "2" },
  ],
  Catalog_Валюты: [{ Ref_Key: RUB, Description: "RUB", Code: "643" }],
  Catalog_Номенклатура: [
    { Ref_Key: ITEM, Description: "ZZ-TEST товар", ТипНоменклатуры: "Товар" },
    { Ref_Key: SVC, Description: "ZZ-TEST услуга", ТипНоменклатуры: "Услуга" },
  ],
};

function pick(rows: Record<string, unknown>[], filter: string): Record<string, unknown>[] {
  const refs = [...filter.matchAll(/guid'([0-9a-f-]{36})'/gi)].map((m) => m[1]!.toLowerCase());
  if (refs.length) return rows.filter((r) => refs.includes(String(r["Ref_Key"]).toLowerCase()));
  const s = /(Code|Description) eq '((?:[^']|'')*)'/.exec(filter);
  if (s) return rows.filter((r) => String(r[s[1]!]) === s[2]!.replace(/''/g, "'"));
  return rows;
}

const SETS = [
  "Document_РеализацияТоваровУслуг",
  "Document_ПриобретениеТоваровУслуг",
  "Document_ВозвратТоваровОтКлиента",
  "Document_ВозвратТоваровПоставщику",
  "Document_СчетНаОплатуКлиенту",
  "Document_ЗаказКлиента",
  "Document_ЗаказПоставщику",
  "Document_СчетФактураВыданный",
  "Document_СчетФактураПолученный",
];
type Dir = "Receipt" | "Expense";
const DIRS: Record<string, { stock: Dir; party?: [string, Dir] }> = {
  Document_РеализацияТоваровУслуг: { stock: "Expense", party: ["РасчетыСКлиентами", "Receipt"] },
  Document_ПриобретениеТоваровУслуг: { stock: "Receipt", party: ["РасчетыСПоставщиками", "Expense"] },
  Document_ВозвратТоваровПоставщику: { stock: "Expense", party: ["РасчетыСПоставщиками", "Receipt"] },
  Document_ВозвратТоваровОтКлиента: { stock: "Receipt", party: ["РасчетыСКлиентами", "Expense"] },
};

/** Как проводит 1С: склад по строкам со складом, расчёты на сумму, серии по таблице «Серии». */
function movesOf(set: string, doc: Record<string, unknown>): Record<string, Record<string, unknown>[]> {
  const d = DIRS[set];
  if (!d) return {};
  const rows = (doc["Товары"] as Record<string, unknown>[]) ?? [];
  const out: Record<string, Record<string, unknown>[]> = {
    ТоварыНаСкладах: rows
      .filter((r) => r["Склад_Key"])
      .map((r) => ({
        RecordType: d.stock,
        Склад_Key: r["Склад_Key"],
        Номенклатура_Key: r["Номенклатура_Key"],
        ВНаличии: r["Количество"],
      })),
    ДвиженияСерийТоваров: ((doc["Серии"] as Record<string, unknown>[]) ?? []).map((s) => ({
      Серия_Key: s["Серия_Key"],
      Количество: s["Количество"],
    })),
  };
  const op = doc["ХозяйственнаяОперация"];
  if (d.party && op !== "ПриемНаКомиссию" && op !== "ВозвратТоваровКомитенту")
    out[d.party[0]] = [
      { RecordType: d.party[1], Сумма: 0, КОплате: doc["СуммаДокумента"] },
      { RecordType: d.party[1], Сумма: doc["СуммаДокумента"] },
    ];
  return out;
}

function setup(
  o: {
    schema?: FakeSchema;
    agreements?: Record<string, unknown>[];
    lastVat?: string | null;
    /** Налогообложение последнего проведённого документа — по набору (нет набора — нет документов). */
    lastVatBySet?: Record<string, string>;
    spoil?: (reg: string, rows: Record<string, unknown>[]) => Record<string, unknown>[];
    basePosted?: boolean;
    /** Флаги ордерной схемы основного склада. */
    orderScheme?: Record<string, unknown>;
  } = {},
) {
  const posts: { set: string; body: Record<string, unknown> }[] = [];
  const patches: Record<string, unknown>[] = [];
  const docs = new Map<
    string,
    {
      set: string;
      body: Record<string, unknown>;
      posted: boolean;
      moves: Record<string, Record<string, unknown>[]>;
      v: number;
    }
  >();
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_REQUIRE_PREVIEW: "false",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-ts-")),
    },
    {
      schema: o.schema ?? "ut11",
      data: (q: FakeQuery) => {
        if (q.fn) return undefined;
        if (q.base === "Catalog_ДоговорыКонтрагентов")
          return [{ Ref_Key: CONTRACT, Контрагент_Key: CP, Партнер_Key: PARTNER, Организация_Key: ORG }];
        if (q.base === "Catalog_СоглашенияСКлиентами" || q.base === "Catalog_СоглашенияСПоставщиками")
          return (
            o.agreements ?? [
              { Ref_Key: AGR, Description: "Основное", Организация_Key: ORG, Статус: "Действует" },
            ]
          );
        const f = q.params.get("$filter") ?? "";
        if (o.lastVatBySet && SETS.includes(q.base) && f.includes("Posted eq true"))
          return o.lastVatBySet[q.base]
            ? [
                {
                  Number: "0ТУТ-000200",
                  Date: "2026-11-21T09:00:00",
                  НалогообложениеНДС: o.lastVatBySet[q.base],
                },
              ]
            : [];
        if (SETS.includes(q.base) && f.includes("Posted eq true"))
          return o.lastVat === null
            ? []
            : [
                {
                  Number: "0ТУТ-000156",
                  Date: "2026-11-20T09:00:00",
                  НалогообложениеНДС: o.lastVat ?? "ПродажаНеОблагаетсяНДС",
                },
              ];
        if (q.base === "Catalog_Склады" && o.orderScheme)
          return pick(
            TABLES["Catalog_Склады"]!.map((w) => ({ ...w, ...o.orderScheme })),
            f,
          );
        const rows = TABLES[q.base];
        return rows ? pick(rows, f) : undefined;
      },
    },
  );
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = typeof input === "string" ? input : input instanceof URL ? input.href : input.url;
    const path = decodeURIComponent(url.replace(/^https?:\/\/[^/]+\/[^?]*?standard\.odata\//, ""));
    const method = (init?.method ?? "GET").toUpperCase();
    const json = (status: number, body: unknown) =>
      new Response(JSON.stringify(body), { status, headers: { "Content-Type": "application/json" } });
    const set = /^[^(?/]+/.exec(path)?.[0] ?? "";
    const ref = /\(guid'([0-9a-f-]{36})'\)/i.exec(path)?.[1]?.toLowerCase();
    if (SETS.includes(set)) {
      if (method === "POST" && !ref) {
        const res = await inner(input, init);
        if (!res.ok) return res;
        const body = JSON.parse(String(init?.body)) as Record<string, unknown>;
        posts.push({ set, body });
        docs.set(String(body["Ref_Key"]).toLowerCase(), { set, body, posted: false, moves: {}, v: 1 });
        return json(201, { ...body, Number: "0000-000001", DataVersion: "v1" });
      }
      // Основания: проведённые реализация и приобретение.
      if (method === "GET" && (ref === BASE_SALE || ref === BASE_PUR))
        return json(200, {
          Ref_Key: ref,
          Posted: o.basePosted ?? true,
          Организация_Key: ORG,
          Контрагент_Key: CP,
          Партнер_Key: PARTNER,
          Договор_Key: CONTRACT,
          Валюта_Key: RUB,
        });
      const d = ref ? docs.get(ref) : undefined;
      if (d && /\/(Post|Unpost)\?/.test(path)) {
        d.posted = path.includes("/Post?");
        d.moves = d.posted
          ? Object.fromEntries(
              Object.entries(movesOf(d.set, d.body)).map(([r, rows]) => [
                r,
                o.spoil ? o.spoil(r, rows) : rows,
              ]),
            )
          : {};
        d.v++;
        return json(200, {});
      }
      if (d && method === "GET")
        return json(200, { ...d.body, Ref_Key: ref, Posted: d.posted, DataVersion: `v${d.v}` });
      if (d && method === "PATCH") {
        const patch = JSON.parse(String(init?.body)) as Record<string, unknown>;
        patches.push(patch);
        Object.assign(d.body, patch);
        return json(200, { ...d.body, Ref_Key: ref });
      }
    }
    const reg = /^AccumulationRegister_([^(]+)\(Recorder='([0-9a-f-]{36})'/i.exec(path);
    if (reg) {
      const rows = (docs.get(reg[2]!.toLowerCase())?.moves[reg[1]!] ?? []).map((r) => ({
        ...r,
        Active: true,
      }));
      if (!rows.length)
        return json(404, {
          "odata.error": { code: "9", message: { lang: "ru", value: "Экземпляр сущности не найден" } },
        });
      return json(200, { RecordSet: rows });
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
      structuredContent: Record<string, unknown>;
      content: { text: string }[];
    };
    return { ...r, sc: r.structuredContent ?? {}, text: r.content.map((c) => c.text).join("") };
  };
  const create = async (name: string, args: Record<string, unknown>) => {
    const p = await call(name, args);
    expect(p.isError, p.text.slice(0, 400)).toBeFalsy();
    const d = await call(name, { ...args, confirm: true, operationId: p.sc["operationId"] });
    expect(d.isError, d.text.slice(0, 400)).toBeFalsy();
    return { preview: p, ref: String(posts.at(-1)!.body["Ref_Key"]) };
  };
  const post = async (entitySet: string, ref: string, p = true) => {
    await call("write.document.post_document", { entitySet, ref, post: p });
    return call("write.document.post_document", { entitySet, ref, post: p, confirm: true });
  };
  return { call, create, post, posts, patches, docs, fake };
}

const SHIP = "write.sales.create_shipment";
const PUR = "write.purchase.create_purchase";
const line = (q = 2, price = 50, extra: Record<string, unknown> = {}) => ({
  nomenclatureRef: ITEM,
  quantity: q,
  price,
  ...extra,
});
const base = { organization: "ТЕСТ", counterpartyRef: CP, warehouse: "Основной" };
const payloadOf = (r: { sc: Record<string, unknown> }) => r.sc["payload"] as Record<string, unknown>;

describe("приобретение УТ: номер ГТД в строке (живая utm, 17.12.2026)", () => {
  it("customsDeclaration — НомерГТД_Key строки; страна и чужая характеристика — отказ без записи", async () => {
    const s = setup();
    const r = await s.call(PUR, {
      ...base,
      contractRef: CONTRACT,
      lines: [line(1, 10, { customsDeclaration: "10702070/171226/0000001/001" })],
    });
    expect(r.isError, r.text).toBeFalsy();
    const row = (payloadOf(r)["Товары"] as Array<Record<string, unknown>>)[0]!;
    expect(row["НомерГТД_Key"]).toMatch(/^[0-9a-f-]{36}$/);
    const plain = await s.call(PUR, { ...base, contractRef: CONTRACT, lines: [line()] });
    expect((payloadOf(plain)["Товары"] as Array<Record<string, unknown>>)[0]).not.toHaveProperty(
      "НомерГТД_Key",
    );
    for (const extra of [{ country: "156" }, { characteristicRef: ITEM }]) {
      const bad = await s.call(PUR, { ...base, contractRef: CONTRACT, lines: [line(1, 10, extra)] });
      expect(bad.isError).toBe(true);
      expect(bad.text).toContain(Object.keys(extra)[0]!);
    }
    expect(s.posts).toEqual([]);
    expect(s.fake.violations).toEqual([]);
  });
});

describe("продажи и закупки УТ: состав", () => {
  it("реализация: партнёр, единственное соглашение, налогообложение из последней реализации, график оплаты, склад в строке", async () => {
    const s = setup();
    const r = await s.call(SHIP, { ...base, contractRef: CONTRACT, lines: [line()], date: "2026-11-21" });
    expect(r.isError, r.text).toBeFalsy();
    expect(payloadOf(r)).toMatchObject({
      ХозяйственнаяОперация: "РеализацияКлиенту",
      Партнер_Key: PARTNER,
      Контрагент_Key: CP,
      Договор_Key: CONTRACT,
      Соглашение_Key: AGR,
      НалогообложениеНДС: "ПродажаНеОблагаетсяНДС",
      ЦенаВключаетНДС: true,
      Статус: "Отгружено",
      Склад_Key: WH,
      СуммаДокумента: 100,
      Товары: [
        {
          Номенклатура_Key: ITEM,
          Количество: 2,
          КоличествоУпаковок: 2,
          Цена: 50,
          Сумма: 100,
          СуммаСНДС: 100,
          СтавкаНДС_Key: NOVAT,
          Склад_Key: WH,
        },
      ],
      ЭтапыГрафикаОплаты: [
        {
          ВариантОплаты: "КредитПослеОтгрузки",
          ДатаПлатежа: "2026-11-21T00:00:00",
          ПроцентПлатежа: 100,
          СуммаПлатежа: 100,
        },
      ],
    });
    const notes = JSON.stringify(r.sc["notes"]);
    expect(notes).toContain("единственное у партнёра");
    expect(notes).toContain("№ 0ТУТ-000156");
    expect(s.fake.violations).toEqual([]);
  });

  it("НДС: цена с НДС — сумма с НДС и НДС из неё; без — НДС сверху; серия — статус 2 и таблица со складом", async () => {
    const s = setup({ lastVat: "ПродажаОблагаетсяНДС" });
    const incl = await s.call(SHIP, {
      ...base,
      lines: [line(1, 120, { vatRate: "НДС20", seriesRef: SERIES })],
    });
    expect(payloadOf(incl)["Товары"]).toMatchObject([
      { Сумма: 120, СуммаНДС: 20, СуммаСНДС: 120, СтавкаНДС_Key: VAT20, СтатусУказанияСерий: 2 },
    ]);
    expect(payloadOf(incl)["Серии"]).toEqual([
      { LineNumber: 1, Номенклатура_Key: ITEM, Серия_Key: SERIES, Количество: 1, Склад_Key: WH },
    ]);
    const excl = await s.call(SHIP, {
      ...base,
      sumIncludesVat: false,
      lines: [line(1, 100, { vatRate: "НДС20" })],
    });
    expect(payloadOf(excl)).toMatchObject({
      ЦенаВключаетНДС: false,
      СуммаДокумента: 120,
      Товары: [{ Сумма: 100, СуммаНДС: 20, СуммаСНДС: 120 }],
    });
    const warn = await s.call(SHIP, { ...base, lines: [line()] });
    expect(JSON.stringify(warn.sc["notes"])).toContain("ставка «Без НДС»");
    // Не облагается — предупреждения нет («НеОблагается» не путается с «Облагается»).
    const ok = await setup().call(SHIP, { ...base, lines: [line()] });
    expect(JSON.stringify(ok.sc["notes"])).not.toContain("ставка «Без НДС»");
  });

  it("акт в УТ — реализация с услугой: без склада, с содержанием, с заметкой", async () => {
    const s = setup();
    const r = await s.call("write.sales.create_act", {
      organization: "ТЕСТ",
      counterpartyRef: CP,
      lines: [{ nomenclatureRef: SVC, quantity: 1, price: 50, content: "Услуга ZZ" }],
    });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.sc["willCreate"]).toBe("Document_РеализацияТоваровУслуг");
    const p = payloadOf(r);
    expect(p).not.toHaveProperty("Склад_Key");
    expect(p["Товары"]).toEqual([
      expect.objectContaining({ Номенклатура_Key: SVC, Содержание: "Услуга ZZ", Сумма: 50 }),
    ]);
    expect(JSON.stringify(p["Товары"])).not.toContain("Склад_Key");
    expect(JSON.stringify(r.sc["notes"])).toContain("продаются реализацией");
  });

  it("приобретение: закупка по умолчанию, приём на комиссию — operationKind; налогообложение 1С заполняет сама", async () => {
    const s = setup();
    const r = await s.call(PUR, { ...base, lines: [line()] });
    expect(payloadOf(r)).toMatchObject({ ХозяйственнаяОперация: "ЗакупкаУПоставщика", Склад_Key: WH });
    expect(payloadOf(r)).not.toHaveProperty("НалогообложениеНДС");
    expect(payloadOf(r)).not.toHaveProperty("Соглашение_Key");
    const c = await s.call(PUR, {
      ...base,
      operationKind: "ПриемНаКомиссию",
      agreementRef: AGR,
      lines: [line()],
    });
    expect(payloadOf(c)).toMatchObject({ ХозяйственнаяОперация: "ПриемНаКомиссию", Соглашение_Key: AGR });
  });

  it("возвраты: поставщику — по приобретению в шапке и строках; от клиента — по реализации в строках", async () => {
    const s = setup();
    const a = await s.call("write.warehouse.create_return_to_supplier", {
      ...base,
      basisRef: BASE_PUR,
      lines: [line(1)],
    });
    expect(payloadOf(a)).toMatchObject({
      ДокументПоступления_Key: BASE_PUR,
      Товары: [{ ДокументПоступления_Key: BASE_PUR, Склад_Key: WH }],
    });
    const b = await s.call("write.warehouse.create_return_from_customer", {
      ...base,
      basisRef: BASE_SALE,
      lines: [line(1)],
    });
    expect(payloadOf(b)).toMatchObject({
      ХозяйственнаяОперация: "ВозвратТоваровОтКлиента",
      Соглашение_Key: AGR,
      Товары: [
        {
          ДокументРеализации: BASE_SALE,
          ДокументРеализации_Type: "StandardODATA.Document_РеализацияТоваровУслуг",
        },
      ],
    });
    const k = await s.call("write.warehouse.create_return_to_supplier", {
      ...base,
      operationKind: "ВозвратТоваровКомитенту",
      basisRef: BASE_PUR,
      lines: [line(1)],
    });
    expect(payloadOf(k)).toMatchObject({ ХозяйственнаяОперация: "ВозвратТоваровКомитенту" });
    expect(s.fake.violations).toEqual([]);
  });

  it("счёт клиенту — сумма и график оплаты без строк; заказы — статусы по умолчанию и явные", async () => {
    const s = setup();
    const inv = await s.call("write.sales.create_invoice", {
      organization: "ТЕСТ",
      counterpartyRef: CP,
      lines: [line(2, 50, { vatRate: "БезНДС" })],
      paymentDueDate: "2026-11-30",
      basisRef: BASE_SALE,
    });
    expect(payloadOf(inv)).toMatchObject({
      СуммаДокумента: 100,
      ДокументОснование: BASE_SALE,
      ЭтапыГрафикаОплаты: [{ ДатаПлатежа: "2026-11-30T00:00:00", ПроцентПлатежа: 100, СуммаПлатежа: 100 }],
    });
    expect(payloadOf(inv)).not.toHaveProperty("Товары");
    expect(inv.text).not.toContain("unit не записан");
    const measured = await s.call("write.sales.create_invoice", {
      organization: "ТЕСТ",
      counterpartyRef: CP,
      lines: [line(2, 50, { vatRate: "БезНДС", unit: "м" })],
      paymentDueDate: "2026-11-30",
      basisRef: BASE_SALE,
    });
    expect(measured.text).toContain("unit не записан");
    const co = await s.call("write.sales.create_customer_order", { ...base, lines: [line()] });
    expect(payloadOf(co)).toMatchObject({
      Статус: "КОбеспечению",
      ХозяйственнаяОперация: "РеализацияКлиенту",
      Соглашение_Key: AGR,
    });
    const so = await s.call("write.purchase.create_supplier_order", {
      ...base,
      lines: [line()],
      status: "Согласован",
    });
    expect(payloadOf(so)).toMatchObject({
      Статус: "Согласован",
      ХозяйственнаяОперация: "ЗакупкаУПоставщика",
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("ревью 16.12.2026: дата со временем и поясом и ссылка в кавычках — как до проверки формата", async () => {
    const s = setup();
    const inv = await s.call("write.sales.create_invoice", {
      organization: "ТЕСТ",
      counterpartyRef: CP,
      lines: [line(2, 50, { vatRate: "БезНДС" })],
      paymentDueDate: "2026-11-30T00:00:00Z",
      basisRef: `'${BASE_SALE}'`,
    });
    expect(inv.isError, inv.text).toBeFalsy();
    expect(payloadOf(inv)).toMatchObject({
      ДокументОснование: BASE_SALE,
      ЭтапыГрафикаОплаты: [{ ДатаПлатежа: "2026-11-30T00:00:00" }],
    });
    const rec = await s.call("write.purchase.create_received_invoice", {
      baseDocumentRef: BASE_PUR,
      incomingNumber: "77",
      incomingDate: "2026-11-20 10:30:00",
    });
    expect(rec.isError, rec.text).toBeFalsy();
    expect(payloadOf(rec)).toMatchObject({ ДатаСоставления: "2026-11-20T00:00:00" });
  });

  it("счета-фактуры — на основании проведённого документа: контрагент и договор из основания; полученный — номер и дата обязательны", async () => {
    const s = setup();
    const iss = await s.call("write.sales.create_issued_invoice", { baseDocumentRef: BASE_SALE });
    expect(payloadOf(iss)).toMatchObject({
      Организация_Key: ORG,
      Контрагент: CP,
      Контрагент_Type: "StandardODATA.Catalog_Контрагенты",
      ДокументОснование: BASE_SALE,
      КодВидаОперации: "01",
      ДокументыОснования: [{ ДокументОснование: BASE_SALE }],
      Договор: CONTRACT,
    });
    const noNum = await s.call("write.purchase.create_received_invoice", { baseDocumentRef: BASE_PUR });
    expect(noNum.text).toContain("incomingNumber");
    const rec = await s.call("write.purchase.create_received_invoice", {
      baseDocumentRef: BASE_PUR,
      incomingNumber: "77",
      incomingDate: "2026-11-20",
    });
    expect(payloadOf(rec)).toMatchObject({
      Number: "77",
      ДатаСоставления: "2026-11-20T00:00:00",
      ДокументыОснования: [
        {
          ДокументОснование: BASE_PUR,
          ДокументОснование_Type: "StandardODATA.Document_ПриобретениеТоваровУслуг",
        },
      ],
    });
    const unposted = setup({ basePosted: false });
    const r = await unposted.call("write.sales.create_issued_invoice", { baseDocumentRef: BASE_SALE });
    expect(r.text).toContain("не проведён");
  });
});

describe("продажи и закупки УТ: налогообложение по умолчанию", () => {
  it("заказов клиента у организации ещё нет — налогообложение из последней реализации, с заметкой", async () => {
    const s = setup({ lastVatBySet: { Document_РеализацияТоваровУслуг: "ПродажаОблагаетсяНДС" } });
    const r = await s.call("write.sales.create_customer_order", {
      ...base,
      lines: [line(1, 120, { vatRate: "НДС20" })],
    });
    expect(r.isError, r.text).toBeFalsy();
    expect(payloadOf(r)["НалогообложениеНДС"]).toBe("ПродажаОблагаетсяНДС");
    expect(JSON.stringify(r.sc["notes"])).toContain("№ 0ТУТ-000200");
  });
});

describe("продажи и закупки УТ: отказы без записи", () => {
  it.each([
    [
      SHIP,
      { ...base, lines: [line()] },
      {
        agreements: [
          { Ref_Key: AGR, Description: "А", Организация_Key: ORG },
          { Ref_Key: AGR2, Description: "Б", Организация_Key: ORG },
        ],
      },
      "несколько",
    ],
    [SHIP, { ...base, lines: [line()] }, { agreements: [] }, "нет действующих"],
    [SHIP, { ...base, lines: [line()] }, { lastVat: null }, "vatTaxation"],
    [
      "write.warehouse.create_return_from_customer",
      { ...base, operationKind: "ВозвратОтРозничногоПокупателя", basisRef: BASE_SALE, lines: [line()] },
      {},
      "розница",
    ],
    [
      "write.sales.create_customer_order",
      { ...base, operationKind: "ПоставкаПодПринципала", lines: [line()] },
      {},
      "принципала",
    ],
    ["write.warehouse.create_return_to_supplier", { ...base, lines: [line()] }, {}, "basisRef"],
    [
      "write.sales.create_services_act",
      { counterpartyRef: CP, nomenclatureGroupRef: g("9", 9), lines: [line()] },
      {},
      "create_act",
    ],
    [
      "write.purchase.create_supplier_invoice",
      { counterpartyRef: CP, lines: [line()] },
      {},
      "create_payment_request",
    ],
    [SHIP, { ...base, lines: [line(1, 10, { vatRate: "НДС18" })] }, {}, "vatRate"],
  ] as const)("%s %o → «%s»", async (tool, args, o, text) => {
    const s = setup(o as Parameters<typeof setup>[0]);
    const r = await s.call(tool, args as Record<string, unknown>);
    expect(r.isError, r.text).toBe(true);
    expect(r.text).toContain(text);
    expect(s.posts).toEqual([]);
  });
});

describe("продажи и закупки УТ: проведение со сверкой", () => {
  it.each([
    [
      SHIP,
      "Document_РеализацияТоваровУслуг",
      { ...base, lines: [line(2, 50, { seriesRef: SERIES }), line(1, 10)] },
    ],
    [PUR, "Document_ПриобретениеТоваровУслуг", { ...base, lines: [line()] }],
    [
      PUR,
      "Document_ПриобретениеТоваровУслуг",
      { ...base, operationKind: "ПриемНаКомиссию", lines: [line()] },
    ],
    [
      "write.warehouse.create_return_to_supplier",
      "Document_ВозвратТоваровПоставщику",
      { ...base, basisRef: BASE_PUR, lines: [line(1)] },
    ],
    [
      "write.warehouse.create_return_from_customer",
      "Document_ВозвратТоваровОтКлиента",
      { ...base, basisRef: BASE_SALE, lines: [line(1)] },
    ],
  ] as const)("%s / %s: склад, расчёты, серии совпали; отмена — пусто", async (tool, set, args) => {
    const s = setup();
    const { ref } = await s.create(tool, args);
    const p = await s.post(set, ref);
    expect(p.isError, p.text).toBeFalsy();
    expect(p.sc).toMatchObject({ done: true, verified: true, movementsVerified: true });
    const u = await s.post(set, ref, false);
    expect(u.sc).toMatchObject({ verified: true, movementsVerified: true });
  });

  it("другое количество на складе, другая сумма расчётов, нет движения серии — verified=false", async () => {
    const cases: Array<[Parameters<typeof setup>[0], string]> = [
      [
        { spoil: (r, rows) => (r === "ТоварыНаСкладах" ? rows.map((x) => ({ ...x, ВНаличии: 1 })) : rows) },
        "склад",
      ],
      [
        {
          spoil: (r, rows) =>
            r === "РасчетыСКлиентами" ? rows.map((x) => ({ ...x, Сумма: Number(x["Сумма"]) ? 1 : 0 })) : rows,
        },
        "РасчетыСКлиентами",
      ],
      [{ spoil: (r, rows) => (r === "ДвиженияСерийТоваров" ? [] : rows) }, "серия"],
    ];
    for (const [o, text] of cases) {
      const s = setup(o);
      const { ref } = await s.create(SHIP, { ...base, lines: [line(2, 50, { seriesRef: SERIES })] });
      const p = await s.post("Document_РеализацияТоваровУслуг", ref);
      expect(p.sc).toMatchObject({ verified: false, movementsVerified: false });
      expect(JSON.stringify(p.sc["movements"])).toContain(text);
    }
  });

  it("ордерный склад: склад и серии не сверяются (их меняют ордера), расчёты сверяются; схема с более поздней даты — сверка", async () => {
    // Как при ордерной схеме: документ «в наличии» не меняет и серий не двигает.
    const spoil = (r: string, rows: Record<string, unknown>[]) =>
      r === "ТоварыНаСкладах" || r === "ДвиженияСерийТоваров" ? [] : rows;
    const flagOut = {
      ИспользоватьОрдернуюСхемуПриОтгрузке: true,
      ДатаНачалаОрдернойСхемыПриОтгрузке: "2026-01-01T00:00:00",
    };
    const s = setup({ spoil, orderScheme: flagOut });
    const { ref } = await s.create(SHIP, {
      ...base,
      date: "2026-11-21",
      lines: [line(2, 50, { seriesRef: SERIES })],
    });
    const p = await s.post("Document_РеализацияТоваровУслуг", ref);
    expect(p.sc).toMatchObject({ done: true, verified: true, movementsVerified: true });
    expect(String(p.sc["movementsNote"])).toContain("ордерной схемой («Основной»)");
    // Расчёты по-прежнему сверяются: порча суммы видна и на ордерном складе.
    const bad = setup({
      orderScheme: flagOut,
      spoil: (r, rows) =>
        r === "РасчетыСКлиентами" ? rows.map((x) => ({ ...x, Сумма: 1 })) : spoil(r, rows),
    });
    const b = await bad.create(SHIP, { ...base, date: "2026-11-21", lines: [line()] });
    expect((await bad.post("Document_РеализацияТоваровУслуг", b.ref)).sc).toMatchObject({ verified: false });
    // Приобретение смотрит флаг поступления, а не отгрузки: отгрузочная схема его не выключает.
    const pur = setup({ spoil, orderScheme: flagOut });
    const c = await pur.create(PUR, { ...base, date: "2026-11-21", contractRef: CONTRACT, lines: [line()] });
    expect((await pur.post("Document_ПриобретениеТоваровУслуг", c.ref)).sc).toMatchObject({
      verified: false,
    });
    // Приём на комиссию на ордерном складе: расчётов с поставщиком нет, склад не сверяется — признака сверки нет.
    const flagIn = { ИспользоватьОрдернуюСхемуПриПоступлении: true };
    const com = setup({ spoil, orderScheme: flagIn });
    const e = await com.create(PUR, {
      ...base,
      contractRef: CONTRACT,
      operationKind: "ПриемНаКомиссию",
      lines: [line()],
    });
    const ep = await com.post("Document_ПриобретениеТоваровУслуг", e.ref);
    expect(ep.sc).toMatchObject({ done: true, verified: true });
    expect(ep.sc).not.toHaveProperty("movementsVerified");
    expect(String(ep.sc["movementsNote"])).toContain("Сверять было нечего");
    // Схема с 01.12 — на дату документа её нет: сверка идёт и видит пустой склад.
    const later = setup({
      spoil,
      orderScheme: { ...flagOut, ДатаНачалаОрдернойСхемыПриОтгрузке: "2026-12-01T00:00:00" },
    });
    const d = await later.create(SHIP, { ...base, date: "2026-11-21", lines: [line()] });
    expect((await later.post("Document_РеализацияТоваровУслуг", d.ref)).sc).toMatchObject({
      verified: false,
    });
  });

  it("ревью выпуска 5: услуга со складом в строке, расчёты в у.е., статус не «Отгружено», нечего сверять", async () => {
    // Услуга в реализации товаров: склад в строке есть, движения по складу 1С не делает — расхождения нет.
    const svc = setup({
      spoil: (r, rows) =>
        r === "ТоварыНаСкладах" ? rows.filter((x) => x["Номенклатура_Key"] !== SVC) : rows,
    });
    const a = await svc.create(SHIP, {
      ...base,
      lines: [line(), { nomenclatureRef: SVC, quantity: 1, price: 30 }],
    });
    expect((await svc.post("Document_РеализацияТоваровУслуг", a.ref)).sc).toMatchObject({
      verified: true,
      movementsVerified: true,
    });
    // Расчёты в валюте договора: сумма в регистре другая — не сверяется, заметка; склад сверен.
    const USD = g("a", 8);
    const fx = setup({
      spoil: (r, rows) =>
        r === "РасчетыСКлиентами"
          ? rows.map((x) => ({ ...x, Сумма: Number(x["Сумма"]) ? 1.25 : 0, Валюта_Key: USD }))
          : rows,
    });
    const b = await fx.create(SHIP, { ...base, lines: [line()] });
    fx.docs.get(b.ref)!.body["Валюта_Key"] = RUB;
    const pb = await fx.post("Document_РеализацияТоваровУслуг", b.ref);
    expect(pb.sc).toMatchObject({ verified: true, movementsVerified: true });
    expect(String(pb.sc["movementsNote"])).toContain("в валюте договора");
    // В той же валюте порча суммы видна, как раньше.
    const same = setup({
      spoil: (r, rows) =>
        r === "РасчетыСКлиентами" ? rows.map((x) => ({ ...x, Сумма: 1, Валюта_Key: RUB })) : rows,
    });
    const c = await same.create(SHIP, { ...base, lines: [line()] });
    same.docs.get(c.ref)!.body["Валюта_Key"] = RUB;
    expect((await same.post("Document_РеализацияТоваровУслуг", c.ref)).sc).toMatchObject({ verified: false });
    // Статус реализации сменили: движения не известны — без сверки и без признака «сверено».
    const st = setup({ spoil: () => [] });
    const d = await st.create(SHIP, { ...base, lines: [line()] });
    st.docs.get(d.ref)!.body["Статус"] = "ВПути";
    const pd = await st.post("Document_РеализацияТоваровУслуг", d.ref);
    expect(pd.sc).toMatchObject({ done: true, verified: true });
    expect(pd.sc).not.toHaveProperty("movementsVerified");
    expect(String(pd.sc["movementsNote"])).toContain("«ВПути»");
    // Приём на комиссию без складов в строках и без движений: сверять нечего — признака нет.
    const nothing = setup({ spoil: () => [] });
    const e = await nothing.create(PUR, {
      ...base,
      contractRef: CONTRACT,
      operationKind: "ПриемНаКомиссию",
      lines: [line()],
    });
    for (const r of nothing.docs.get(e.ref)!.body["Товары"] as Record<string, unknown>[])
      delete r["Склад_Key"];
    const pe = await nothing.post("Document_ПриобретениеТоваровУслуг", e.ref);
    expect(pe.sc).not.toHaveProperty("movementsVerified");
    expect(String(pe.sc["movementsNote"])).toContain("Сверять было нечего");
  });

  it("заказ, счёт и счёт-фактура — только состояние документа, с пояснением", async () => {
    const s = setup();
    const { ref } = await s.create("write.sales.create_customer_order", { ...base, lines: [line()] });
    const p = await s.post("Document_ЗаказКлиента", ref);
    expect(p.sc).toMatchObject({ done: true, verified: true });
    expect(String(p.sc["movementsNote"])).toContain("состояние документа");
  });
});

describe("продажи и закупки УТ: строки, копия, поля", () => {
  const SET = "Document_РеализацияТоваровУслуг";
  const twice = async (s: ReturnType<typeof setup>, name: string, args: Record<string, unknown>) => {
    const p = await s.call(name, args);
    if (p.isError) return p;
    return s.call(name, {
      ...args,
      confirm: true,
      ...(p.sc["operationId"] ? { operationId: p.sc["operationId"] } : {}),
    });
  };
  const made = async (s: ReturnType<typeof setup>, lines = [line(2, 50)]) => {
    const { ref } = await s.create(SHIP, { ...base, lines });
    for (const r of s.docs.get(ref)!.body["Товары"] as Record<string, unknown>[])
      r["ОбъектРасчетов_Key"] = g("8", 1);
    return ref;
  };

  it("ревью выпуска 5: копейки «половина вверх», скидка в копии пропорционально, склады только в строках — отказ", async () => {
    // 0.57 с НДС 20%: 0.095 → 0.10 (двоичная дробь давала 0.09).
    const s = setup();
    const r = await s.call(SHIP, { ...base, lines: [line(1, 0.57, { vatRate: "НДС20" })] });
    expect(payloadOf(r)["Товары"]).toMatchObject([{ Сумма: 0.57, СуммаНДС: 0.1 }]);
    // Копия: скидка суммой масштабируется вместе с суммой.
    const ref = await made(s, [line(2, 100)]);
    Object.assign((s.docs.get(ref)!.body["Товары"] as Record<string, unknown>[])[0]!, {
      Сумма: 180,
      СуммаСНДС: 180,
      СуммаРучнойСкидки: 20,
      ПроцентРучнойСкидки: 10,
    });
    await s.create("write.document.copy_document", {
      entitySet: SET,
      ref,
      lines: [{ lineNumber: 1, fields: { Количество: 4 } }],
    });
    expect(s.posts.at(-1)!.body["Товары"]).toEqual([
      expect.objectContaining({ Количество: 4, Сумма: 360, СуммаРучнойСкидки: 40, ПроцентРучнойСкидки: 10 }),
    ]);
    // Склада в шапке нет, а у строк есть свой: склад новой строки не угадать — отказ без записи.
    const multi = await made(s);
    s.docs.get(multi)!.body["Склад_Key"] = "00000000-0000-0000-0000-000000000000";
    const patches = s.patches.length;
    const add = await s.call("write.document.add_document_line", {
      entitySet: SET,
      ref: multi,
      line: line(1, 5),
    });
    expect(add.isError).toBe(true);
    expect(add.text).toContain("Склад в шапке");
    expect(s.patches).toHaveLength(patches);
  });

  it("замена строк: та же сборка, итог и единственный этап графика пересчитаны; строки сверены", async () => {
    const s = setup();
    const ref = await made(s);
    const r = await twice(s, "write.document.update_document_lines", {
      entitySet: SET,
      ref,
      lines: [line(3, 10)],
    });
    expect(r.isError, r.text).toBeFalsy();
    expect(s.patches.at(-1)).toMatchObject({
      Товары: [{ Количество: 3, КоличествоУпаковок: 3, Сумма: 30, Склад_Key: WH }],
      СуммаДокумента: 30,
      ЭтапыГрафикаОплаты: [{ СуммаПлатежа: 30, СуммаВзаиморасчетов: 30 }],
    });
    expect(r.sc).toMatchObject({ verified: true });
    expect(JSON.stringify(r.sc["notes"] ?? "")).not.toContain("скидки");
    // Скидка прежней строки при замене не переносится — об этом сказано.
    (s.docs.get(ref)!.body["Товары"] as Array<Record<string, unknown>>)[0]!["СуммаРучнойСкидки"] = 3;
    const p = await s.call("write.document.update_document_lines", {
      entitySet: SET,
      ref,
      lines: [line(3, 10)],
    });
    expect(JSON.stringify(p.sc["notes"])).toContain("были скидки");
  });

  it("добавление сохраняет поля прежних строк; удаление уносит серии позиции; проведённый — отказ", async () => {
    const s = setup();
    const ref = await made(s, [line(1, 10), line(1, 20, { nomenclatureRef: SVC, seriesRef: SERIES })]);
    const add = await twice(s, "write.document.add_document_line", { entitySet: SET, ref, line: line(1, 5) });
    expect(add.isError, add.text).toBeFalsy();
    expect(s.patches.at(-1)!["Товары"]).toMatchObject([{ ОбъектРасчетов_Key: g("8", 1) }, {}, { Сумма: 5 }]);
    expect(s.patches.at(-1)).toMatchObject({ СуммаДокумента: 35 });
    const rm = await twice(s, "write.document.remove_document_line", { entitySet: SET, ref, lineNumber: 2 });
    expect(rm.isError, rm.text).toBeFalsy();
    expect(s.patches.at(-1)).toMatchObject({ Серии: [], СуммаДокумента: 15 });
    await s.post(SET, ref);
    const posted = await s.call("write.document.add_document_line", {
      entitySet: SET,
      ref,
      line: line(1, 5),
    });
    expect(posted.text).toContain("проведён");
  });

  it("график оплаты из нескольких этапов — отказ; счёт-фактура строк не правит", async () => {
    const s = setup();
    const ref = await made(s);
    s.docs.get(ref)!.body["ЭтапыГрафикаОплаты"] = [{ СуммаПлатежа: 50 }, { СуммаПлатежа: 50 }];
    const r = await s.call("write.document.update_document_lines", {
      entitySet: SET,
      ref,
      lines: [line(1, 10)],
    });
    expect(r.text).toContain("несколько этапов");
    const iss = await s.create("write.sales.create_issued_invoice", { baseDocumentRef: BASE_SALE });
    const sf = await s.call("write.document.add_document_line", {
      entitySet: "Document_СчетФактураВыданный",
      ref: iss.ref,
      line: line(1, 5),
    });
    expect(sf.text).toContain("строк товаров нет");
  });

  it("копия строки в тоннах у штучной позиции: пропорция с пояснением, а заметное округление — отказ", async () => {
    const s = setup();
    const ref = await made(s);
    // 20 листов по 23,55 кг: 0,471 т.
    Object.assign((s.docs.get(ref)!.body["Товары"] as Array<Record<string, unknown>>)[0]!, {
      Количество: 20,
      КоличествоУпаковок: 0.471,
      Упаковка_Key: g("8", 9),
    });
    const copy = (n: number) =>
      s.call("write.document.copy_document", {
        entitySet: SET,
        ref,
        lines: [{ lineNumber: 1, fields: { Количество: n } }],
      });
    const ten = await copy(40);
    expect(ten.isError, ten.text).toBeFalsy();
    expect(payloadOf(ten)["Товары"]).toMatchObject([{ Количество: 40, КоличествоУпаковок: 0.942 }]);
    expect(JSON.stringify(ten.sc["notes"])).toContain("в единице хранения номенклатуры");
    const one = await copy(1);
    expect(one.isError).toBe(true);
    expect(one.text).toContain("ошибка 2%");
  });

  it("документ без склада: строка с unit записалась бы как услуга без единицы — отказ", async () => {
    const s = setup();
    const ref = await made(s);
    const body = s.docs.get(ref)!.body;
    body["Склад_Key"] = "00000000-0000-0000-0000-000000000000";
    for (const r of body["Товары"] as Array<Record<string, unknown>>) delete r["Склад_Key"];
    const r = await s.call("write.document.add_document_line", {
      entitySet: SET,
      ref,
      line: line(2, 100, { unit: "м" }),
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("не указан склад");
  });

  it("поля: белый список, проведённый — отказ; копия — без объектов расчётов, количество — пропорционально суммам", async () => {
    const s = setup();
    const ref = await made(s);
    const ok = await twice(s, "write.entity.update_entity", {
      entitySet: SET,
      ref,
      fields: { Комментарий: "ZZ", Статус: "Отгружено" },
    });
    expect(ok.isError, ok.text).toBeFalsy();
    const bad = await s.call("write.entity.update_entity", {
      entitySet: SET,
      ref,
      fields: { Склад_Key: WH },
    });
    expect(bad.text).toContain("Склад_Key");
    const { preview } = await s.create("write.document.copy_document", {
      entitySet: SET,
      ref,
      date: "2026-11-25",
      lines: [{ lineNumber: 1, fields: { Количество: 4 } }],
    });
    const body = s.posts.at(-1)!.body;
    expect(body["Товары"]).toEqual([
      expect.objectContaining({ Количество: 4, КоличествоУпаковок: 4, Сумма: 200, СуммаСНДС: 200 }),
    ]);
    expect(JSON.stringify(body)).not.toContain("ОбъектРасчетов_Key");
    expect(body).toMatchObject({
      СуммаДокумента: 200,
      ЭтапыГрафикаОплаты: [{ ДатаПлатежа: "2026-11-25T00:00:00", СуммаПлатежа: 200 }],
    });
    expect(JSON.stringify(preview.sc["notes"])).toContain("без объектов расчётов");
    const badRow = await s.call("write.document.copy_document", {
      entitySet: SET,
      ref,
      lines: [{ lineNumber: 1, fields: { Цена: 1 } }],
    });
    expect(badRow.text).toContain("Цена");
  });
});

describe("продажи и закупки в Бухгалтерии — как раньше", () => {
  it("параметры УТ — отказ; заказы — отказ", async () => {
    const s = setup({ schema: "bp30" });
    const a = await s.call(SHIP, {
      counterpartyRef: CP,
      agreementRef: AGR,
      lines: [{ nomenclatureRef: ITEM, quantity: 1, price: 10 }],
    });
    expect(a.text).toContain("только для Управления торговлей");
    const b = await s.call("write.sales.create_customer_order", {
      counterpartyRef: CP,
      lines: [{ nomenclatureRef: ITEM, quantity: 1, price: 10 }],
    });
    expect(b.text).toContain("документ Управления торговлей");
    for (const r of [a, b]) expect(r.isError).toBe(true);
    expect(s.posts).toEqual([]);
  });
});

/**
 * КА 2 и ERP 2: схема заказа клиента и счёта клиенту — как в УТ 11.5 (сверено по демо-базе КА 2.5 и выгрузкам КА 2.6, ERP 2.6; issue #77), но в
 * базе есть регистр бухгалтерии. С этими двумя документами работают сборщики УТ; всё остальное — как раньше.
 */
describe("КА и ERP: заказ клиента и счёт клиенту — сборщиками УТ", () => {
  const ORDER = "Document_ЗаказКлиента";
  const ka = (o: Parameters<typeof setup>[0] = {}) => {
    const s = setup(o);
    const available = s.fake.conn.available.bind(s.fake.conn);
    vi.spyOn(s.fake.conn, "available").mockImplementation(
      async () => new Set([...(await available()), "AccountingRegister_Хозрасчетный"]),
    );
    return s;
  };
  const twice = async (s: ReturnType<typeof setup>, name: string, args: Record<string, unknown>) => {
    const p = await s.call(name, args);
    if (p.isError) return p;
    return s.call(name, {
      ...args,
      confirm: true,
      ...(p.sc["operationId"] ? { operationId: p.sc["operationId"] } : {}),
    });
  };
  afterEach(() => vi.restoreAllMocks());

  it("заказ клиента: тот же состав, что в УТ; запись после подтверждения", async () => {
    const s = ka();
    const { preview } = await s.create("write.sales.create_customer_order", { ...base, lines: [line()] });
    expect(payloadOf(preview)).toMatchObject({
      Статус: "КОбеспечению",
      ХозяйственнаяОперация: "РеализацияКлиенту",
      Партнер_Key: PARTNER,
      Соглашение_Key: AGR,
      Склад_Key: WH,
      СуммаДокумента: 100,
    });
    expect(s.posts.map((p) => p.set)).toEqual([ORDER]);
    expect(s.fake.violations).toEqual([]);
  });

  it("счёт клиенту: основание — заказ с baseDocumentEntity, без него — реализация; чужое основание — отказ", async () => {
    const s = ka();
    const args = {
      organization: "ТЕСТ",
      counterpartyRef: CP,
      lines: [line(1, 12.2, { vatRate: "БезНДС" })],
      basisRef: BASE_SALE,
    };
    const byOrder = await s.call("write.sales.create_invoice", { ...args, baseDocumentEntity: ORDER });
    expect(byOrder.isError, byOrder.text).toBeFalsy();
    expect(payloadOf(byOrder)).toMatchObject({
      СуммаДокумента: 12.2,
      ДокументОснование: BASE_SALE,
      ДокументОснование_Type: `StandardODATA.${ORDER}`,
      ЭтапыГрафикаОплаты: [{ ПроцентПлатежа: 100, СуммаПлатежа: 12.2 }],
    });
    expect(payloadOf(byOrder)).not.toHaveProperty("Товары");
    const bySale = await s.call("write.sales.create_invoice", args);
    expect(payloadOf(bySale)["ДокументОснование_Type"]).toBe("StandardODATA.Document_РеализацияТоваровУслуг");
    const noBasis = await s.call("write.sales.create_invoice", {
      ...args,
      basisRef: undefined,
      baseDocumentEntity: ORDER,
    });
    expect(noBasis.isError).toBe(true);
    expect(noBasis.text).toContain("без basisRef");
    // Ссылки нет среди реализаций: 1С отвечает 404.
    const getEntity = s.fake.conn.client.getEntity.bind(s.fake.conn.client);
    vi.spyOn(s.fake.conn.client, "getEntity").mockImplementation(async (path: string) => {
      if (path.includes(g("7", 7)))
        throw new ODataError({ kind: "not_found", status: 404, message: "Экземпляр сущности не найден" });
      return getEntity(path);
    });
    const foreign = await s.call("write.sales.create_invoice", { ...args, basisRef: g("7", 7) });
    expect(foreign.isError).toBe(true);
    expect(foreign.text).toContain("не найден среди реализаций");
    expect(foreign.text).toContain("baseDocumentEntity");
    expect(s.posts).toEqual([]);
  });

  it("режим «заказ как счёт»: 1С ставит признак сама — статус меняется на «Не согласован»; заданный не трогаем", async () => {
    for (const asked of [undefined, "КОтгрузке"]) {
      const s = ka();
      const create = s.fake.conn.client.create.bind(s.fake.conn.client);
      vi.spyOn(s.fake.conn.client, "create").mockImplementation(async (set: string, body: object) => ({
        ...(await create(set, body)),
        ЭтоЗаказКакСчет: true,
      }));
      const r = await twice(s, "write.sales.create_customer_order", {
        ...base,
        lines: [line()],
        ...(asked ? { status: asked } : {}),
      });
      expect(r.isError, r.text).toBeFalsy();
      expect(s.patches).toEqual(asked ? [] : [{ Статус: "НеСогласован" }]);
      expect(JSON.stringify(r.sc["notes"])).toContain("заказ как счёт");
      vi.restoreAllMocks();
    }
  });

  it("«заказ как счёт»: ответ потерян до смены статуса — повтор подтверждения её доделает, второго заказа нет", async () => {
    const s = ka();
    const args = { ...base, lines: [line()] };
    const p = await s.call("write.sales.create_customer_order", args);
    const confirm = { ...args, confirm: true, operationId: p.sc["operationId"] };
    // Первый ответ признака не показал, статус не менялся — как если бы процесс оборвался перед PATCH.
    await s.call("write.sales.create_customer_order", confirm);
    expect(s.patches).toEqual([]);
    const ref = String(s.posts[0]!.body["Ref_Key"]).toLowerCase();
    s.docs.get(ref)!.body["ЭтоЗаказКакСчет"] = true;
    const again = await s.call("write.sales.create_customer_order", confirm);
    expect(again.isError, again.text).toBeFalsy();
    expect(again.sc["replayed"]).toBe(true);
    expect(s.patches).toEqual([{ Статус: "НеСогласован" }]);
    // Третий раз менять нечего.
    await s.call("write.sales.create_customer_order", confirm);
    expect(s.patches).toHaveLength(1);
    expect(s.posts).toHaveLength(1);
  });

  it("повтор созданного заказа отвечает из журнала, даже если собрать его заново уже нельзя", async () => {
    // Прежний тест повторял подтверждение при неизменной базе и отказа сборки не видел (ревью 1.8).
    const s = ka();
    const args = { ...base, lines: [line()] };
    const p = await s.call("write.sales.create_customer_order", args);
    const confirm = { ...args, confirm: true, operationId: p.sc["operationId"] };
    const first = await s.call("write.sales.create_customer_order", confirm);
    vi.spyOn(s.fake.conn.client, "getCollection").mockRejectedValue(
      new ODataError({ kind: "bad_request", message: "данные изменились" }),
    );
    const again = await s.call("write.sales.create_customer_order", confirm);
    vi.restoreAllMocks();
    expect(again.isError, again.text).toBeFalsy();
    expect(again.sc).toMatchObject({ replayed: true, ref: first.sc["ref"] });
    expect(s.posts).toHaveLength(1);
  });

  it("«заказ как счёт»: таймаут смены статуса — исход неизвестен, а не «не удалось»", async () => {
    for (const [kind, text] of [
      ["timeout", "статус мог измениться"],
      ["bad_request", "установить его не удалось"],
    ] as const) {
      const s = ka();
      const create = s.fake.conn.client.create.bind(s.fake.conn.client);
      vi.spyOn(s.fake.conn.client, "create").mockImplementation(async (set: string, body: object) => ({
        ...(await create(set, body)),
        ЭтоЗаказКакСчет: true,
      }));
      vi.spyOn(s.fake.conn.client, "patch").mockRejectedValue(new ODataError({ kind, message: "x" }));
      const r = await twice(s, "write.sales.create_customer_order", { ...base, lines: [line()] });
      expect(JSON.stringify(r.sc["notes"])).toContain(text);
      vi.restoreAllMocks();
    }
  });

  it("«заказ как счёт» с другим статусом: отказ 1С дополняется причиной; заранее проведение не запрещается", async () => {
    // Ответ на создание потерялся, повтор взят из журнала — статус остался прежним (ревью 1.6).
    const s = ka();
    const { ref } = await s.create("write.sales.create_customer_order", { ...base, lines: [line()] });
    s.docs.get(ref)!.body["ЭтоЗаказКакСчет"] = true;
    const action = vi
      .spyOn(s.fake.conn.client, "action")
      .mockRejectedValue(new ODataError({ kind: "server", status: 500, message: "Не удалось провести" }));
    const args = { entitySet: ORDER, ref, post: true };
    const refused = await twice(s, "write.document.post_document", args);
    expect(refused.isError).toBe(true);
    expect(refused.text).toContain("Не удалось провести");
    expect(refused.text).toContain("НеСогласован");
    expect(action).toHaveBeenCalledTimes(1);
    // Другая причина отказа — без выдуманного объяснения.
    s.docs.get(ref)!.body["Статус"] = "НеСогласован";
    const other = await twice(s, "write.document.post_document", args);
    expect(other.isError).toBe(true);
    expect(other.text).not.toContain("заказ как счёт");
  });

  it("«заказ как счёт»: причина и с expectedDataVersion, и при ответе 200 без проведения; таймаут — не отказ", async () => {
    const setup1 = async (reply: () => Promise<undefined>) => {
      const s = ka();
      const { ref } = await s.create("write.sales.create_customer_order", { ...base, lines: [line()] });
      Object.assign(s.docs.get(ref)!.body, { ЭтоЗаказКакСчет: true, DeletionMark: false });
      vi.spyOn(s.fake.conn.client, "action").mockImplementation(reply);
      const doc = await s.fake.conn.client.getEntity(`${ORDER}(guid'${ref}')?$format=json`);
      return { s, plain: { entitySet: ORDER, ref, post: true }, version: String(doc["DataVersion"]) };
    };
    const fails = (kind: "server" | "timeout") => () =>
      Promise.reject(
        new ODataError({ kind, message: kind === "server" ? "Не удалось провести" : "Таймаут" }),
      );

    for (const versioned of [false, true]) {
      const run = async (reply: () => Promise<undefined>) => {
        const t = await setup1(reply);
        return twice(t.s, "write.document.post_document", {
          ...t.plain,
          ...(versioned ? { expectedDataVersion: t.version } : {}),
        });
      };
      const refused = await run(fails("server"));
      expect(refused.isError, refused.text).toBe(true);
      expect(refused.text).toContain("Не удалось провести");
      expect(refused.text).toContain("НеСогласован");
      const silent = await run(() => Promise.resolve(undefined));
      expect(silent.isError).toBe(true);
      expect(silent.text).toContain("НеСогласован");
      const lost = await run(fails("timeout"));
      expect(lost.isError).toBe(true);
      expect(lost.text).toContain("Таймаут");
      expect(lost.text).not.toContain("Вероятная причина");
      expect(lost.text).toMatch(versioned ? /^\[unknown\]/ : /^\[timeout\]/);
    }
  });

  it("заказ поставщику: дата поступления — в шапке и строках; «Подтвержден» без неё — заметка", async () => {
    const s = ka();
    const args = { ...base, status: "Подтвержден", lines: [line()] };
    const r = await s.call("write.purchase.create_supplier_order", { ...args, arrivalDate: "2026-12-30" });
    expect(r.isError, r.text).toBeFalsy();
    expect(payloadOf(r)).toMatchObject({
      ПоступлениеОднойДатой: true,
      ДатаПоступления: "2026-12-30T00:00:00",
      Товары: [{ ДатаПоступления: "2026-12-30T00:00:00" }],
    });
    const no = await s.call("write.purchase.create_supplier_order", args);
    expect(no.isError, no.text).toBeFalsy();
    expect(JSON.stringify(no.sc["notes"])).toContain("arrivalDate");
  });

  it("маршрут: все документы продаж и закупок — сборщиками УТ", async () => {
    const s = ka();
    const routed: string[] = [];
    for (const k of Object.keys(SALES_DOCS) as SalesKind[])
      if (await tradeSalesSet(s.fake.conn, k)) routed.push(k);
    expect(routed.sort()).toEqual(Object.keys(SALES_DOCS).sort());
    expect(await tradeSalesEditKind(s.fake.conn, ORDER)).toBe("customerOrder");
    expect(await tradeSalesEditKind(s.fake.conn, "Document_СчетНаОплатуКлиенту")).toBe("invoice");
    expect(await tradeSalesEditKind(s.fake.conn, "Document_РеализацияТоваровУслуг")).toBe("shipment");
  });

  it("заказ в КА: проведение — состояние документа без проводок; строки и поля — как в УТ; копия — без связей образца", async () => {
    const s = ka();
    const { ref } = await s.create("write.sales.create_customer_order", { ...base, lines: [line(2, 50)] });
    s.docs.get(ref)!.body["ОбъектРасчетов_Key"] = g("8", 1);
    const lines = await twice(s, "write.document.update_document_lines", {
      entitySet: ORDER,
      ref,
      lines: [line(3, 10)],
    });
    expect(lines.isError, lines.text).toBeFalsy();
    expect(s.patches.at(-1)).toMatchObject({ Товары: [{ Количество: 3, Сумма: 30 }], СуммаДокумента: 30 });
    const bad = await s.call("write.entity.update_entity", {
      entitySet: ORDER,
      ref,
      fields: { Склад_Key: WH },
    });
    expect(bad.isError).toBe(true);
    expect(bad.text).toContain("Склад_Key");
    await s.create("write.document.copy_document", { entitySet: ORDER, ref, date: "2026-11-25" });
    const copy = s.posts.at(-1)!.body;
    expect(JSON.stringify(copy)).not.toContain("ОбъектРасчетов_Key");
    expect(copy).toMatchObject({ Date: expect.stringContaining("2026-11-25"), Posted: false });
    const p = await s.post(ORDER, ref);
    expect(p.sc).toMatchObject({ done: true, verified: true });
    expect(String(p.sc["movementsNote"])).toContain("состояние документа");
    expect(p.sc).not.toHaveProperty("postings");
    const posted = await s.call("write.entity.update_entity", {
      entitySet: ORDER,
      ref,
      fields: { Комментарий: "ZZ" },
    });
    expect(posted.isError).toBe(true);
  });

  it("всё, что пишут заказ и счёт, есть в КА 2.6.3.39 и ERP 2.6.3.45 (выгрузки метаданных из #77)", async () => {
    const ref26 = JSON.parse(
      readFileSync(new URL("./fixtures/metadata/ka26-erp26-sales.json", import.meta.url), "utf8"),
    ) as {
      configs: Record<string, Record<string, Record<string, string[]>>>;
      enums: Record<string, string[]>;
    };
    const s = ka();
    const order = await s.create("write.sales.create_customer_order", {
      ...base,
      lines: [line(2, 50), line(1, 7)],
    });
    const inv = { organization: "ТЕСТ", counterpartyRef: CP, lines: [line(1, 12.2, { vatRate: "БезНДС" })] };
    await twice(s, "write.sales.create_invoice", { ...inv, basisRef: BASE_SALE, baseDocumentEntity: ORDER });
    await twice(s, "write.sales.create_invoice", { ...inv, basisRef: BASE_SALE });
    await twice(s, "write.sales.create_invoice", inv);
    await twice(s, "write.document.update_document_lines", {
      entitySet: ORDER,
      ref: order.ref,
      lines: [line(3, 10)],
    });
    const written: { set: string; body: Record<string, unknown> }[] = [
      ...s.posts,
      ...s.patches.map((body) => ({ set: ORDER, body })),
    ];
    expect(written.map((w) => w.set).sort()).toEqual([
      ORDER,
      ORDER,
      "Document_СчетНаОплатуКлиенту",
      "Document_СчетНаОплатуКлиенту",
      "Document_СчетНаОплатуКлиенту",
    ]);
    const STD = new Set(["Ref_Key", "Date", "Number", "Posted", "DeletionMark", "DataVersion", "LineNumber"]);
    const KIND: Record<string, string> = { Document: "ДокументСсылка", Catalog: "СправочникСсылка" };
    const problems: string[] = [];
    const check = (cfg: string, set: string, row: Record<string, unknown>) => {
      const fields = ref26.configs[cfg]![set];
      if (!fields) return void problems.push(`${cfg}: нет ${set}`);
      for (const [f, v] of Object.entries(row)) {
        if (STD.has(f)) continue;
        if (Array.isArray(v)) {
          for (const r of v as Record<string, unknown>[]) check(cfg, `${set}_${f}`, r);
          continue;
        }
        const types = fields[f];
        if (!types) {
          problems.push(`${cfg}: ${set}.${f}`);
          continue;
        }
        const en =
          types.length === 1 && types[0]!.startsWith("ПеречислениеСсылка.") ? types[0]!.slice(19) : "";
        if (en && typeof v === "string" && v && !ref26.enums[en]!.includes(v))
          problems.push(`${cfg}: ${set}.${f} = ${v}`);
        if (f.endsWith("_Type") && typeof v === "string") {
          const [kind, name] = v.replace(/^StandardODATA\./, "").split(/_(.*)/s);
          if (!types.includes(`${KIND[kind!]}.${name}`)) problems.push(`${cfg}: ${set}.${f} = ${v}`);
        }
      }
    };
    for (const cfg of Object.keys(ref26.configs)) for (const w of written) check(cfg, w.set, w.body);
    expect(problems).toEqual([]);
  });

  it("счёт в КА не копируется — создаётся новый на основании", async () => {
    const s = ka();
    const { ref } = await s.create("write.sales.create_invoice", {
      organization: "ТЕСТ",
      counterpartyRef: CP,
      lines: [line(1, 10, { vatRate: "БезНДС" })],
    });
    const c = await s.call("write.document.copy_document", {
      entitySet: "Document_СчетНаОплатуКлиенту",
      ref,
    });
    expect(c.isError).toBe(true);
    expect(c.text).toContain("не копируют");
  });
});

describe("Бухгалтерия: заказ и счёт сборщиками УТ не идут", () => {
  it("в БП 3.0 этих документов нет; baseDocumentEntity — параметр не Бухгалтерии", async () => {
    const s = setup({ schema: "bp30" });
    for (const k of ["customerOrder", "invoice"] as const)
      expect(await tradeSalesSet(s.fake.conn, k)).toBeUndefined();
    const r = await s.call("write.sales.create_invoice", {
      counterpartyRef: CP,
      lines: [{ nomenclatureRef: ITEM, quantity: 1, price: 10 }],
      baseDocumentEntity: "Document_ЗаказКлиента",
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("только для Управления торговлей");
    expect(s.posts).toEqual([]);
  });
});

describe("реализация по заказу клиента (orderRef)", () => {
  afterEach(() => vi.unstubAllGlobals());

  /** Проведённый заказ: строки с кодами, как их ставит 1С при записи. */
  const postedOrder = async (s: ReturnType<typeof setup>, lines = [line(2, 50)], agreementRef?: string) => {
    const { ref } = await s.create("write.sales.create_customer_order", {
      ...base,
      lines,
      ...(agreementRef ? { agreementRef } : {}),
    });
    const d = s.docs.get(ref.toLowerCase())!;
    d.body["Товары"] = (d.body["Товары"] as Record<string, unknown>[]).map((r, i) => ({
      ...r,
      КодСтроки: i + 1,
      Характеристика_Key: "00000000-0000-0000-0000-000000000000",
    }));
    d.posted = true;
    return ref;
  };

  it("шапка и строки ссылаются на заказ, у строки — код строки заказа; соглашение — из заказа", async () => {
    // У партнёра два соглашения: без orderRef пришлось бы спрашивать, по заказу — соглашение заказа.
    const s = setup({
      agreements: [
        { Ref_Key: AGR, Description: "Основное", Организация_Key: ORG, Статус: "Действует" },
        { Ref_Key: AGR2, Description: "Второе", Организация_Key: ORG, Статус: "Действует" },
      ],
    });
    const order = await postedOrder(s, [line(2, 50)], AGR2);
    const { preview } = await s.create(SHIP, { ...base, orderRef: order, lines: [line(1, 50)] });
    const p = payloadOf(preview);
    expect(String(p["ЗаказКлиента"]).toLowerCase()).toBe(order.toLowerCase());
    expect(p["ЗаказКлиента_Type"]).toBe("StandardODATA.Document_ЗаказКлиента");
    expect(p["Соглашение_Key"]).toBe(AGR2);
    const row = (p["Товары"] as Record<string, unknown>[])[0]!;
    expect(String(row["ЗаказКлиента"]).toLowerCase()).toBe(order.toLowerCase());
    expect(row["КодСтроки"]).toBe(1);
  });

  it("признак «по заказам», порядок расчётов и сделка — из заказа; чужой dealRef — отказ", async () => {
    const s = setup();
    const order = await postedOrder(s);
    const deal = "abcdabcd-0000-4000-8000-000000000001";
    const doc = s.docs.get(order.toLowerCase())!.body;
    Object.assign(doc, { ПорядокРасчетов: "ПоЗаказам", Сделка_Key: deal });
    const args = { ...base, orderRef: order, lines: [line(1, 50)] };
    // Строки не «Отгрузить»: с признаком 1С реализацию не провела бы — сделка есть, признака нет, причина сказана.
    const early = await s.call(SHIP, args);
    expect(payloadOf(early)).toMatchObject({ Сделка_Key: deal });
    expect(payloadOf(early)).not.toHaveProperty("РеализацияПоЗаказам");
    expect(early.text).toContain("останется в незакрытых");
    doc["ЭтоЗаказКакСчет"] = true;
    expect(payloadOf(await s.call(SHIP, args))["РеализацияПоЗаказам"]).toBe(true);
    doc["ЭтоЗаказКакСчет"] = false;
    doc["Товары"] = (doc["Товары"] as Record<string, unknown>[]).map((r) => ({
      ...r,
      ВариантОбеспечения: "Отгрузить",
    }));
    const { preview } = await s.create(SHIP, args);
    expect(payloadOf(preview)).toMatchObject({
      РеализацияПоЗаказам: true,
      ПорядокРасчетов: "ПоЗаказам",
      Сделка_Key: deal,
    });
    const r = await s.call(SHIP, { ...args, dealRef: "abcdabcd-0000-4000-8000-000000000002" });
    expect(r.text).toContain("сделка берётся из заказа");
    const plain = await s.create(SHIP, { ...base, lines: [line(1, 50)] });
    for (const k of ["РеализацияПоЗаказам", "ПорядокРасчетов", "Сделка_Key"])
      expect(payloadOf(plain.preview)).not.toHaveProperty(k);
  });

  it("дата отгрузки заказа: строки «Отгрузить» с датой; без неё — прежние строки и подсказка", async () => {
    const s = setup();
    const ORDER_TOOL = "write.sales.create_customer_order";
    const p = await s.call(ORDER_TOOL, { ...base, lines: [line(2, 50)], shipDate: "2026-12-30" });
    expect(payloadOf(p)).toMatchObject({
      ДатаОтгрузки: "2026-12-30T00:00:00",
      Товары: [{ ВариантОбеспечения: "Отгрузить", ДатаОтгрузки: "2026-12-30T00:00:00" }],
    });
    const bare = await s.call(ORDER_TOOL, { ...base, lines: [line(2, 50)] });
    expect((payloadOf(bare)["Товары"] as Record<string, unknown>[])[0]).not.toHaveProperty(
      "ВариантОбеспечения",
    );
    expect(bare.text).toContain("shipDate");
  });

  it("позиции нет в заказе — отказ, ничего не записано", async () => {
    const s = setup();
    const order = await postedOrder(s);
    const before = s.posts.length;
    const r = await s.call(SHIP, {
      ...base,
      orderRef: order,
      lines: [line(1, 50), line(1, 50, { nomenclatureRef: SVC })],
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("нет в заказе клиента");
    expect(s.posts.length).toBe(before);
  });

  it("строк заказа меньше, чем строк реализации с той же позицией — отказ", async () => {
    const s = setup();
    const order = await postedOrder(s);
    const r = await s.call(SHIP, { ...base, orderRef: order, lines: [line(1, 50), line(1, 50)] });
    expect(r.text).toContain("уже сопоставлена другой строке");
  });

  it("непроведённый заказ — отказ с подсказкой провести", async () => {
    const s = setup();
    const order = await postedOrder(s);
    s.docs.get(order.toLowerCase())!.posted = false;
    const r = await s.call(SHIP, { ...base, orderRef: order, lines: [line(1, 50)] });
    expect(r.text).toContain("не проведён");
  });

  it("заказ другого контрагента того же партнёра — отказ, ничего не записано (ревью 15.12)", async () => {
    const s = setup();
    const order = await postedOrder(s);
    s.docs.get(order.toLowerCase())!.body["Контрагент_Key"] = g("e", 9);
    const before = s.posts.length;
    const r = await s.call(SHIP, { ...base, orderRef: order, lines: [line(1, 50)] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("другого контрагента");
    expect(s.posts.length).toBe(before);
  });

  it("договор заказа не совпадает с contractRef — отказ", async () => {
    const s = setup();
    const order = await postedOrder(s);
    s.docs.get(order.toLowerCase())!.body["Договор_Key"] = g("e", 8);
    const r = await s.call(SHIP, { ...base, contractRef: CONTRACT, orderRef: order, lines: [line(1, 50)] });
    expect(r.text).toContain("Договор заказа клиента");
  });

  /** Реализация, которую 1С создала по заказу (не через orderRef): заказ в шапке и строке, код строки 1. */
  const shipmentOf1C = async (s: ReturnType<typeof setup>, order: string) => {
    const { ref } = await s.create(SHIP, { ...base, lines: [line(1, 50)] });
    const d = s.docs.get(ref.toLowerCase())!;
    d.body["ЗаказКлиента"] = order;
    d.body["ЗаказКлиента_Type"] = "StandardODATA.Document_ЗаказКлиента";
    d.body["Товары"] = (d.body["Товары"] as Record<string, unknown>[]).map((r) => ({
      ...r,
      ЗаказКлиента: order,
      КодСтроки: 1,
    }));
    return ref;
  };
  const addLine = async (s: ReturnType<typeof setup>, ref: string, l: Record<string, unknown>) => {
    const args = { entitySet: "Document_РеализацияТоваровУслуг", ref, line: l };
    const p = await s.call("write.document.add_document_line", args);
    if (p.isError) return p;
    return s.call("write.document.add_document_line", {
      ...args,
      confirm: true,
      ...(p.sc["operationId"] ? { operationId: p.sc["operationId"] } : {}),
    });
  };

  it("реализация из 1С по заказу: позиция не из заказа добавляется, как раньше, без связи (ревью 15.12)", async () => {
    const s = setup();
    const order = await postedOrder(s);
    const ref = await shipmentOf1C(s, order);
    const r = await addLine(s, ref, line(1, 70, { nomenclatureRef: SVC }));
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    const rows = s.patches.at(-1)!["Товары"] as Record<string, unknown>[];
    expect(rows[0]!["КодСтроки"]).toBe(1);
    expect(rows[1]!["Номенклатура_Key"]).toBe(SVC);
    expect(rows[1]).not.toHaveProperty("КодСтроки");
  });

  it("заказ с тех пор распроведён — правка строк идёт как раньше, без отказа и без привязки", async () => {
    const s = setup();
    const order = await postedOrder(s, [line(2, 50), line(1, 50, { nomenclatureRef: SVC })]);
    const ref = await shipmentOf1C(s, order);
    s.docs.get(order.toLowerCase())!.posted = false;
    const r = await addLine(s, ref, line(1, 70, { nomenclatureRef: SVC }));
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect((s.patches.at(-1)!["Товары"] as Record<string, unknown>[])[1]).not.toHaveProperty("КодСтроки");
  });

  it("правка строк не читает заказ и не привязывает строки — как до orderRef (ревью 15.12, раунд 2)", async () => {
    const s = setup();
    const order = await postedOrder(s, [line(1, 50), line(1, 50, { nomenclatureRef: SVC })]);
    const ref = await shipmentOf1C(s, order);
    const reads = vi.spyOn(globalThis, "fetch");
    const r = await addLine(s, ref, line(1, 50, { nomenclatureRef: SVC }));
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    const rows = s.patches.at(-1)!["Товары"] as Record<string, unknown>[];
    // Прежняя строка — как была, новая — без связи, хотя в заказе есть ровно одна свободная строка с ней.
    expect(rows[0]!["КодСтроки"]).toBe(1);
    expect(rows[1]).not.toHaveProperty("КодСтроки");
    const orderReads = reads.mock.calls.filter(([u]) =>
      decodeURIComponent(String(u)).includes(`Document_ЗаказКлиента(guid'${order}')`),
    );
    expect(reads.mock.calls.length).toBeGreaterThan(0);
    expect(orderReads).toHaveLength(0);
  });

  /** Реализация и заказ, где связь уже настроена: копия и замена строк не должны оставить документ противоречивым. */
  const linked = async (s: ReturnType<typeof setup>) => {
    const order = await postedOrder(s, [line(2, 50), line(1, 70, { nomenclatureRef: SVC })]);
    const ref = await shipmentOf1C(s, order);
    Object.assign(s.docs.get(ref.toLowerCase())!.body, {
      РеализацияПоЗаказам: true,
      ПорядокРасчетов: "ПоЗаказам",
    });
    return { order, ref };
  };
  const SALE = "Document_РеализацияТоваровУслуг";
  const replace = (s: ReturnType<typeof setup>, entitySet: string, ref: string, lines: unknown[]) =>
    s.call("write.document.update_document_lines", { entitySet, ref, lines });
  const fieldsOfPreview = (r: { sc: Record<string, unknown> }) =>
    r.sc["fields"] as Record<string, unknown> & { Товары: Record<string, unknown>[] };

  it("замена строк реализации по заказу: строка той же позиции сохраняет связь, чужая — нет, и это сказано", async () => {
    const s = setup();
    const { order, ref } = await linked(s);
    const same = await replace(s, SALE, ref, [line(1, 50)]);
    expect(fieldsOfPreview(same).Товары[0], same.text).toMatchObject({ ЗаказКлиента: order, КодСтроки: 1 });
    expect(fieldsOfPreview(same)).not.toHaveProperty("РеализацияПоЗаказам");
    const mixed = await replace(s, SALE, ref, [line(1, 50), line(1, 70, { nomenclatureRef: SVC })]);
    expect(fieldsOfPreview(mixed).Товары[1]).not.toHaveProperty("КодСтроки");
    expect(mixed.text).toContain("не из заказа: 1");
    const none = await replace(s, SALE, ref, [line(1, 70, { nomenclatureRef: SVC })]);
    expect(fieldsOfPreview(none)["РеализацияПоЗаказам"]).toBe(false);
  });

  it("правки подряд: признак и заказ в шапке есть, только пока есть хоть одна строка заказа (ревью 24.12)", async () => {
    const args = { entitySet: SALE };
    const step = async (s: ReturnType<typeof setup>, tool: string, x: Record<string, unknown>) => {
      const p = await s.call(tool, x);
      expect(p.isError, p.text.slice(0, 300)).toBeFalsy();
      const r = await s.call(tool, { ...x, confirm: true, operationId: p.sc["operationId"] });
      expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
      return p.text;
    };
    // Все пары правок, с добавлением вначале и без: добавить чужую позицию, удалить первую строку, заменить на позицию заказа или чужую.
    const ops = ["add", "remove", "own", "other"] as const;
    for (const chain of ops.flatMap((a) =>
      ops.flatMap((b) => [
        [a, b],
        ["add", a, b],
      ]),
    )) {
      const s = setup();
      const { ref } = await linked(s);
      const body = () => s.docs.get(ref.toLowerCase())!.body;
      const count = () => (body()["Товары"] as unknown[]).length;
      for (const op of chain) {
        const was = body()["РеализацияПоЗаказам"];
        let text: string;
        if (op === "add")
          text = await step(s, "write.document.add_document_line", {
            ...args,
            ref,
            line: line(1, 70, { nomenclatureRef: SVC }),
          });
        else if (op === "remove") {
          if (count() < 2) continue;
          text = await step(s, "write.document.remove_document_line", { ...args, ref, lineNumber: 1 });
        } else
          text = await step(s, "write.document.update_document_lines", {
            ...args,
            ref,
            lines: [op === "own" ? line(1, 60) : line(1, 70, { nomenclatureRef: SVC })],
          });
        const has = (body()["Товары"] as Record<string, unknown>[]).some((r) => Number(r["КодСтроки"]) > 0);
        const where = `${chain.join(" → ")}, после ${op}`;
        expect(body()["РеализацияПоЗаказам"], where).toBe(has);
        expect(!!body()["ЗаказКлиента"], where).toBe(has);
        // Как живая 1С: строка без заказа получает заказ из шапки с нулевым кодом — признаком связи это не считается.
        for (const r of body()["Товары"] as Record<string, unknown>[])
          if (!has) expect(!!r["ЗаказКлиента"], where).toBe(false);
          else if (!r["ЗаказКлиента"])
            Object.assign(r, { ЗаказКлиента: body()["ЗаказКлиента"], КодСтроки: 0 });
        if (was && !has) expect(text, where).toContain("обычная продажа");
      }
    }
  }, 90_000);

  it("копия реализации по заказу: ни признака, ни порядка расчётов, ни ссылок", async () => {
    const s = setup();
    const { ref } = await linked(s);
    const p = payloadOf(await s.call("write.document.copy_document", { entitySet: SALE, ref }));
    for (const k of ["РеализацияПоЗаказам", "ПорядокРасчетов", "ЗаказКлиента"])
      expect(p).not.toHaveProperty(k);
    expect((p["Товары"] as Record<string, unknown>[])[0]).not.toHaveProperty("КодСтроки");
  });

  it("заказ «к отгрузке»: замена и добавление строк сохраняют состояние, копия не бывает сразу просроченной", async () => {
    const s = setup();
    const ORDER_SET = "Document_ЗаказКлиента";
    const { ref } = await s.create("write.sales.create_customer_order", {
      ...base,
      lines: [line(2, 50)],
      shipDate: "2026-01-15",
    });
    const state = { ВариантОбеспечения: "Отгрузить", ДатаОтгрузки: "2026-01-15T00:00:00" };
    const r = await replace(s, ORDER_SET, ref, [line(3, 50), line(1, 70, { nomenclatureRef: SVC })]);
    expect(fieldsOfPreview(r).Товары, r.text).toEqual([
      expect.objectContaining(state),
      expect.objectContaining(state),
    ]);
    const c = await s.call("write.document.copy_document", { entitySet: ORDER_SET, ref, date: "2026-03-01" });
    expect(payloadOf(c)).toMatchObject({
      ДатаОтгрузки: "2026-03-01T00:00:00",
      Товары: [{ ВариантОбеспечения: "Отгрузить", ДатаОтгрузки: "2026-03-01T00:00:00" }],
    });
    expect(c.text).toContain("Дата отгрузки образца прошла");
  });

  it("закрытый заказ — отказ", async () => {
    const s = setup();
    const order = await postedOrder(s);
    s.docs.get(order.toLowerCase())!.body["Статус"] = "Закрыт";
    const r = await s.call(SHIP, { ...base, orderRef: order, lines: [line(1, 50)] });
    expect(r.text).toContain("закрыт");
  });

  it("количество сверх строки заказа — отказ", async () => {
    const s = setup();
    const order = await postedOrder(s, [line(2, 50)]);
    const r = await s.call(SHIP, { ...base, orderRef: order, lines: [line(3, 50)] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("сверх заказа");
  });

  it("заказ без контрагента — отказ, а не пропуск сверки", async () => {
    const s = setup();
    const order = await postedOrder(s);
    s.docs.get(order.toLowerCase())!.body["Контрагент_Key"] = "00000000-0000-0000-0000-000000000000";
    const r = await s.call(SHIP, { ...base, orderRef: order, lines: [line(1, 50)] });
    expect(r.text).toContain("другого контрагента");
  });

  it("без contractRef договор реализации — из заказа", async () => {
    const s = setup();
    const order = await postedOrder(s);
    s.docs.get(order.toLowerCase())!.body["Договор_Key"] = CONTRACT;
    const { preview } = await s.create(SHIP, { ...base, orderRef: order, lines: [line(1, 50)] });
    expect(payloadOf(preview)["Договор_Key"]).toBe(CONTRACT);
  });

  it("Бухгалтерия: orderRef — отказ с подсказкой про invoiceRef", async () => {
    const s = setup({ schema: "bp30" });
    const r = await s.call(SHIP, { ...base, orderRef: BASE_SALE, lines: [line(1, 50)] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("invoiceRef");
  });
});
