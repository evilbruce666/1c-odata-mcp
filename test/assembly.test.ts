import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";
import { EMPTY, mini1C, type Row } from "./helpers/mini-1c.js";

/**
 * write.warehouse.create_assembly — комплектация и разукомплектация. Розница (живая rtl, 17.12.2026: сборка и
 * разборка проведены, сверка сошлась; склад материалов — явно, иначе 1С ставит основной); Бухгалтерия (живая ip:
 * создано непроведённым, тело как у образца формы; 17.12.2026 проведено с разрешения владельца); Управление
 * торговлей — «Сборка товаров» (копия рабочей базы: проведена со сверкой склада; разборок там нет — отказ).
 */

const KIT = "aaaaaaaa-0000-4000-8000-000000000201";
const COMP = "aaaaaaaa-0000-4000-8000-000000000202";
const SVC = "aaaaaaaa-0000-4000-8000-000000000203";
const W = "aaaaaaaa-0000-4000-8000-000000000204";
const UNIT = "aaaaaaaa-0000-4000-8000-000000000205";

function setup(schema: FakeSchema, data?: (q: FakeQuery) => Record<string, unknown>[] | undefined) {
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-asm-")),
    },
    { schema, ...(data ? { data } : {}) },
  );
  const call = async (args: Record<string, unknown>) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name: "write.warehouse.create_assembly", arguments: args })) as {
      isError?: boolean;
      structuredContent?: Record<string, unknown>;
      content: { text: string }[];
    };
    return { ...r, sc: r.structuredContent ?? {}, text: r.content.map((c) => c.text).join("") };
  };
  return { fake, call };
}

const retailData = (q: FakeQuery) => {
  if (q.fn) return undefined;
  if (q.base === "Catalog_СтруктурныеЕдиницы")
    return [{ Ref_Key: W, Description: "Склад", ТипСтруктурнойЕдиницы: "Склад", Code: "1" }];
  if (q.base === "Catalog_Номенклатура")
    return [
      { Ref_Key: KIT, Description: "Комплект", ТипНоменклатуры: "Запас", ЕдиницаИзмерения_Key: UNIT },
      { Ref_Key: COMP, Description: "Деталь", ТипНоменклатуры: "Запас", ЕдиницаИзмерения_Key: UNIT },
      { Ref_Key: SVC, Description: "Услуга", ТипНоменклатуры: "Услуга" },
    ].filter((r) => (q.params.get("$filter") ?? "").includes(r.Ref_Key));
  return undefined;
};

const base = {
  warehouse: "Склад",
  kitRef: KIT,
  quantity: 1,
  components: [{ nomenclatureRef: COMP, quantity: 2 }],
};

describe("комплектация: Розница", () => {
  it("сборка: склад и склад материалов один, комплектующие — «Запасы»; запись = предпросмотр", async () => {
    const s = setup("rtl30", retailData);
    const r = await s.call(base);
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({
      ВидОперации: "Сборка",
      СтруктурнаяЕдиница_Key: W,
      СтруктурнаяЕдиницаМатериалы_Key: W,
      Номенклатура_Key: KIT,
      Количество: 1,
      ЕдиницаИзмерения: UNIT,
      Запасы: [{ LineNumber: "1", Номенклатура_Key: COMP, Количество: 2, СтруктурнаяЕдиница_Key: W }],
    });
    const done = await s.call({ ...base, confirm: true, operationId: r.sc["operationId"] });
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.fake.violations).toEqual([]);
  });

  it("разборка — вид «Разборка»; услуга или комплект в комплектующих — отказ без записи", async () => {
    const s = setup("rtl30", retailData);
    const dis = await s.call({ ...base, disassembly: true });
    expect(dis.sc["payload"]).toMatchObject({ ВидОперации: "Разборка" });
    const svc = await s.call({ ...base, components: [{ nomenclatureRef: SVC, quantity: 1 }] });
    expect(svc.isError).toBe(true);
    expect(svc.text).toContain("только запасы");
    const self = await s.call({ ...base, components: [{ nomenclatureRef: KIT, quantity: 1 }] });
    expect(self.isError).toBe(true);
    expect(self.text).toContain("своим комплектующим");
    expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});

describe("комплектация: Бухгалтерия и УТ", () => {
  it("Бухгалтерия: «Комплектация», НДС не изменять, комплектующие с долей 0", async () => {
    const s = setup("bp30", (q) =>
      q.base === "Catalog_Номенклатура" && !q.fn
        ? [
            { Ref_Key: KIT, Description: "Комплект", Услуга: false, IsFolder: false, DeletionMark: false },
            { Ref_Key: COMP, Description: "Деталь", Услуга: false, IsFolder: false, DeletionMark: false },
          ].filter((r) => (q.params.get("$filter") ?? "").includes(r.Ref_Key))
        : undefined,
    );
    const r = await s.call({ ...base, warehouse: undefined });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({
      ВидОперации: "Комплектация",
      Номенклатура_Key: KIT,
      НДСвСтоимостиТоваров: "НеИзменять",
    });
    expect(
      (r.sc["payload"] as { Комплектующие: Array<Record<string, unknown>> }).Комплектующие[0],
    ).toMatchObject({
      Номенклатура_Key: COMP,
      Количество: 2,
      ДоляСтоимости: 0,
    });
    const dis = await s.call({ ...base, warehouse: undefined, disassembly: true });
    expect(dis.sc["payload"]).toMatchObject({ ВидОперации: "Разукомплектация" });
    expect(s.fake.violations).toEqual([]);
  });

  it("Управление торговлей: «Сборка товаров», статус «Собрано», налогообложение — из последней сборки", async () => {
    const s = setup("ut11", (q) => {
      if (q.fn) return undefined;
      const f = q.params.get("$filter") ?? "";
      if (q.base === "Catalog_Номенклатура")
        return [
          {
            Ref_Key: KIT,
            Description: "Комплект",
            ТипНоменклатуры: "Товар",
            IsFolder: false,
            DeletionMark: false,
          },
          {
            Ref_Key: COMP,
            Description: "Деталь",
            ТипНоменклатуры: "Товар",
            IsFolder: false,
            DeletionMark: false,
          },
        ].filter((r) => f.includes(r.Ref_Key));
      if (q.base === "Document_СборкаТоваров" && f.includes("Posted eq true"))
        return [
          { Number: "ЗВУТ-1", Date: "2026-11-12T10:00:00", СборкаПодДеятельность: "ПродажаОблагаетсяНДС" },
        ];
      return undefined;
    });
    const r = await s.call({ ...base, warehouse: undefined });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({
      ХозяйственнаяОперация: "СборкаТоваров",
      Статус: "СобраноРазобрано",
      Номенклатура_Key: KIT,
      Количество: 1,
      КоличествоУпаковок: 1,
      СборкаПодДеятельность: "ПродажаОблагаетсяНДС",
      Товары: [{ LineNumber: 1, Номенклатура_Key: COMP, Количество: 2, КоличествоУпаковок: 2 }],
    });
    const dis = await s.call({ ...base, warehouse: undefined, disassembly: true });
    expect(dis.isError).toBe(true);
    expect(dis.text).toContain("Разборку");
    expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
    expect(s.fake.violations).toEqual([]);
  });
});

// ─── Отказы, состав документа и сверка движений ──────────────────────────────

afterEach(() => vi.unstubAllGlobals());

const TOOL = "write.warehouse.create_assembly";
const ORG = "aaaaaaaa-0000-4000-8000-000000000206";
const W2 = "aaaaaaaa-0000-4000-8000-000000000207";
const DOC = "aaaaaaaa-0000-4000-8000-000000000208";
const CHAR_KIT = "aaaaaaaa-0000-4000-8000-000000000209";
const CHAR_PART = "aaaaaaaa-0000-4000-8000-000000000210";
const EXTRA = "aaaaaaaa-0000-4000-8000-000000000211";
const orgs = [{ Ref_Key: ORG, Description: "Ромашка" }];
const args = { kitRef: KIT, quantity: 2, components: [{ nomenclatureRef: COMP, quantity: 4 }] };

const retail = (over: Record<string, Row[]> = {}) =>
  mini1C("rtl30", {
    Catalog_Организации: orgs,
    Catalog_СтруктурныеЕдиницы: [
      { Ref_Key: W, Description: "Склад", ТипСтруктурнойЕдиницы: "Склад" },
      { Ref_Key: W2, Description: "Цех", ТипСтруктурнойЕдиницы: "Подразделение" },
    ],
    Catalog_Номенклатура: [
      { Ref_Key: KIT, Description: "Комплект", ТипНоменклатуры: "Запас", ЕдиницаИзмерения_Key: EMPTY },
      { Ref_Key: COMP, Description: "Деталь", ТипНоменклатуры: "Запас" },
    ],
    ...over,
  });

const goods = (extra: Row = {}) =>
  [KIT, COMP].map((ref, i) => ({
    Ref_Key: ref,
    Description: i ? "Деталь" : "Комплект",
    IsFolder: false,
    DeletionMark: false,
    ...extra,
  }));

describe("комплектация: отказы до записи и состав документа", () => {
  const refused = async (m: ReturnType<typeof mini1C>, over: Row, text: string) => {
    const r = await m.run(TOOL, { ...args, ...over });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(m.writes).toEqual([]);
  };

  it("Розница: склад обязателен; подразделение и неизвестный склад — отказ", async () => {
    await refused(retail(), {}, "Укажите warehouse");
    await refused(retail(), { warehouse: W2 }, "это подразделение");
    await refused(retail(), { warehouse: "Цех" }, "это подразделение");
    await refused(retail(), { warehouse: DOC }, "не найден");
  });

  it("Розница и Бухгалтерия: характеристики — отказ, а не молча без них", async () => {
    const part = { nomenclatureRef: COMP, quantity: 1, characteristicRef: CHAR_PART };
    await refused(retail(), { warehouse: W, components: [part] }, "арактеристик");
    const bp = mini1C("bp30", { Catalog_Организации: orgs, Catalog_Номенклатура: goods({ Услуга: false }) });
    await refused(bp, { kitCharacteristicRef: CHAR_KIT }, "арактеристик");
  });

  it("Розница: склад по Ref_Key, комментарий в документе, пустая единица не пишется", async () => {
    const m = retail();
    const r = await m.run(TOOL, { ...args, warehouse: W, comment: "заказ 5" });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    const body = m.writes[0]!.body;
    expect(body).toMatchObject({ СтруктурнаяЕдиница_Key: W, Комментарий: "заказ 5", Количество: 2 });
    expect(body).not.toHaveProperty("ЕдиницаИзмерения");
    expect((body["Запасы"] as Row[])[0]).not.toHaveProperty("ЕдиницаИзмерения");
  });

  it("Бухгалтерия: несколько складов без warehouse — отказ", async () => {
    const m = mini1C("bp30", {
      Catalog_Организации: orgs,
      Catalog_Склады: [
        { Ref_Key: W, Description: "Склад" },
        { Ref_Key: W2, Description: "Склад 2" },
      ],
    });
    await refused(m, {}, "в базе их несколько");
  });

  it("Бухгалтерия: группа, помеченный на удаление и услуга — отказ с их ссылками", async () => {
    for (const bad of [{ IsFolder: true }, { DeletionMark: true }, { Услуга: true }]) {
      const m = mini1C("bp30", {
        Catalog_Организации: orgs,
        Catalog_Склады: [{ Ref_Key: W, Description: "Склад" }],
        Catalog_Номенклатура: goods({ Услуга: false }).map((r) =>
          r.Ref_Key === COMP ? { ...r, ...bad } : r,
        ),
      });
      await refused(m, {}, `удаление: ${COMP}`);
    }
  });

  it("Бухгалтерия: счета учёта комплекта и комплектующего — из регистра счетов номенклатуры", async () => {
    const m = mini1C("bp30", {
      Catalog_Организации: orgs,
      Catalog_Склады: [{ Ref_Key: W, Description: "Склад" }],
      Catalog_Номенклатура: goods({ Услуга: false }),
      InformationRegister_СчетаУчетаНоменклатуры: [
        { Номенклатура_Key: KIT, СчетУчета_Key: EXTRA },
        { Номенклатура_Key: COMP, СчетУчета_Key: UNIT },
      ],
    });
    const r = await m.run(TOOL, { ...args, comment: "из регистра" });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(m.writes[0]!.body).toMatchObject({
      СчетУчета_Key: EXTRA,
      Комментарий: "из регистра",
      Комплектующие: [{ Номенклатура_Key: COMP, СчетУчета_Key: UNIT }],
    });
  });
});

const trade = (o: { onSave?: (set: string, body: Row) => Row; warehouses?: Row[] } = {}) =>
  mini1C(
    "ut11",
    {
      Catalog_Организации: orgs,
      Catalog_Склады: o.warehouses ?? [{ Ref_Key: W, Description: "Склад" }],
      Catalog_Номенклатура: goods({
        ТипНоменклатуры: "Товар",
        ИспользованиеХарактеристик: "ИндивидуальныеДляНоменклатуры",
      }),
      Catalog_ХарактеристикиНоменклатуры: [
        [CHAR_KIT, KIT, "Красный"],
        [CHAR_PART, COMP, "Малая"],
      ].map(([ref, owner, name]) => ({
        Ref_Key: ref,
        Description: name,
        DeletionMark: false,
        Owner: owner,
        Owner_Type: "StandardODATA.Catalog_Номенклатура",
      })),
    },
    {},
    o.onSave,
  );

const withCharacteristics = {
  ...args,
  kitCharacteristicRef: CHAR_KIT,
  components: [{ nomenclatureRef: COMP, quantity: 4, characteristicRef: CHAR_PART }],
};

describe("комплектация: Управление торговлей", () => {
  it("несколько складов без warehouse — отказ", async () => {
    const m = trade({
      warehouses: [
        { Ref_Key: W, Description: "Склад" },
        { Ref_Key: W2, Description: "Склад 2" },
      ],
    });
    const r = await m.run(TOOL, args);
    expect(r.text).toContain("Укажите warehouse — склад сборки");
    expect(m.writes).toEqual([]);
  });

  it("проведённых сборок нет — налогообложение не заполняется, и об этом сказано", async () => {
    const r = await trade().call(TOOL, args);
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.payload).not.toHaveProperty("СборкаПодДеятельность");
    expect(r.notes).toContain("нет проведённых сборок");
  });

  it("характеристики комплекта и комплектующего попадают в документ; потерянные 1С — названы", async () => {
    const kept = trade();
    const ok = await kept.run(TOOL, withCharacteristics);
    expect(ok.isError, ok.text.slice(0, 400)).toBeFalsy();
    expect(kept.writes[0]!.body).toMatchObject({
      Характеристика_Key: CHAR_KIT,
      Товары: [{ Характеристика_Key: CHAR_PART }],
    });
    expect(ok.notes).not.toContain("не сохранила");
    const lost = trade({
      onSave: (_, body) => ({
        ...body,
        Характеристика_Key: EMPTY,
        Товары: (body["Товары"] as Row[]).map((l) => ({ ...l, Характеристика_Key: EMPTY })),
      }),
    });
    const r = await lost.run(TOOL, withCharacteristics);
    expect(r.notes).toContain("не сохранила характеристику комплекта");
  });
});

/** Поддельная 1С с проведением: Post и Unpost меняют признак и версию, движения — из registers. */
function posting(schema: FakeSchema, set: string, doc: Row, register: string, movements: Row[]) {
  const stored: Row = { Ref_Key: DOC, Posted: false, DataVersion: "1", DeletionMark: false, ...doc };
  const m = mini1C(schema, { [set]: [stored] }, { [`${register}|${DOC}`]: movements });
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
    const action = /\/(Post|Unpost)\?/.exec(decodeURIComponent(String(input)))?.[1];
    if (!action) return inner(input, init);
    Object.assign(stored, { Posted: action === "Post", DataVersion: `${String(stored["DataVersion"])}+` });
    return new Response("", { status: 200 });
  });
  return (post = true) => m.run("write.document.post_document", { entitySet: set, ref: DOC, post });
}

describe("комплектация: сверка склада после проведения", () => {
  const UNF_SET = "Document_КомплектацияЗапасов";
  const UNF_REG = "AccumulationRegister_ЗапасыНаСкладах";
  const unfDoc = (kind: string) => ({
    ВидОперации: kind,
    Номенклатура_Key: KIT,
    Количество: 1.5,
    Запасы: [{ LineNumber: "1", Номенклатура_Key: COMP, Количество: 3 }],
  });
  const stock = (type: string, item: string, qty: number) => ({
    RecordType: type,
    Номенклатура_Key: item,
    Количество: qty,
    Active: true,
  });

  it("Розница, сборка: комплект пришёл, детали ушли — сошлось", async () => {
    const run = posting("rtl30", UNF_SET, unfDoc("Сборка"), UNF_REG, [
      stock("Receipt", KIT, 1.5),
      stock("Expense", COMP, 3),
      { ...stock("Receipt", EXTRA, 9), Active: false },
    ]);
    const r = await run();
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc).toMatchObject({ movementsVerified: true, movements: { found: 2 } });
  });

  it("Розница, разборка: знаки обратные — движения сборки не проходят", async () => {
    const run = posting("rtl30", UNF_SET, unfDoc("Разборка"), UNF_REG, [
      stock("Receipt", KIT, 1.5),
      stock("Expense", COMP, 3),
    ]);
    const r = await run();
    expect(r.sc).toMatchObject({ movementsVerified: false, verified: false });
    expect((r.sc["movements"] as { mismatches: string[] }).mismatches).toEqual([
      `${KIT}: в регистре 1.5, в документе -1.5`,
      `${COMP}: в регистре -3, в документе 3`,
    ]);
    expect(r.sc["note"]).toContain("движения по складу не совпали");
  });

  it("Розница: чужое движение в регистре названо; отмена проведения с остатком записей — не сошлось", async () => {
    const extra = posting("rtl30", UNF_SET, unfDoc("Сборка"), UNF_REG, [
      stock("Receipt", KIT, 1.5),
      stock("Expense", COMP, 3),
      stock("Expense", EXTRA, 2),
    ]);
    expect((await extra()).sc["movements"]).toMatchObject({
      mismatches: [`${EXTRA}: лишнее движение -2`],
    });
    const left = posting("rtl30", UNF_SET, unfDoc("Сборка"), UNF_REG, [stock("Receipt", KIT, 1.5)]);
    const r = await left(false);
    expect(r.sc).toMatchObject({ movementsVerified: false });
    expect(r.sc["note"]).toContain("Проведение отменено");
    const clean = posting("rtl30", UNF_SET, unfDoc("Сборка"), UNF_REG, []);
    expect((await clean(false)).sc).toMatchObject({ movementsVerified: true });
  });

  const TRADE_SET = "Document_СборкаТоваров";
  const TRADE_REG = "AccumulationRegister_ТоварыНаСкладах";
  const tradeDoc = {
    Номенклатура_Key: KIT,
    Характеристика_Key: CHAR_KIT,
    Количество: 2,
    Товары: [{ LineNumber: "1", Номенклатура_Key: KIT, Характеристика_Key: CHAR_PART, Количество: 2 }],
  };
  const goodsMove = (type: string, characteristic: string, qty: number) => ({
    RecordType: type,
    Номенклатура_Key: KIT,
    Характеристика_Key: characteristic,
    ВНаличии: qty,
  });

  it("УТ: приход и расход разных характеристик одного товара не складываются", async () => {
    const ok = posting("ut11", TRADE_SET, tradeDoc, TRADE_REG, [
      goodsMove("Receipt", CHAR_KIT, 2),
      goodsMove("Expense", CHAR_PART, 2),
    ]);
    const r = await ok();
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc).toMatchObject({ movementsVerified: true });
    const swapped = posting("ut11", TRADE_SET, tradeDoc, TRADE_REG, [
      goodsMove("Receipt", CHAR_PART, 2),
      goodsMove("Expense", CHAR_KIT, 2),
    ]);
    const bad = await swapped();
    expect(bad.sc).toMatchObject({ movementsVerified: false, verified: false });
    expect((bad.sc["movements"] as { mismatches: string[] }).mismatches).toHaveLength(2);
  });

  it("УТ: нет движений после проведения — не сошлось; после отмены их и не должно быть", async () => {
    const empty = posting("ut11", TRADE_SET, tradeDoc, TRADE_REG, []);
    expect((await empty()).sc).toMatchObject({ movementsVerified: false, movements: { found: 0 } });
    expect((await empty(false)).sc).toMatchObject({ movementsVerified: true });
    const left = posting("ut11", TRADE_SET, tradeDoc, TRADE_REG, [goodsMove("Receipt", CHAR_KIT, 2)]);
    expect((await left(false)).sc["note"]).toContain("движения документа остались");
  });
});
