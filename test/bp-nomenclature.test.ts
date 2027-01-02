import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { callServer } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";

/** Бухгалтерия: вид, единица и ставка НДС новой позиции записываются; что записать нельзя — названо, а не пропущено. */

const g = (n: number) => `55555555-5555-4555-8555-${String(n).padStart(12, "0")}`;
const CATALOG: Record<string, Array<Record<string, unknown>>> = {
  Catalog_ВидыНоменклатуры: [
    { Ref_Key: g(1), Description: "Товары", Услуга: false },
    { Ref_Key: g(2), Description: "Услуги", Услуга: true },
  ],
  Catalog_КлассификаторЕдиницИзмерения: [
    { Ref_Key: g(3), Description: "кг", Code: "166" },
    { Ref_Key: g(4), Description: "шт", Code: "796" },
  ],
};

const setup = (hidden: string[] = []) =>
  fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-nom-")),
    },
    {
      hidden,
      data: (q) =>
        CATALOG[q.base]?.filter((r) =>
          Object.values(r).some((v) => q.params.get("$filter")?.includes(`'${String(v)}'`)),
        ),
    },
  );
const create = async (args: Record<string, unknown>, fake = setup()) => {
  const r = await callServer(fake.ctx, "write.catalog.create_nomenclature", { name: "Ластик", ...args });
  const text = (r.content ?? []).map((c) => c.text).join("\n");
  const sc = (r.structuredContent ?? {}) as {
    payload?: Record<string, unknown>;
    notes?: string[];
    operationId?: string;
  };
  return { error: !!r.isError, text, payload: sc.payload, notes: (sc.notes ?? []).join("\n"), sc, fake };
};

afterEach(() => vi.restoreAllMocks());

describe("create_nomenclature в Бухгалтерии: вид, единица и ставка НДС", () => {
  it("все три записываются и названы", async () => {
    const r = await create({ unit: "кг", vatRate: "10%", kind: "Товары" });
    expect(r.error, r.text).toBe(false);
    expect(r.payload).toEqual({
      Description: "Ластик",
      ВидНоменклатуры_Key: g(1),
      ЕдиницаИзмерения_Key: g(3),
      ВидСтавкиНДС: "Пониженная",
    });
    expect(r.notes).toMatch(/«Товары»[\s\S]*«кг»[\s\S]*«Пониженная»/);
    expect(r.fake.violations).toEqual([]);
  });

  it("подтверждение отправляет те же поля", async () => {
    const fake = setup();
    const post = vi.spyOn(fake.conn.client, "create");
    const args = { unit: "796", vatRate: "22%", kind: g(2) };
    const preview = await create(args, fake);
    const done = await create({ ...args, confirm: true, operationId: preview.sc.operationId }, fake);
    expect(done.error, done.text).toBe(false);
    expect(post.mock.calls[0]![1]).toMatchObject({
      Услуга: true,
      ВидНоменклатуры_Key: g(2),
      ЕдиницаИзмерения_Key: g(4),
      ВидСтавкиНДС: "Общая",
    });
    expect(fake.violations).toEqual([]);
  });

  it.each([
    ["22%", "Общая"],
    ["НДС22", "Общая"],
    ["20 %", "Общая"],
    ["10", "Пониженная"],
    ["0%", "Нулевая"],
    ["Без НДС", "БезНДС"],
    ["БезНДС", "БезНДС"],
    ["7%", "ОбщаяУСН"],
    ["НДС5", "ПониженнаяУСН"],
    ["ОбщаяУСН", "ОбщаяУСН"],
  ])("ставка «%s» — вид «%s»", async (vatRate, kind) => {
    expect((await create({ vatRate })).payload).toEqual({ Description: "Ластик", ВидСтавкиНДС: kind });
  });

  it("«20%» — тот же вид, что «22%»: ответ называет процент", async () => {
    expect((await create({ vatRate: "20%" })).notes).toContain("22%, в документах до 2026 года — 20%");
  });

  it("не передано — не записывается и заметок нет", async () => {
    const r = await create({ article: "ЛС-5", isService: true });
    expect(r.payload).toEqual({ Description: "Ластик", Артикул: "ЛС-5", Услуга: true });
    expect(r.notes).toBe("");
  });

  it("вид услуг делает позицию услугой; услуга с видом товаров — отказ", async () => {
    const service = await create({ kind: "Услуги" });
    expect(service.payload).toMatchObject({ Услуга: true });
    expect(service.notes).toContain("поэтому позиция — услуга");
    const clash = await create({ kind: "Товары", isService: true });
    expect(clash.error).toBe(true);
    expect(clash.text).toContain("не услуги");
  });

  it.each([
    [{ unit: "бочка" }, "Единица измерения «бочка» не найдена"],
    [{ kind: "Нет такого" }, "не найден"],
    [{ vatRate: "18%" }, "не распознана"],
    [{ vatRate: "10/110" }, "не распознана"],
    [{ vatRate: "constructor" }, "не распознана"],
    [{ vatRate: "__proto__" }, "не распознана"],
  ])("неизвестное значение %j — отказ до записи", async (args, text) => {
    const r = await create(args);
    expect(r.error).toBe(true);
    expect(r.text).toContain(text);
    expect(r.text).toContain("Ничего не создано");
  });

  it("справочник не опубликован — позиция создаётся, поле названо", async () => {
    const fake = setup(["Catalog_КлассификаторЕдиницИзмерения", "Catalog_ВидыНоменклатуры"]);
    const r = await create({ unit: "кг", kind: "Товары", vatRate: "22%" }, fake);
    expect(r.error, r.text).toBe(false);
    expect(r.payload).toEqual({ Description: "Ластик", ВидСтавкиНДС: "Общая" });
    expect(r.notes).toMatch(/Не применены: kind [\s\S]*unit /);
  });
});
