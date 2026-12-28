import { afterEach, describe, expect, it, vi } from "vitest";
import { callTool } from "./helpers/call-tool.js";

/**
 * Правка строк не меняет суммы строк, которых не касается. До 1.8 сумма каждой строки считалась заново как количество ×
 * цена: добавление строки снимало скидку с соседних, а услугу одной суммой (без цены или количества — так заведена
 * заметная часть строк услуг в рабочих базах) обнуляло. Тесты этого не видели: во всех примерах сумма равнялась
 * произведению, а единственный пример со скидкой закреплял пересчёт как верный.
 */
const g = (n: number) => `11111111-1111-4111-8111-${String(n).padStart(12, "0")}`;
type Row = Record<string, unknown>;
const SALE = "Document_РеализацияТоваровУслуг";
const RECEIPT = "Document_ПоступлениеТоваровУслуг";
const INVOICE = "Document_СчетНаОплатуПокупателю";

afterEach(() => vi.unstubAllGlobals());

const row = (n: number, over: Row): Row => ({
  LineNumber: n,
  Номенклатура_Key: g(n),
  Номенклатура: g(n),
  Количество: 2,
  Цена: 100,
  Сумма: 200,
  СтавкаНДС: "НДС20",
  СуммаНДС: 33.33,
  ...over,
});
const discounted = row(1, { Сумма: 180, СуммаНДС: 30 });
const lumpSum = row(2, { Количество: 0, Цена: 0, Сумма: 500, СуммаНДС: 83.33 });
const plain = row(3, {});

async function edit(
  tool: string,
  args: Row,
  set: string,
  section: "Товары" | "Услуги",
  rows: Row[],
  head: Row = {},
) {
  const doc = { Ref_Key: g(9), Posted: false, СуммаВключаетНДС: true, Товары: [], Услуги: [], ...head };
  const { result } = await callTool(tool, { entitySet: set, ref: g(9), ...args }, (q) =>
    q.base === set ? [{ ...doc, [section]: rows }] : undefined,
  );
  expect(result.isError, JSON.stringify(result.content)).toBeFalsy();
  const fields = result.structuredContent!["fields"] as Row;
  return {
    fields,
    sums: (fields[section] as Row[]).map((r) => [r["Сумма"], r["СуммаНДС"]]),
    total: fields["СуммаДокумента"],
    notes: result.structuredContent!["notes"],
  };
}
const fresh = { nomenclatureRef: g(4), quantity: 1, price: 60, vatRate: "НДС20" };

describe("строки, которых правка не касается", () => {
  it.each([
    [SALE, "Товары"],
    [SALE, "Услуги"],
    [RECEIPT, "Товары"],
    [RECEIPT, "Услуги"],
    [INVOICE, "Товары"],
  ] as const)("%s, %s: добавление и удаление сохраняют сумму и налог", async (set, section) => {
    const rows = [discounted, lumpSum, plain];
    const added = await edit("write.document.add_document_line", { line: fresh }, set, section, rows);
    expect(added.sums).toEqual([
      [180, 30],
      [500, 83.33],
      [200, 33.33],
      [60, 10],
    ]);
    expect(added.total).toBe(940);
    const removed = await edit("write.document.remove_document_line", { lineNumber: 3 }, set, section, rows);
    expect(removed.sums).toEqual([
      [180, 30],
      [500, 83.33],
    ]);
    expect(removed.total).toBe(680);
  });

  it("замена строк: те же количество и цена — прежняя сумма, новая цена — количество × цена", async () => {
    const same = { nomenclatureRef: g(1), quantity: 2, price: 100, vatRate: "НДС20" };
    const args = { lines: [same, { ...same, nomenclatureRef: g(3), price: 50 }] };
    const r = await edit("write.document.update_document_lines", args, SALE, "Товары", [discounted, plain]);
    expect(r.sums).toEqual([
      [180, 30],
      [100, 16.67],
    ]);
    // Сменилась только ставка: сумма прежняя, налог — от неё.
    const rate = await edit(
      "write.document.update_document_lines",
      { lines: [{ ...same, vatRate: "НДС10" }] },
      SALE,
      "Товары",
      [discounted],
    );
    expect(rate.sums).toEqual([[180, 16.36]]);
  });
});

/**
 * Счёт покупателю: «Сумма» строки — до скидки, скидка строки и скидка шапки отдельно, итог 1С считает сама: суммы −
 * скидки строк − скидка шапки (+ налог сверху). Проверено записью в живую БП 3.0 28.12.2026.
 */
describe("скидка в счёте", () => {
  const withDiscount = row(1, { ПроцентСкидки: 10, СуммаСкидки: 20, СуммаНДС: 30 });
  const lines = [{ nomenclatureRef: g(1), quantity: 4, price: 100, vatRate: "НДС20" }];

  it("новое количество: сумма до скидки, скидка пропорционально, налог — от суммы со скидкой", async () => {
    const run = (head: Row) =>
      edit("write.document.update_document_lines", { lines }, INVOICE, "Товары", [withDiscount], head);
    const r = await run({ СуммаСкидки: 5 });
    expect(r.sums).toEqual([[400, 60]]);
    expect((r.fields["Товары"] as Row[])[0]).toMatchObject({ ПроцентСкидки: 10, СуммаСкидки: 40 });
    expect(r.total).toBe(355);
    expect(r.fields).not.toHaveProperty("СуммаСкидки");
    const onTop = await run({ СуммаВключаетНДС: false });
    expect(onTop.sums).toEqual([[400, 72]]);
    expect(onTop.total).toBe(432);
  });

  it("замена, при которой скидка теряется (номенклатура повторяется), это называет", async () => {
    const notes = async (rows: Row[]) =>
      JSON.stringify(
        (await edit("write.document.update_document_lines", { lines }, INVOICE, "Товары", rows)).notes ?? "",
      );
    expect(await notes([withDiscount, { ...withDiscount, LineNumber: 2 }])).toContain("была скидка");
    // Сумма не равна произведению и без полей скидки, как в реализации.
    expect(
      await notes([discounted, { ...plain, Номенклатура_Key: g(1), Номенклатура: g(1), LineNumber: 2 }]),
    ).toContain("была скидка");
    expect(await notes([withDiscount])).not.toContain("была скидка");
  });

  it("добавление и удаление: итог, как его посчитает 1С", async () => {
    const add = await edit(
      "write.document.add_document_line",
      { line: fresh },
      INVOICE,
      "Товары",
      [withDiscount, plain],
      { СуммаСкидки: 5 },
    );
    expect(add.sums.slice(0, 2)).toEqual([
      [200, 30],
      [200, 33.33],
    ]);
    expect(add.total).toBe(435);
    const removed = await edit(
      "write.document.remove_document_line",
      { lineNumber: 1 },
      INVOICE,
      "Товары",
      [withDiscount, plain],
      { СуммаСкидки: 5 },
    );
    expect(removed.total).toBe(195);
  });
});
