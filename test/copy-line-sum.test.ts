import { afterEach, describe, expect, it, vi } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/**
 * Копия документа Бухгалтерии с новым количеством или ценой: сумма строки, НДС и сумма документа — по новым значениям, как
 * в УТ, Рознице и в update_document_lines. Раньше строка 5 × 120 записывалась с прежней суммой 120.
 */
afterEach(() => vi.unstubAllGlobals());

type Row = Record<string, unknown>;
const INVOICE = "Document_СчетНаОплатуПокупателю";
const goods = { LineNumber: "1", Номенклатура: id, СтавкаНДС: "НДС20" };

async function copy(row: Row, fields: Row, header: Row = {}) {
  const source = {
    Ref_Key: id,
    Date: "2026-11-01T00:00:00",
    Организация_Key: id,
    СуммаВключаетНДС: true,
    СуммаДокумента: Number(row["Сумма"]) - Number(row["СуммаСкидки"] ?? 0) + 50,
    ...header,
    Товары: [
      { ...goods, ...row },
      { ...goods, LineNumber: "2", Количество: 1, Цена: 50, Сумма: 50, СуммаНДС: 8.33 },
    ],
  };
  const { result, violations } = await callTool(
    "write.document.copy_document",
    { entitySet: INVOICE, ref: id, lines: [{ lineNumber: 1, fields }] },
    (q) => (q.base === INVOICE ? [source] : undefined),
  );
  expect(result.isError, result.content?.[0]?.text).toBeFalsy();
  expect(violations).toEqual([]);
  const payload = (result.structuredContent as { payload: Row }).payload;
  const [first, second] = payload["Товары"] as Row[];
  expect(second).toMatchObject({ Сумма: 50, СуммаНДС: 8.33 });
  return { line: first!, total: payload["СуммаДокумента"] };
}

const plain = { Количество: 1, Цена: 120, Сумма: 120, СуммаНДС: 20 };

describe("copy_document в Бухгалтерии: сумма строки не задана", () => {
  it.each([
    ["количество", { Количество: 5 }, { Количество: 5, Цена: 120, Сумма: 600, СуммаНДС: 100 }, 650],
    ["цена", { Цена: 180 }, { Количество: 1, Цена: 180, Сумма: 180, СуммаНДС: 30 }, 230],
    ["то и другое, строкой", { Количество: "2", Цена: "60.3" }, { Сумма: 120.6, СуммаНДС: 20.1 }, 170.6],
  ])("%s — сумма, НДС и итог по новым", async (_, fields, line, total) => {
    const r = await copy(plain, fields);
    expect(r.line).toMatchObject(line);
    expect(r.total).toBe(total);
  });

  it("НДС сверху — входит в сумму документа", async () => {
    const r = await copy({ ...plain, СуммаНДС: 24 }, { Количество: 2 }, { СуммаВключаетНДС: false });
    expect(r.line).toMatchObject({ Сумма: 240, СуммаНДС: 48 });
    expect(r.total).toBe(346.33);
  });

  it("скидка и сумма, не равная количеству × цене, — пропорционально", async () => {
    const discount = await copy({ ...plain, СуммаСкидки: 12 }, { Количество: 5 });
    expect(discount.line).toMatchObject({ Сумма: 600, СуммаСкидки: 60, СуммаНДС: 90 });
    expect(discount.total).toBe(590);
    expect((await copy({ ...plain, Сумма: 108 }, { Количество: 5 })).line).toMatchObject({ Сумма: 540 });
  });
});

it("расчётная ставка — налог пропорционально, а не ноль", async () => {
  const r = await copy(
    { Количество: 2, Цена: 60, Сумма: 120, СтавкаНДС: "НДС20_120", СуммаНДС: 20 },
    { Количество: 4 },
  );
  expect(r.line).toMatchObject({ Сумма: 240, СуммаНДС: 40 });
});

describe("что остаётся прежним", () => {
  it("переданы прежние количество и цена — НДС, поправленный бухгалтером, не пересчитывается", async () => {
    const r = await copy({ ...plain, СуммаНДС: 19.99 }, { Количество: 1, Цена: 120 });
    expect(r.line).toMatchObject({ Сумма: 120, СуммаНДС: 19.99 });
  });

  it("сумма задана явно — как задана", async () => {
    const r = await copy(plain, { Количество: 4.3, Сумма: 500 });
    expect(r.line).toMatchObject({ Количество: 4.3, Сумма: 500 });
    expect(r.total).toBe(550);
  });

  it("услуга одной суммой, без цены: сумма не обнуляется", async () => {
    const r = await copy({ Количество: 1, Цена: 0, Сумма: 1000, СуммаНДС: 166.67 }, { Количество: 2 });
    expect(r.line).toMatchObject({ Количество: 2, Сумма: 1000, СуммаНДС: 166.67 });
    expect(r.total).toBe(1050);
  });

  it("правка только содержания суммы не трогает", async () => {
    const r = await copy({ ...plain, Сумма: 108, СуммаНДС: 18 }, { Содержание: "за июль" });
    expect(r.line).toMatchObject({ Содержание: "за июль", Сумма: 108, СуммаНДС: 18 });
    expect(r.total).toBe(158);
  });
});
