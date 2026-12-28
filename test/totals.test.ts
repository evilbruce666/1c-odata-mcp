import { describe, it, expect } from "vitest";
import { type GoodsLine } from "../src/tools/write-core.js";
import { carriedRowFields, sectionRows } from "../src/tools/write.js";
import { documentTotal, round2, vatAmount, withVat } from "../src/odata/money.js";

const line = (over: Partial<GoodsLine> = {}): GoodsLine => ({
  nomenclatureRef: "nom-1",
  quantity: 2,
  price: 100,
  vatRate: "НДС20",
  ...over,
});

/** Строка документа, какой её отдаёт 1С: с уже посчитанным налогом. */
const sourceRow = (over: Record<string, unknown> = {}): Record<string, unknown> => ({
  LineNumber: 1,
  Номенклатура_Key: "nom-1",
  Количество: 2,
  Цена: 100,
  Сумма: 200,
  СтавкаНДС: "НДС20",
  СуммаНДС: 33.33,
  ...over,
});

describe("sectionRows", () => {
  it("отдаёт строки заполненной табличной части", () => {
    const doc = { Товары: [sourceRow()], Услуги: [] };
    expect(sectionRows(doc, "Товары")).toHaveLength(1);
  });

  it("пустая или отсутствующая ТЧ — пустой массив, а не падение", () => {
    expect(sectionRows({}, "Услуги")).toEqual([]);
    expect(sectionRows({ Услуги: [] }, "Услуги")).toEqual([]);
  });
});

describe("деньги документа Бухгалтерии", () => {
  it("копейка округляется вверх с половины, двоичная дробь не мешает", () => {
    expect([1.005, 0.505, 8.575, 0.015].map(round2)).toEqual([1.01, 0.51, 8.58, 0.02]);
    expect(vatAmount(0.09, 20, true)).toBe(0.02);
    expect(vatAmount(3.03, 20, true)).toBe(0.51);
    expect(vatAmount(100, 20, false)).toBe(20);
    expect(vatAmount(100, 0, false)).toBe(0);
  });

  it("сумма налога: пустая и нулевая считаются, заполненная и расчётная ставка — не трогаются", () => {
    const rows = [
      { Сумма: 120, СтавкаНДС: "НДС20" },
      { Сумма: 120, СтавкаНДС: "НДС20", СуммаНДС: 0 },
      { Сумма: 120, СтавкаНДС: "НДС20", СуммаНДС: 19.99 },
      { Сумма: 120, СтавкаНДС: "БезНДС" },
      { Сумма: 120, СтавкаНДС: "НДС20_120" },
      { Количество: 1 },
    ];
    expect(withVat(rows, true).map((r) => r["СуммаНДС"])).toEqual([
      20,
      20,
      19.99,
      undefined,
      undefined,
      undefined,
    ]);
    expect(withVat(rows, false)[0]!["СуммаНДС"]).toBe(24);
  });

  it("сумма документа: налог сверху прибавляется, в том числе — нет; суммы строками и пустые строки складываются", () => {
    const rows = [{ Сумма: "150.50", СуммаНДС: 30.1 }, { Сумма: 49.5 }, {}];
    expect(documentTotal(rows, true)).toBe(200);
    expect(documentTotal(rows, false)).toBe(230.1);
    expect(documentTotal([], false)).toBe(0);
  });
});

describe("carriedRowFields — перенос суммы НДС", () => {
  it("количество/цена/ставка не менялись — прежний налог сохраняется", () => {
    const carried = carriedRowFields(line({ source: sourceRow() }));
    expect(carried["СуммаНДС"]).toBe(33.33);
  });

  it("изменилось количество — налог не переносим, он посчитан на старое", () => {
    const carried = carriedRowFields(line({ quantity: 5, source: sourceRow() }));
    expect(carried["СуммаНДС"]).toBeUndefined();
  });

  it("изменилась цена — налог не переносим", () => {
    const carried = carriedRowFields(line({ price: 999, source: sourceRow() }));
    expect(carried["СуммаНДС"]).toBeUndefined();
  });

  it("изменилась ставка — налог не переносим", () => {
    const carried = carriedRowFields(line({ vatRate: "БезНДС", source: sourceRow() }));
    expect(carried["СуммаНДС"]).toBeUndefined();
  });

  it("у новой строки (без исходной) налога нет", () => {
    expect(carriedRowFields(line())["СуммаНДС"]).toBeUndefined();
  });

  it("в исходной строке была скидка — налог не переносим: он не от нашей суммы", () => {
    // Сумму строки мы считаем как 2×100=200, а в 1С она была 180 (ручная скидка),
    // поэтому прежние 30 рублей налога к пересчитанной сумме не относятся.
    const carried = carriedRowFields(line({ source: sourceRow({ Сумма: 180, СуммаНДС: 30 }) }));
    expect(carried["СуммаНДС"]).toBeUndefined();
  });

  it("пересчитываемые поля по-прежнему отбрасываются", () => {
    const carried = carriedRowFields(line({ source: sourceRow({ СуммаСНДС: 200 }) }));
    expect(carried["Сумма"]).toBeUndefined();
    expect(carried["LineNumber"]).toBeUndefined();
    expect(carried["СуммаСНДС"]).toBeUndefined();
  });
});
