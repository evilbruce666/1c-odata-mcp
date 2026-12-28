import { afterEach, describe, expect, it, vi } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import type { FakeQuery } from "./helpers/fake-1c.js";

/**
 * НДС в документах Бухгалтерии. 1С через OData налог строки не считает: до 1.8 строка со ставкой 20% сохранялась с
 * налогом 0, а при налоге сверху сумма документа была без него (живая БП 3.0, 28.12.2026). Тесты этого не видели:
 * ни один не смотрел на «СуммаНДС».
 */
const g = (n: number) => `11111111-1111-4111-8111-${String(n).padStart(12, "0")}`;
const line = { nomenclatureRef: g(1), quantity: 2, price: 100, vatRate: "НДС20" };
const cp = { counterpartyRef: g(2) };
type Row = Record<string, unknown>;

afterEach(() => vi.unstubAllGlobals());

const rowsOf = (payload: Row): Row[] =>
  ["Товары", "Услуги"].flatMap((t) => (payload[t] as Row[] | undefined) ?? []);

const CREATE: Array<[string, Row]> = [
  ["write.sales.create_invoice", { ...cp, lines: [line] }],
  ["write.sales.create_shipment", { ...cp, lines: [line] }],
  ["write.sales.create_act", { ...cp, lines: [line] }],
  ["write.sales.create_services_act", { ...cp, lines: [line], nomenclatureGroupRef: g(3) }],
  ["write.purchase.create_purchase", { ...cp, lines: [line] }],
  ["write.purchase.create_supplier_invoice", { ...cp, lines: [line] }],
  ["write.warehouse.create_return_from_customer", { ...cp, lines: [line] }],
  ["write.warehouse.create_return_to_supplier", { ...cp, lines: [line] }],
];

describe("создание: налог строки и сумма документа", () => {
  it.each(CREATE)("%s", async (tool, args) => {
    for (const [sumIncludesVat, vat, total] of [
      [true, 33.33, 200],
      [false, 40, 240],
    ] as const) {
      const { result } = await callTool(tool, { ...args, sumIncludesVat });
      expect(result.isError, JSON.stringify(result.content)).toBeFalsy();
      const payload = result.structuredContent!["payload"] as Row;
      expect(rowsOf(payload).map((r) => r["СуммаНДС"])).toEqual([vat]);
      expect(payload["СуммаДокумента"]).toBe(total);
      expect(payload["СуммаВключаетНДС"]).toBe(sumIncludesVat);
    }
  });

  it("без НДС сумма налога не добавляется", async () => {
    const { result } = await callTool("write.sales.create_shipment", {
      ...cp,
      sumIncludesVat: false,
      lines: [{ ...line, vatRate: "БезНДС" }],
    });
    const payload = result.structuredContent!["payload"] as Row;
    expect(rowsOf(payload)[0]).not.toHaveProperty("СуммаНДС");
    expect(payload["СуммаДокумента"]).toBe(200);
  });
});

describe("правка и копия: налог следует за суммой", () => {
  const SET = "Document_РеализацияТоваровУслуг";
  const old = {
    LineNumber: 1,
    Номенклатура_Key: g(1),
    Количество: 2,
    Цена: 100,
    Сумма: 200,
    СтавкаНДС: "НДС20",
    СуммаНДС: 40,
  };
  const doc =
    (row: Row = old) =>
    (q: FakeQuery) =>
      q.base === SET
        ? [
            {
              Ref_Key: g(9),
              Posted: false,
              СуммаВключаетНДС: false,
              СуммаДокумента: 240,
              Товары: [row],
              Услуги: [],
              АгентскиеУслуги: [],
            },
          ]
        : undefined;

  it("update_document_lines: новая цена — новый налог и сумма вместе с ним", async () => {
    const { result } = await callTool(
      "write.document.update_document_lines",
      { entitySet: SET, ref: g(9), lines: [{ ...line, price: 50 }] },
      doc(),
    );
    const fields = result.structuredContent!["fields"] as Row;
    expect((fields["Товары"] as Row[])[0]).toMatchObject({ Сумма: 100, СуммаНДС: 20 });
    expect(fields["СуммаДокумента"]).toBe(120);
  });

  it("copy_document: сменили сумму — налог пересчитан; сменили только содержание — прежний, даже поправленный", async () => {
    const copy = async (fields: Row, row?: Row) => {
      const { result } = await callTool(
        "write.document.copy_document",
        { entitySet: SET, ref: g(9), lines: [{ lineNumber: 1, fields }] },
        doc(row),
      );
      expect(result.isError, JSON.stringify(result.content)).toBeFalsy();
      const payload = result.structuredContent!["payload"] as Row;
      return [rowsOf(payload)[0]!["СуммаНДС"], payload["СуммаДокумента"]];
    };
    expect(await copy({ Количество: 1, Сумма: 100 })).toEqual([20, 120]);
    expect(await copy({ Содержание: "новое" }, { ...old, СуммаНДС: 39.99 })).toEqual([39.99, 239.99]);
    expect(await copy({ Сумма: 100, СуммаНДС: 19 })).toEqual([19, 119]);
  });

  it("copy_document без правки строк: нулевой налог образца не повторяется, заполненный не трогается", async () => {
    // Копия проверялась только с lines, а налог считался лишь в этой ветке (ревью 1.8).
    const copy = async (row: Row, head: Row = {}, more: Row = {}) => {
      const { result } = await callTool(
        "write.document.copy_document",
        { entitySet: SET, ref: g(9), date: "2026-12-01", ...more },
        (q) => doc(row)(q)?.map((d) => ({ ...d, ...head })),
      );
      expect(result.isError, JSON.stringify(result.content)).toBeFalsy();
      const payload = result.structuredContent!["payload"] as Row;
      return [rowsOf(payload).map((r) => r["СуммаНДС"]), payload["СуммаДокумента"]];
    };
    const zero = { ...old, СуммаНДС: 0 };
    expect(await copy(zero, { СуммаДокумента: 200 })).toEqual([[40], 240]);
    expect(await copy(zero, { СуммаДокумента: 200, СуммаВключаетНДС: true })).toEqual([[33.33], 200]);
    expect(await copy({ ...old, СуммаНДС: 39.99 }, { СуммаДокумента: 239.99 })).toEqual([[39.99], 239.99]);
    expect(await copy({ ...zero, СтавкаНДС: "БезНДС" }, { СуммаДокумента: 200 })).toEqual([[0], 200]);
    // Рядом строка без ставки, где поля налога нет вовсе.
    const { СуммаНДС: _no, СтавкаНДС: _rate, ...plain } = old;
    expect(await copy(zero, { СуммаДокумента: 400, Товары: [zero, { ...plain, LineNumber: 2 }] })).toEqual([
      [40, undefined],
      440,
    ]);
    // Правят услуги, а налога нет и в товарах: 200 + 40 и 50 + 10.
    expect(
      await copy(
        zero,
        { СуммаДокумента: 300, Услуги: [{ ...zero, Сумма: 100 }] },
        { lines: [{ lineNumber: 1, fields: { Количество: 1, Сумма: 50 } }] },
      ),
    ).toEqual([[40, 10], 300]);
    // Услуги комитентов: цикл сначала шёл только по товарам и услугам (ревью 1.8, второй раунд).
    const agent = { ...zero, Контрагент_Key: g(5) };
    const { result } = await callTool(
      "write.document.copy_document",
      { entitySet: SET, ref: g(9), date: "2026-12-01" },
      (q) => doc(zero)(q)?.map((d) => ({ ...d, СуммаДокумента: 400, АгентскиеУслуги: [agent] })),
    );
    const payload = result.structuredContent!["payload"] as Row;
    expect((payload["АгентскиеУслуги"] as Row[])[0]!["СуммаНДС"]).toBe(40);
    expect(payload["СуммаДокумента"]).toBe(480);
    // Признак сменили этим же вызовом.
    expect(await copy(zero, { СуммаДокумента: 200 }, { fields: { СуммаВключаетНДС: true } })).toEqual([
      [33.33],
      200,
    ]);
  });
});
