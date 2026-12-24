import { afterEach, describe, expect, it, vi } from "vitest";
import { snapshotConnection, snapshotTools, SNAPSHOT_REF as REF } from "./helpers/metadata-snapshot.js";

const SET = "Document_РеализацияТоваровУслуг";
const NOM = "aaaaaaaa-0000-4000-8000-000000000001";
const row = (n: number) => ({
  LineNumber: String(n),
  Ref_Key: REF,
  Номенклатура_Key: NOM,
  Содержание: `Своя услуга ${n}`,
  Количество: 1,
  Цена: 1000,
  Сумма: 1000,
  СтавкаНДС: "БезНДС",
});
const agent = { ...row(1), Содержание: "Услуга комитента", Цена: 5000, Сумма: 5000, Контрагент_Key: REF };
const line = { nomenclatureRef: NOM, quantity: 1, price: 1200, vatRate: "БезНДС" };

/** Предпросмотр правки документа, где услуги комитентов на 5000 и own собственных строк по 1000. */
async function preview(tool: string, own: number, args: Record<string, unknown>) {
  const conn = snapshotConnection({ ODATA_WRITABLE: "true" });
  vi.spyOn(conn.client, "getEntity").mockResolvedValue({
    Ref_Key: REF,
    Организация_Key: REF,
    Posted: false,
    ВидОперации: "Услуги",
    СуммаДокумента: 5000 + own * 1000,
    Товары: [],
    Услуги: Array.from({ length: own }, (_, i) => row(i + 1)),
    АгентскиеУслуги: [agent],
  } as never);
  const patch = vi.spyOn(conn.client, "patch").mockResolvedValue({} as never);
  const result = (await snapshotTools(conn)[tool]!.handler(
    { entitySet: SET, ref: REF, confirm: false, ...args },
    {},
  )) as { isError?: boolean };
  expect(patch).not.toHaveBeenCalled();
  return { error: result.isError === true, text: JSON.stringify(result) };
}
const total = (text: string) => Number(/СуммаДокумента\\*":\s*([\d.]+)/.exec(text)?.[1]);

describe("агентские услуги входят в сумму документа при правке строк (Бухгалтерия)", () => {
  afterEach(() => vi.restoreAllMocks());

  it.each([
    ["замена строк", "write.document.update_document_lines", 1, { lines: [line] }, 6200],
    ["добавление строки", "write.document.add_document_line", 1, { line }, 7200],
    ["удаление строки", "write.document.remove_document_line", 2, { lineNumber: 2 }, 6000],
    [
      "копия с другой суммой строки",
      "write.document.copy_document",
      1,
      { lines: [{ lineNumber: 1, fields: { Цена: 1200, Сумма: 1200 } }] },
      6200,
    ],
    ["своя услуга к чисто агентской продаже", "write.document.add_document_line", 0, { line }, 6200],
  ])("%s", async (_name, tool, own, args, expected) => {
    const r = await preview(tool, own, args);
    expect(r.error).toBe(false);
    expect(total(r.text)).toBe(expected);
  });

  it("замена строк в чисто агентской продаже — отказ, а не молчаливое добавление своих услуг", async () => {
    const r = await preview("write.document.update_document_lines", 0, { lines: [line] });
    expect(r.error).toBe(true);
    expect(r.text).toContain("Агентские услуги");
  });
});
