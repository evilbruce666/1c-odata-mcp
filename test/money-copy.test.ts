import { describe, expect, it } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/** Копия денежного документа с новой суммой: строка расшифровки меняется вместе с шапкой, иначе по договору прошла бы прежняя. */
type Row = Record<string, unknown>;
const OUT = "Document_СписаниеСРасчетногоСчета";
const line = {
  Ref_Key: id,
  LineNumber: "1",
  ДоговорКонтрагента_Key: id,
  СуммаПлатежа: 120,
  СуммаВзаиморасчетов: 120,
  СтавкаНДС: "НДС20",
  СуммаНДС: 20,
};
const source = {
  Ref_Key: id,
  ВидОперации: "ОплатаПоставщику",
  Контрагент: id,
  ДоговорКонтрагента_Key: id,
  СуммаДокумента: 120,
  РасшифровкаПлатежа: [line],
};

async function copy(fields: Row, doc: Row = source, entitySet = OUT) {
  const { result, violations } = await callTool(
    "write.document.copy_document",
    { entitySet, ref: id, fields },
    (q) => (q.base === entitySet ? [doc] : undefined),
  );
  expect(violations).toEqual([]);
  const sc = (result.structuredContent ?? {}) as { payload?: Row; notes?: string[] };
  return {
    error: !!result.isError,
    text: result.content?.[0]?.text ?? "",
    payload: sc.payload,
    row: (sc.payload?.["РасшифровкаПлатежа"] as Row[] | undefined)?.[0],
    notes: (sc.notes ?? []).join("\n"),
  };
}

describe("копия оплаты с новой суммой", () => {
  it.each([600, "600"])("одна строка — сумма, взаиморасчёты и НДС по новой (%j)", async (sum) => {
    const r = await copy({ СуммаДокумента: sum });
    expect(r.error, r.text).toBe(false);
    expect(Number(r.payload!["СуммаДокумента"])).toBe(600);
    expect(r.row).toMatchObject({ СуммаПлатежа: 600, СуммаВзаиморасчетов: 600, СуммаНДС: 100 });
    expect(r.notes).toContain("изменена вместе с суммой документа");
    // Ссылка строки ведёт на образец: с ней копия осталась бы связанной с ним.
    expect(r.row).not.toHaveProperty("Ref_Key");
  });

  it("книга доходов и расходов: поле, равное прежней сумме, получает новую; поделённое — отказ", async () => {
    const IN = "Document_ПоступлениеНаРасчетныйСчет";
    const doc = { ...source, ВидОперации: "ОплатаПокупателя", Графа4_УСН: 120, Графа5_УСН: 120 };
    const r = await copy({ СуммаДокумента: 600 }, doc, IN);
    expect(r.payload).toMatchObject({ Графа4_УСН: 600, Графа5_УСН: 600 });
    const split = await copy({ СуммаДокумента: 600 }, { ...doc, Графа5_УСН: 70 }, IN);
    expect(split.error).toBe(true);
    expect(split.text).toContain("Графа5_УСН 70");
    const own = await copy({ СуммаДокумента: 600, Графа5_УСН: 300 }, { ...doc, Графа5_УСН: 70 }, IN);
    expect(own.payload).toMatchObject({ Графа4_УСН: 600, Графа5_УСН: 300 });
    const vat = { ...source, РасшифровкаПлатежа: [{ ...line, НДСУСН: 20 }] };
    expect((await copy({ СуммаДокумента: 600 }, vat)).row).toMatchObject({ СуммаНДС: 100, НДСУСН: 100 });
  });

  it("возврат и таблица с полем «Сумма» — отказ", async () => {
    for (const extra of [{ СуммаВозврата: 5 }, { ПеречислениеНДФЛ: [{ LineNumber: "1", Сумма: 120 }] }])
      expect((await copy({ СуммаДокумента: 600 }, { ...source, ...extra })).error).toBe(true);
  });

  it("НДС считается по ставке, без ошибки в копейку", async () => {
    const doc = {
      ...source,
      СуммаДокумента: 100,
      РасшифровкаПлатежа: [{ ...line, СуммаПлатежа: 100, СуммаНДС: 16.67 }],
    };
    expect((await copy({ СуммаДокумента: 200 }, doc)).row).toMatchObject({
      СуммаПлатежа: 200,
      СуммаНДС: 33.33,
    });
  });

  it("договор в валюте — взаиморасчёты пропорционально; пустые не заполняются", async () => {
    const usd = { ...source, РасшифровкаПлатежа: [{ ...line, СуммаВзаиморасчетов: 1.5 }] };
    expect((await copy({ СуммаДокумента: 240 }, usd)).row).toMatchObject({ СуммаВзаиморасчетов: 3 });
    const none = {
      ...source,
      РасшифровкаПлатежа: [{ ...line, СуммаВзаиморасчетов: 0, СтавкаНДС: "БезНДС", СуммаНДС: 0 }],
    };
    expect((await copy({ СуммаДокумента: 240 }, none)).row).toMatchObject({
      СуммаПлатежа: 240,
      СуммаВзаиморасчетов: 0,
      СуммаНДС: 0,
    });
  });

  it("сумму не меняли — строка прежняя, заметки нет", async () => {
    for (const fields of [{ Комментарий: "x" }, { СуммаДокумента: 120 }]) {
      const r = await copy(fields);
      expect({ Ref_Key: id, ...r.row }).toEqual(line);
      expect(r.notes).not.toContain("изменена вместе");
    }
  });

  it("без строк — только шапка", async () => {
    const r = await copy({ СуммаДокумента: 5 }, { ...source, РасшифровкаПлатежа: [] });
    expect(r.error, r.text).toBe(false);
    expect(r.payload).toMatchObject({ СуммаДокумента: 5, РасшифровкаПлатежа: [] });
  });

  it("платёжное поручение: НДС шапки по новой сумме, о назначении платежа — заметка", async () => {
    const PP = "Document_ПлатежноеПоручение";
    const doc = {
      Ref_Key: id,
      Контрагент: id,
      СуммаДокумента: 120,
      СтавкаНДС: "НДС20",
      СуммаНДС: 20,
      НазначениеПлатежа: "Оплата 120-00, в т.ч. НДС 20-00",
    };
    const r = await copy({ СуммаДокумента: 600 }, doc, PP);
    expect(r.payload).toMatchObject({ СуммаДокумента: 600, СуммаНДС: 100 });
    expect(r.notes).toContain("Назначение платежа — как в образце");
    for (const [fields, vat] of [
      [{ СуммаДокумента: 610, СтавкаНДС: "НДС22" }, 110],
      [{ СтавкаНДС: "НДС22" }, 21.64],
      [{ СуммаДокумента: 600, СтавкаНДС: "БезНДС" }, 0],
    ] as Array<[Row, number]>)
      expect((await copy(fields, doc, PP)).payload, JSON.stringify(fields)).toMatchObject({
        ...fields,
        СуммаНДС: vat,
      });
    const zero = await copy({ СуммаДокумента: 600 }, { ...doc, СуммаНДС: 0 }, PP);
    expect(zero.payload).toMatchObject({ СуммаНДС: 100 });
    expect((await copy({ СтавкаНДС: "НДС22_122" }, doc, PP)).text).toContain("НДС22_122");
    const own = await copy({ СуммаДокумента: 600, СуммаНДС: 7, НазначениеПлатежа: "x" }, doc, PP);
    expect(own.payload).toMatchObject({ СуммаНДС: 7, НазначениеПлатежа: "x" });
    expect(own.notes).not.toContain("Назначение платежа");
  });

  it.each([
    ["несколько строк", { РасшифровкаПлатежа: [line, { ...line, LineNumber: "2" }] }, 600, "строк 2"],
    ["комиссия", { СуммаУслуг: 3 }, 600, "СуммаУслуг"],
    [
      "ведомости",
      { ПеречислениеЗаработнойПлаты: [{ LineNumber: "1", СуммаКВыплате: 120 }] },
      600,
      "ПеречислениеЗаработнойПлаты",
    ],
    ["ноль", {}, 0, "больше нуля"],
    ["не число", {}, "много", "больше нуля"],
  ] as Array<[string, Row, unknown, string]>)("%s — отказ", async (_, extra, sum, text) => {
    const r = await copy({ СуммаДокумента: sum }, { ...source, ...extra });
    expect(r.error, r.text).toBe(true);
    expect(r.text).toContain(text);
    expect(r.text).toContain("Ничего не записано");
  });

  it("счёт и реализация не затронуты: сумма шапки — как задана", async () => {
    const SALE = "Document_СчетНаОплатуПокупателю";
    const doc = {
      Ref_Key: id,
      СуммаДокумента: 120,
      Товары: [{ LineNumber: "1", Количество: 1, Цена: 120, Сумма: 120 }],
    };
    expect((await copy({ СуммаДокумента: 7 }, doc, SALE)).payload).toMatchObject({
      СуммаДокумента: 7,
      Товары: [{ Сумма: 120 }],
    });
  });
});
