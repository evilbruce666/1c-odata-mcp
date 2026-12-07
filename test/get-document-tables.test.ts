import { afterEach, describe, expect, it, vi } from "vitest";
import { callTool } from "./helpers/call-tool.js";

/**
 * Длинная табличная часть: документ цен на сотни строк не помещается в ответ. Раньше общая обрезка отдавала часть строк
 * с «продолжения нет» (бот: 122 из 367); теперь — tableParts с nextOffset и чтение по страницам через table.
 */
const SET = "Document_УстановкаЦенНоменклатуры";
const REF = "22222222-2222-4222-8222-222222222222";
const item = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, "0")}`;
const LINES = 367;
const doc = (lines = LINES) => ({
  Ref_Key: REF,
  Number: "00-000001",
  Комментарий: "Синтетический документ цен",
  // Строки не по порядку: страница идёт по LineNumber, как в 1С.
  Товары: Array.from({ length: lines }, (_, i) => lines - i).map((n) => ({
    Ref_Key: REF,
    LineNumber: String(n),
    Номенклатура_Key: item(n),
    ВидЦены_Key: item(9000),
    Цена: 100 + n,
    Упаковка_Key: "00000000-0000-0000-0000-000000000000",
    ПроцентСкидки: 0,
    НоваяЦенаПредварительныйРасчет: 0,
  })),
  ВидыЦен: [{ Ref_Key: REF, LineNumber: "1", ВидЦены_Key: item(9000) }],
  // Двоичное поле: его имя уходит в omittedBinary — список строк, а не табличная часть.
  Файл_Base64Data: "QUJD",
});
const data = (lines?: number) => (q: { base: string }) => (q.base === SET ? [doc(lines)] : undefined);

afterEach(() => vi.unstubAllGlobals());

describe("get_document: длинная табличная часть", () => {
  it("без table — короткие части целиком, длинная срезана с nextOffset в tableParts, ответ в пределе", async () => {
    const { result } = await callTool("read.document.get_document", { entitySet: SET, ref: REF }, data());
    expect(result.isError).toBeFalsy();
    const s = result.structuredContent!;
    const parts = s["tableParts"] as Array<{
      name: string;
      total: number;
      returned: number;
      nextOffset?: number;
    }>;
    const goods = parts.find((p) => p.name === "Товары")!;
    expect(goods.total).toBe(LINES);
    expect(goods.returned).toBeGreaterThan(0);
    expect(goods.returned).toBeLessThan(LINES);
    expect(goods.nextOffset).toBe(goods.returned);
    expect(parts.find((p) => p.name === "ВидыЦен")).toMatchObject({ total: 1, returned: 1 });
    expect(parts.map((p) => p.name)).toEqual(["ВидыЦен", "Товары"]);
    expect(s["omittedBinary"]).toEqual(["Файл_Base64Data"]);
    expect((s["Товары"] as unknown[]).length).toBe(goods.returned);
    expect(s["Number"]).toBe("00-000001");
    expect(String(s["note"])).toContain("table=");
    // Общая обрезка не вмешалась: иначе было бы «продолжения нет».
    expect(s).not.toHaveProperty("truncatedLists");
  });

  it("с table — все строки по страницам, без пропусков и повторов, по LineNumber", async () => {
    const seen: number[] = [];
    let offset: number | undefined = 0;
    let calls = 0;
    while (offset !== undefined && calls++ < 20) {
      const { result } = await callTool(
        "read.document.get_document",
        { entitySet: SET, ref: REF, table: "товары", offset, limit: 150 },
        data(),
      );
      expect(result.isError).toBeFalsy();
      const s = result.structuredContent!;
      expect(s).toMatchObject({ table: "Товары", count: LINES, offset });
      seen.push(...(s["rows"] as Array<{ LineNumber: string }>).map((r) => Number(r.LineNumber)));
      offset = s["nextOffset"] as number | undefined;
    }
    expect(seen).toEqual(Array.from({ length: LINES }, (_, i) => i + 1));
  });

  it("короткий документ — как раньше, без tableParts", async () => {
    const { result } = await callTool("read.document.get_document", { entitySet: SET, ref: REF }, data(3));
    expect(result.structuredContent).not.toHaveProperty("tableParts");
    expect((result.structuredContent!["Товары"] as unknown[]).length).toBe(3);
  });

  it("неизвестная табличная часть — отказ со списком имеющихся", async () => {
    const { result } = await callTool(
      "read.document.get_document",
      { entitySet: SET, ref: REF, table: "Услуги" },
      data(3),
    );
    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.content)).toContain("Товары, ВидыЦен");
  });
});
