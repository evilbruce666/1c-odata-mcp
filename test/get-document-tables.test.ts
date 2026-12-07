import { afterEach, describe, expect, it, vi } from "vitest";
import { callTool } from "./helpers/call-tool.js";

/**
 * Длинная табличная часть: документ цен на сотни строк не помещается в ответ. Раньше общая обрезка отдавала часть строк
 * с «продолжения нет» (бот: 122 из 367); теперь — nextOffset в truncatedLists и чтение по страницам через table.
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
  it("без table — самый длинный список срезан с nextOffset; дочитка через table — все строки без пропусков и повторов", async () => {
    const { result } = await callTool("read.document.get_document", { entitySet: SET, ref: REF }, data());
    expect(result.isError).toBeFalsy();
    const s = result.structuredContent!;
    expect(s).toMatchObject({ listField: "Товары", offset: 0, truncated: true });
    expect(s["nextOffset"]).toBe(s["returned"]);
    expect(s["returned"]).toBeGreaterThan(0);
    expect(s["returned"]).toBeLessThan(LINES);
    expect(s["ВидыЦен"]).toHaveLength(1);
    expect(s["Number"]).toBe("00-000001");
    expect(String(s["note"])).toContain("table=");
    expect(String(s["note"])).not.toContain("продолжения нет");
    expect(s["omittedBinary"]).toEqual(["Файл_Base64Data"]);
    // Строки 1С пришли в обратном порядке: показаны первые по LineNumber, и дочитка начинается ровно со следующей.
    const seen = (s["Товары"] as Array<{ LineNumber: string }>).map((r) => Number(r.LineNumber));
    let offset: number | undefined = s["nextOffset"] as number;
    for (let calls = 0; offset !== undefined && calls < 20; calls++) {
      const page = (
        await callTool(
          "read.document.get_document",
          { entitySet: SET, ref: REF, table: "Товары", offset, limit: 1000 },
          data(),
        )
      ).result.structuredContent!;
      seen.push(...(page["rows"] as Array<{ LineNumber: string }>).map((r) => Number(r.LineNumber)));
      offset = page["nextOffset"] as number | undefined;
    }
    expect(seen).toEqual(Array.from({ length: LINES }, (_, i) => i + 1));
  });

  it("документ от 45 до 50 тыс. знаков приходит целиком, как раньше: срез — только на общем пределе ответа", async () => {
    const size = (n: number) => JSON.stringify(doc(n), null, 2).length;
    let n = 1;
    while (size(n) < 46_500) n++;
    expect(size(n)).toBeLessThan(49_000);
    const { result } = await callTool("read.document.get_document", { entitySet: SET, ref: REF }, data(n));
    const s = result.structuredContent!;
    expect(s).not.toHaveProperty("truncatedLists");
    expect((s["Товары"] as unknown[]).length).toBe(n);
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

  it("вторая длинная табличная часть — в truncatedLists с nextOffset и дочитывается так же", async () => {
    const two = () => {
      const d = doc();
      return {
        ...d,
        ВидыЦен: Array.from({ length: 300 }, (_, i) => ({
          Ref_Key: REF,
          LineNumber: String(300 - i),
          ВидЦены_Key: item(9000 + 300 - i),
          Комментарий: "x".repeat(60),
        })),
      };
    };
    const twoData = (q: { base: string }) => (q.base === SET ? [two()] : undefined);
    const s = (await callTool("read.document.get_document", { entitySet: SET, ref: REF }, twoData)).result
      .structuredContent!;
    const cut = (s["truncatedLists"] as Array<{ path: string; returned: number; nextOffset?: number }>).find(
      (c) => c.path === "ВидыЦен",
    )!;
    expect(cut.nextOffset).toBe(cut.returned);
    expect(String(s["note"])).not.toContain("продолжения нет");
    expect(String(s["note"])).toContain(`table=ВидыЦен и offset=${cut.nextOffset}`);
    const seen = (s["ВидыЦен"] as Array<{ LineNumber: string }>).map((r) => Number(r.LineNumber));
    let offset: number | undefined = cut.nextOffset;
    for (let calls = 0; offset !== undefined && calls < 20; calls++) {
      const page = (
        await callTool(
          "read.document.get_document",
          { entitySet: SET, ref: REF, table: "ВидыЦен", offset, limit: 1000 },
          twoData,
        )
      ).result.structuredContent!;
      seen.push(...(page["rows"] as Array<{ LineNumber: string }>).map((r) => Number(r.LineNumber)));
      offset = page["nextOffset"] as number | undefined;
    }
    expect(seen).toEqual(Array.from({ length: 300 }, (_, i) => i + 1));
  });

  it("offset без table — отказ с подсказкой, а не та же первая страница; 1С не читается", async () => {
    const { result, queries } = await callTool(
      "read.document.get_document",
      { entitySet: SET, ref: REF, offset: 184 },
      data(),
    );
    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.content)).toContain("table");
    expect(queries).toHaveLength(0);
  });

  it("короткий документ — как раньше, без среза", async () => {
    const { result } = await callTool("read.document.get_document", { entitySet: SET, ref: REF }, data(3));
    expect(result.structuredContent).not.toHaveProperty("truncatedLists");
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
