import { afterEach, describe, expect, it, vi } from "vitest";
import { callServer, callTool, type ToolResult } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";
import { bp30Metadata, CREATE_CASES, SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/**
 * Название вместо Ref_Key («Ручка» в nomenclatureRef): отказ уже в предпросмотре, у всех инструментов записи. Раньше
 * предпросмотр показывал такой документ как готовый к записи.
 */

const text = (r: ToolResult) => r.content?.[0]?.text ?? "";
const DOC = "Document_РеализацияТоваровУслуг";
const line = { nomenclatureRef: id, quantity: 1, price: 10 };
type Args = Record<string, unknown>;

afterEach(() => vi.unstubAllGlobals());

describe("не GUID в ссылочном поле — отказ в предпросмотре", () => {
  const withLines = CREATE_CASES.filter(([, a]) => Array.isArray(a["lines"]));
  it.each(withLines)("%s: номенклатура строки", async (name, args) => {
    const good = (args["lines"] as Args[])[0]!;
    const { result } = await callTool(name, {
      ...args,
      lines: [good, { ...good, nomenclatureRef: "Ручка" }],
    });
    expect(result.isError, text(result)).toBe(true);
    expect(text(result)).toContain("строка 2: Номенклатура — «Ручка», а нужен Ref_Key (GUID)");
    expect(text(result)).toContain("Ничего не записано");
  });

  it.each([
    [
      "write.money.create_payout_order",
      { amount: 1, counterpartyRef: "Ромашка", number: "1", purposeText: "x", recipientText: "x" },
      "Контрагент — «Ромашка»",
    ],
    [
      "write.money.create_cash_receipt",
      { operationKind: "ОплатаПокупателя", amount: 1, counterpartyRef: id, cashRef: "Касса" },
      "СчетКасса — «Касса»",
    ],
    [
      "write.counterparty.create_bank_account",
      { ownerRef: "Ромашка", accountNumber: "40702810000000000001", bik: "044525225" },
      "Owner — «Ромашка»",
    ],
    [
      "write.document.add_document_line",
      { entitySet: DOC, ref: id, line: { ...line, nomenclatureRef: "Ручка" } },
      "Номенклатура — «Ручка»",
    ],
    [
      "write.entity.update_entity",
      { entitySet: DOC, ref: id, fields: { Склад_Key: "Основной" } },
      "Склад — «Основной»",
    ],
    [
      "write.entity.update_entity",
      { entitySet: DOC, ref: "РТУ-1", fields: { Комментарий: "x" } },
      "Ссылка «РТУ-1»",
    ],
  ] as const)("%s: %s", async (name, args, expected) => {
    const { result } = await callTool(name, args);
    expect(result.isError, text(result)).toBe(true);
    expect(text(result)).toContain(expected);
  });

  it("правка без предпросмотра (ODATA_REQUIRE_PREVIEW=false) — тоже отказ, в 1С ничего не ушло", async () => {
    const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_REQUIRE_PREVIEW: "false" });
    const args = { entitySet: DOC, ref: id, fields: { Склад_Key: "Основной" }, confirm: true };
    const r = await callServer(fake.ctx, "write.entity.update_entity", args);
    expect(text(r)).toContain("Склад — «Основной»");
    expect(fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});

describe("что отказом не становится", () => {
  const shipment = (ref: string) => ({
    counterpartyRef: id,
    contractRef: id,
    lines: [{ ...line, nomenclatureRef: ref }],
  });

  it.each([
    ["заглавными", id.toUpperCase()],
    ["в фигурных скобках", `{${id}}`],
    ["с пробелами по краям", ` ${id} `],
  ])("ссылка %s", async (_, ref) => {
    const { result } = await callTool("write.sales.create_shipment", shipment(ref));
    expect(result.isError, text(result)).toBeFalsy();
  });

  it("пустая ссылка в правке: поле очищают", async () => {
    for (const empty of ["", null, "00000000-0000-0000-0000-000000000000"]) {
      const { result } = await callTool("write.entity.update_entity", {
        entitySet: DOC,
        ref: id,
        fields: { Склад_Key: empty },
      });
      expect(result.isError, text(result)).toBeFalsy();
    }
  });

  it("перечисление и строка в составном поле, строковый реквизит с «_Key» в имени", async () => {
    const meta = bp30Metadata();
    const own = meta.entities.get(DOC)!;
    const extra = ["Доработка", "Доработка_Type", "Внешний_Key"].map((name) => ({
      name,
      type: "Edm.String",
      nullable: true,
    }));
    const entities = new Map(meta.entities).set(DOC, { ...own, properties: [...own.properties, ...extra] });
    const fake = fake1C({ READ_ONLY: "true" });
    vi.spyOn(fake.conn, "getMetadata").mockResolvedValue({ ...meta, entities });
    for (const fields of [
      { Доработка: "БезНДС", Доработка_Type: "StandardODATA.СтавкиНДС" },
      { Доработка: "текст", Доработка_Type: "Edm.String" },
      { Внешний_Key: "A-15" },
    ]) {
      const r = await callServer(fake.ctx, "write.entity.update_entity", { entitySet: DOC, ref: id, fields });
      expect(r.isError, text(r)).toBeFalsy();
    }
  });
});
