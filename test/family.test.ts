import { afterEach, describe, expect, it, vi } from "vitest";
import { familyOf } from "../src/odata/configuration.js";
import { callTool } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF } from "./helpers/metadata-snapshot.js";

const BANK = [
  "Document_ПоступлениеНаРасчетныйСчет",
  "Document_СписаниеСРасчетногоСчета",
  "Document_РегламентнаяОперация",
];
const ENV = { READ_ONLY: "true" };
const line = { nomenclatureRef: "11111111-1111-4111-8111-000000000001", quantity: 1, price: 10 };
const ship = { counterpartyRef: SNAPSHOT_REF, contractRef: line.nomenclatureRef, lines: [line] };

afterEach(() => vi.unstubAllGlobals());

describe("семейство конфигурации", () => {
  it.each([
    ["bp30", "accounting"],
    ["ut11", "trade"],
    ["ka26", "tradeAccounting"],
    ["rtl30", "unf"],
  ] as const)("%s — %s", async (schema, family) => {
    expect(await familyOf(fake1C(ENV, { schema }).conn)).toBe(family);
  });

  it("схема у логинов одной базы общая, настройка регистра — своя: ответ одного не становится ответом другого", async () => {
    const { conn } = fake1C(ENV, { schema: "bp30" });
    const other = Object.create(conn, {
      cfg: { value: { ...conn.cfg, accounting: { register: "AccountingRegister_Другой" } } },
    }) as typeof conn;
    expect(await familyOf(conn)).toBe("accounting");
    expect(await familyOf(other)).not.toBe("accounting");
    expect(await familyOf(conn)).toBe("accounting");
  });

  it("неполный «Состав OData» семейства не меняет, пока признаки есть", async () => {
    const part = (schema: "bp30" | "ut11", hidden: string[]) =>
      familyOf(fake1C(ENV, { schema, hidden }).conn);
    expect(await part("bp30", BANK.slice(1))).toBe("accounting");
    expect(await part("ut11", ["AccumulationRegister_ТоварыНаСкладах"])).toBe("trade");
  });

  it("бухгалтерская база без документов Бухгалтерии 3.0 — не узнана, предпросмотр об этом говорит", async () => {
    expect(await familyOf(fake1C(ENV, { schema: "bp30", hidden: BANK }).conn)).toBe("unknown");
    const known = await callTool("write.sales.create_shipment", ship);
    expect(JSON.stringify(known.result.structuredContent)).not.toContain("не узнана");
  });
});
