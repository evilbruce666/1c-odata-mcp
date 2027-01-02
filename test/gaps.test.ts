import { afterEach, describe, expect, it, vi } from "vitest";
import { callServer, callTool } from "./helpers/call-tool.js";
import { SNAPSHOT_REF } from "./helpers/metadata-snapshot.js";

/**
 * Неполный ответ называет, чего в нём нет. Раньше сбой вспомогательного чтения проглатывался: отчёт без имён и счета,
 * подобранные без групп номенклатуры, выглядели как обычный ответ.
 */
const g = (n: number) => `11111111-1111-4111-8111-${String(n).padStart(12, "0")}`;
const REG = "InformationRegister_СчетаУчетаНоменклатуры";
const NOM = "Catalog_Номенклатура";
const ship = {
  counterpartyRef: SNAPSHOT_REF, // владелец синтетического договора
  contractRef: g(3),
  lines: [{ nomenclatureRef: g(1), quantity: 1, price: 100 }],
};
/** Запись регистра по группе: чтобы её применить, нужны родители позиции. */
const register = (q: { base: string }) => (q.base === REG ? [{ Номенклатура_Key: g(7) }] : undefined);

afterEach(() => vi.unstubAllGlobals());

/** Ответ 1С на чтения объекта set: статус, а при undefined — как обычно. */
function failing(set: string, status: number) {
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
    const path = decodeURIComponent(String(input));
    return path.includes(`/${set}`) && path.includes("Parent_Key")
      ? new Response("{}", { status })
      : inner(input, init);
  });
}

describe("неполнота ответа названа", () => {
  it("счета учёта подобраны без групп: 1С отказала в чтении — заметка в предпросмотре", async () => {
    const { fake } = await callTool("write.sales.create_shipment", ship, register);
    failing(NOM, 403);

    const r = await callServer(fake.ctx, "write.sales.create_shipment", ship);
    expect(r.isError, r.content?.[0]?.text).toBeFalsy();
    const notes = (r.structuredContent!["notes"] as string[]).join("\n");
    expect(notes).toContain("Ответ неполный");
    expect(notes).toContain("групп номенклатуры");
    expect(r.content![0]!.text).toContain("групп номенклатуры");
  });

  it("объекта просто нет (404) — это ответ, а не сбой: заметки нет", async () => {
    const { fake } = await callTool("write.sales.create_shipment", ship, register);
    failing(NOM, 404);

    const r = await callServer(fake.ctx, "write.sales.create_shipment", ship);
    expect(JSON.stringify(r.structuredContent)).not.toContain("Ответ неполный");
  });

  it("обычный ответ заметки не получает", async () => {
    const { result } = await callTool("write.sales.create_shipment", ship, register);
    expect(JSON.stringify(result.structuredContent)).not.toContain("Ответ неполный");
  });
});
