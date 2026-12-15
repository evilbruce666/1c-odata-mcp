import { describe, it, expect, vi, afterEach } from "vitest";
import { snapshotConnection, snapshotTools, SNAPSHOT_REF } from "./helpers/metadata-snapshot.js";
import { ODataError } from "../src/odata/errors.js";
import type { Connection } from "../src/context.js";

const INVOICE = "1a000000-0000-4000-8000-0000000000aa";
const OTHER = "2b000000-0000-4000-8000-0000000000bb";
const line = { nomenclatureRef: SNAPSHOT_REF, quantity: 2, price: 500, vatRate: "БезНДС" };

/** Счёт покупателю в базе: свои организация и контрагент; остальное — синтетика снимка. */
function withInvoice(conn: Connection, invoice: Record<string, unknown> | "missing") {
  const spy = vi.spyOn(conn.client, "getEntity");
  const base = spy.getMockImplementation()!;
  spy.mockImplementation(async (path: string) => {
    if (path.startsWith("Document_СчетНаОплатуПокупателю(")) {
      if (invoice === "missing")
        throw new ODataError({ kind: "not_found", status: 404, message: "Экземпляр сущности не найден" });
      return { Ref_Key: INVOICE, ...invoice };
    }
    return base(path);
  });
}

async function call(conn: Connection, tool: string, extra: Record<string, unknown>) {
  const create = vi.spyOn(conn.client, "create").mockResolvedValue({ Ref_Key: OTHER } as never);
  const handler = snapshotTools(conn)[tool]!.handler;
  const args = { counterpartyRef: SNAPSHOT_REF, contractRef: SNAPSHOT_REF, lines: [line], ...extra };
  const preview = await handler({ ...args, confirm: false }, {});
  if (preview.isError) return { r: preview, body: undefined };
  const operationId = preview.structuredContent?.["operationId"];
  const r = await handler({ ...args, confirm: true, ...(operationId ? { operationId } : {}) }, {});
  return { r, body: create.mock.calls[0]?.[1] as Record<string, unknown> | undefined };
}

describe("реализация на основании счёта покупателю (Бухгалтерия): invoiceRef", () => {
  afterEach(() => vi.restoreAllMocks());

  for (const [tool, section] of [
    ["write.sales.create_shipment", "Товары"],
    ["write.sales.create_act", "Услуги"],
  ] as const) {
    it(`${tool}: ссылка на счёт — в шапке и в каждой строке`, async () => {
      const conn = snapshotConnection({ ODATA_WRITABLE: "true" });
      withInvoice(conn, { Организация_Key: SNAPSHOT_REF, Контрагент_Key: SNAPSHOT_REF, DeletionMark: false });
      const { r, body } = await call(conn, tool, { invoiceRef: `{${INVOICE.toUpperCase()}}` });
      expect(r.isError, JSON.stringify(r.content)).toBeFalsy();
      expect(body?.["СчетНаОплатуПокупателю_Key"]).toBe(INVOICE.toUpperCase());
      const rows = body?.[section] as Array<Record<string, unknown>>;
      expect(rows.every((x) => x["СчетНаОплатуПокупателю_Key"] === INVOICE.toUpperCase())).toBe(true);
    });

    it(`${tool}: без invoiceRef ссылки нет`, async () => {
      const conn = snapshotConnection({ ODATA_WRITABLE: "true" });
      const { body } = await call(conn, tool, {});
      expect(body).not.toHaveProperty("СчетНаОплатуПокупателю_Key");
    });
  }

  it("счёт другого контрагента — отказ, ничего не записано", async () => {
    const conn = snapshotConnection({ ODATA_WRITABLE: "true" });
    withInvoice(conn, { Организация_Key: SNAPSHOT_REF, Контрагент_Key: OTHER, DeletionMark: false });
    const { r, body } = await call(conn, "write.sales.create_shipment", { invoiceRef: INVOICE });
    expect(r.isError).toBe(true);
    expect(JSON.stringify(r.content)).toContain("другому контрагенту");
    expect(body).toBeUndefined();
  });

  it("счёт другой организации — отказ", async () => {
    const conn = snapshotConnection({ ODATA_WRITABLE: "true" });
    withInvoice(conn, { Организация_Key: OTHER, Контрагент_Key: SNAPSHOT_REF, DeletionMark: false });
    const { r } = await call(conn, "write.sales.create_shipment", { invoiceRef: INVOICE });
    expect(JSON.stringify(r.content)).toContain("от другой организации");
  });

  it("помеченный на удаление счёт — отказ", async () => {
    const conn = snapshotConnection({ ODATA_WRITABLE: "true" });
    withInvoice(conn, { Организация_Key: SNAPSHOT_REF, Контрагент_Key: SNAPSHOT_REF, DeletionMark: true });
    const { r } = await call(conn, "write.sales.create_shipment", { invoiceRef: INVOICE });
    expect(JSON.stringify(r.content)).toContain("помечен на удаление");
  });

  it("чужая ссылка (не счёт покупателю) — отказ «не найден»", async () => {
    const conn = snapshotConnection({ ODATA_WRITABLE: "true" });
    withInvoice(conn, "missing");
    const { r, body } = await call(conn, "write.sales.create_shipment", { invoiceRef: INVOICE });
    expect(JSON.stringify(r.content)).toContain("не найден среди счетов покупателю");
    expect(body).toBeUndefined();
  });

  it("Управление торговлей: invoiceRef — отказ с подсказкой про заказ", async () => {
    const conn = snapshotConnection({ ODATA_WRITABLE: "true" }, "ut11");
    const { r, body } = await call(conn, "write.sales.create_shipment", { invoiceRef: INVOICE });
    expect(r.isError).toBe(true);
    expect(JSON.stringify(r.content)).toContain("только для Бухгалтерии");
    expect(body).toBeUndefined();
  });
});
