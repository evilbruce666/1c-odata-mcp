import { afterEach, describe, expect, it, vi } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/**
 * Счёт клиенту УТ и КА хранит одну сумму, без строк. При sumIncludesVat=false она записывалась без налога: клиент получал
 * счёт на 100 вместо 120, а реализация с теми же аргументами — на 120.
 */
afterEach(() => vi.unstubAllGlobals());

type Line = { quantity: number; price: number; vatRate: string };

async function total(schema: "ut11" | "ka26", tool: string, lines: Line[], sumIncludesVat?: boolean) {
  const { result, violations } = await callTool(
    tool,
    {
      counterpartyRef: id,
      ...(tool.endsWith("create_shipment") ? { warehouse: id, vatTaxation: "ПродажаОблагаетсяНДС" } : {}),
      ...(sumIncludesVat === undefined ? {} : { sumIncludesVat }),
      lines: lines.map((l) => ({ nomenclatureRef: id, ...l })),
    },
    undefined,
    schema,
  );
  expect(result.isError, result.content?.[0]?.text).toBeFalsy();
  expect(violations).toEqual([]);
  const payload = (result.structuredContent as { payload: Record<string, unknown> }).payload;
  const stages = payload["ЭтапыГрафикаОплаты"] as Array<Record<string, unknown>>;
  expect(stages.map((s) => s["СуммаПлатежа"])).toEqual([payload["СуммаДокумента"]]);
  return payload["СуммаДокумента"];
}

describe.each(["ut11", "ka26"] as const)("счёт клиенту, %s: цена без НДС", (schema) => {
  const INVOICE = "write.sales.create_invoice";
  const mixed = [
    { quantity: 1, price: 100, vatRate: "НДС20" },
    { quantity: 3, price: 33.33, vatRate: "НДС10" },
    { quantity: 1, price: 50, vatRate: "БезНДС" },
  ];

  it("налог — сверху, по ставке каждой строки; сумма та же, что у реализации", async () => {
    expect(await total(schema, INVOICE, mixed, false)).toBe(279.99);
    expect(await total(schema, "write.sales.create_shipment", mixed, false)).toBe(279.99);
  });

  it("цена с НДС (по умолчанию) и ставка «Без НДС» — сумма прежняя", async () => {
    expect(await total(schema, INVOICE, mixed)).toBe(249.99);
    expect(await total(schema, INVOICE, mixed, true)).toBe(249.99);
    expect(await total(schema, INVOICE, [{ quantity: 2, price: 50, vatRate: "БезНДС" }], false)).toBe(100);
  });
});
