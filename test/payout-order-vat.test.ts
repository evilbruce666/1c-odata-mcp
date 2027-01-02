import { afterEach, describe, expect, it, vi } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/** Платёжное поручение со ставкой НДС: сумма налога — в том числе. Раньше записывалась только ставка, а сумма была пустой. */
afterEach(() => vi.unstubAllGlobals());

const payout = async (amount: number, vatRate?: string) => {
  const { result, violations } = await callTool("write.money.create_payout_order", {
    counterpartyRef: id,
    amount,
    number: "17",
    purposeText: "Оплата по счёту",
    recipientText: "ООО «Ромашка»",
    ...(vatRate ? { vatRate } : {}),
  });
  expect(result.isError, result.content?.[0]?.text).toBeFalsy();
  expect(violations).toEqual([]);
  return (result.structuredContent as { payload: Record<string, unknown> }).payload;
};

describe("create_payout_order: сумма НДС", () => {
  it.each([
    [120, "НДС20", 20],
    [1000, "НДС22", 180.33],
    [110.5, "НДС10", 10.05],
    [105, "НДС5", 5],
  ])("%s, %s — в том числе %s", async (amount, vatRate, vat) => {
    expect(await payout(amount, vatRate)).toMatchObject({
      СуммаДокумента: amount,
      СтавкаНДС: vatRate,
      СуммаНДС: vat,
    });
  });

  it.each([undefined, "БезНДС", "НДС0"])("ставка %s — суммы НДС нет, как раньше", async (vatRate) => {
    expect(await payout(120, vatRate)).not.toHaveProperty("СуммаНДС");
  });
});
