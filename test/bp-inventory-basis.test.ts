import { expect, it } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/** Бухгалтерия: оприходование и списание по инвентаризации другой организации — отказ. */
const OTHER = "99999999-0000-4000-8000-000000000001";
const SET = "Document_ИнвентаризацияТоваровНаСкладе";
const args = { inventoryRef: id, lines: [{ nomenclatureRef: id, quantity: 1, price: 10 }] };

it.each(["write.warehouse.create_surplus", "write.warehouse.create_writeoff"])("%s", async (name) => {
  const run = (org: string) =>
    callTool(name, args, (q) => (q.base === SET ? [{ Ref_Key: id, Организация_Key: org }] : undefined));
  const own = await run(id);
  expect(own.result.isError, own.result.content?.[0]?.text).toBeFalsy();
  expect(own.violations).toEqual([]);
  const foreign = await run(OTHER);
  expect(foreign.result.content?.[0]?.text).toContain("Документ-основание inventoryRef — другой организации");
  const hidden = await callTool(name, args, undefined, undefined, [SET]);
  expect(hidden.result.content?.[0]?.text).toContain("Документ-основание inventoryRef: владелец не проверен");
});
