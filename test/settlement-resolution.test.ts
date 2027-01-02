import { expect, it } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/** resolution — только подбор счетов: карточка договора, прочитанная ради сверки владельца, в ответ не попадает. */
it("apply_bank_settlement_settings: в resolution нет карточки договора", async () => {
  const { result } = await callTool("write.document.apply_bank_settlement_settings", {
    entitySet: "Document_ПоступлениеНаРасчетныйСчет",
    ref: id,
    contractRef: id,
    side: "customer",
    expectedDataVersion: "AAAAAAAAAAA=",
  });
  expect(result.isError, result.content?.[0]?.text).toBeFalsy();
  const { resolution, observedContract } = result.structuredContent as Record<string, object>;
  expect(Object.keys(resolution!).sort()).toEqual(["choice", "kind", "published", "side"]);
  expect(observedContract).toMatchObject({ Ref_Key: id });
});
