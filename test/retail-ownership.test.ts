import { afterEach, expect, it, vi } from "vitest";
import { callServer } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";
import { RETAIL_CASES, retailData } from "./helpers/tool-args.js";

/** Розница и УНФ: договор головной организации — законный, посторонней — отказ. Сверка та же, что у других конфигураций. */
const HEAD = "99999999-0000-4000-8000-000000000001";
const OTHER = "99999999-0000-4000-8000-000000000002";
const CASES: Record<string, Record<string, unknown>> = {
  ...Object.fromEntries(Object.entries(RETAIL_CASES).filter(([, a]) => "contractRef" in a)),
  "write.money.create_payment": {
    counterpartyRef: id,
    contractRef: id,
    amount: 5,
    operationKind: "ОплатаПокупателя",
  },
};
afterEach(() => vi.unstubAllGlobals());

it.each(Object.entries(CASES))("%s", async (name, args) => {
  const run = async (contractOrg: string) => {
    const base = retailData(name);
    const fake = fake1C(
      { READ_ONLY: "true" },
      {
        schema: "rtl30",
        data: (q) => {
          if (q.base === "Catalog_Организации" && !q.fn)
            return [{ Ref_Key: id, Description: "Филиал", ГоловнаяОрганизация_Key: HEAD }];
          const rows = base(q);
          return q.base === "Catalog_ДоговорыКонтрагентов"
            ? rows?.map((r) => ({ ...r, Организация_Key: contractOrg }))
            : rows;
        },
      },
    );
    const r = await callServer(fake.ctx, name, args);
    return { error: !!r.isError, text: (r.content ?? []).map((c) => c.text).join("\n") };
  };
  const own = await run(id);
  expect(own.error, own.text).toBe(false);
  const head = await run(HEAD);
  expect(head.error, head.text).toBe(false);
  expect(head.text).toContain("головной организацией");
  const foreign = await run(OTHER);
  expect(foreign.error).toBe(true);
  expect(foreign.text).toContain("другой организации");
});
