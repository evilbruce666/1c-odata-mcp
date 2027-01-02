import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { callServer } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF } from "./helpers/metadata-snapshot.js";

/**
 * Бухгалтерия: договор, который назвал пользователь, — договор этого контрагента и этой организации. Через OData 1С
 * принимает и чужой: документ проводится, а долг ложится не туда.
 */

const OTHER = "99999999-0000-4000-8000-000000000001";
const CONTRACT = "99999999-0000-4000-8000-000000000002";
const line = { nomenclatureRef: SNAPSHOT_REF, quantity: 1, price: 100, vatRate: "НДС22" };
const head = { counterpartyRef: SNAPSHOT_REF, contractRef: CONTRACT, lines: [line] };

const CASES: Array<[string, Record<string, unknown>]> = [
  ["write.sales.create_shipment", head],
  ["write.sales.create_act", head],
  ["write.sales.create_invoice", head],
  ["write.purchase.create_purchase", head],
  ["write.purchase.create_supplier_invoice", head],
  ["write.money.create_payment", { counterpartyRef: SNAPSHOT_REF, contractRef: CONTRACT, amount: 100 }],
  [
    "write.money.create_bank_writeoff",
    {
      operationKind: "ОплатаПоставщику",
      counterpartyRef: SNAPSHOT_REF,
      contractRef: CONTRACT,
      amount: 100,
    },
  ],
];

/** Карточка договора с этим владельцем и организацией; остальное — синтетика поддельной 1С. */
const run = async (name: string, args: Record<string, unknown>, contract: Record<string, unknown>) => {
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-foreign-")),
    },
    {
      data: (q) =>
        q.base === "Catalog_ДоговорыКонтрагентов"
          ? [{ Ref_Key: CONTRACT, Owner_Key: SNAPSHOT_REF, Организация_Key: SNAPSHOT_REF, ...contract }]
          : undefined,
    },
  );
  const r = await callServer(fake.ctx, name, args);
  return { r, text: (r.content ?? []).map((c) => c.text).join("\n"), fake };
};

describe("договор чужого контрагента или организации — отказ до записи", () => {
  it.each(CASES)("%s", async (name, args) => {
    const own = await run(name, args, {});
    expect(own.r.isError, own.text).toBeFalsy();
    expect(own.fake.violations).toEqual([]);

    const party = await run(name, args, { Owner_Key: OTHER });
    expect(party.r.isError, party.text).toBe(true);
    expect(party.text).toContain("принадлежит другому контрагенту");

    const organization = await run(name, args, { Организация_Key: OTHER });
    expect(organization.r.isError, organization.text).toBe(true);
    expect(organization.text).toContain("другой организации");
  });
});
