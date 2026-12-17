import { describe, expect, it } from "vitest";
import { contactKindsForCounterparties } from "../src/odata/refdata.js";
import { fake1C } from "./helpers/fake-1c.js";

/**
 * Вид юридического адреса контрагента: в Бухгалтерии и УТ — «Юридический адрес», в Рознице и УНФ — «Юр. адрес»
 * (живая rtl, 17.12.2026). Раньше сокращение не узнавалось, и адрес уходил первым видом типа «Адрес» — «Доставка».
 */
const FOLDER = "aaaaaaaa-0000-4000-8000-0000000000f0";
const kinds = (address: string) => [
  { Ref_Key: "aaaaaaaa-0000-4000-8000-000000000001", Description: "Телефон", Тип: "Телефон" },
  { Ref_Key: "aaaaaaaa-0000-4000-8000-000000000002", Description: "Доставка", Тип: "Адрес" },
  { Ref_Key: "aaaaaaaa-0000-4000-8000-000000000003", Description: address, Тип: "Адрес" },
  { Ref_Key: "aaaaaaaa-0000-4000-8000-000000000004", Description: "Почтовый адрес", Тип: "Адрес" },
];

describe("вид юридического адреса контрагента", () => {
  it.each([
    ["rtl30", "Юр. адрес"],
    ["bp30", "Юридический адрес"],
  ] as const)("%s: «%s», а не первый адрес", async (schema, address) => {
    const fake = fake1C(
      {},
      {
        schema,
        data: (q) => {
          if (q.base !== "Catalog_ВидыКонтактнойИнформации") return undefined;
          return (q.params.get("$filter") ?? "").includes("IsFolder eq true")
            ? [{ Ref_Key: FOLDER }]
            : kinds(address);
        },
      },
    );
    const out = await contactKindsForCounterparties(fake.ctx.db());
    expect(out.address?.key).toBe("aaaaaaaa-0000-4000-8000-000000000003");
    expect(out.phone?.key).toBe("aaaaaaaa-0000-4000-8000-000000000001");
  });
});
