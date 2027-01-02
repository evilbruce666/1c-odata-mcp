import { describe, expect, it, vi } from "vitest";
import { callServer } from "./helpers/call-tool.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * УТ, КА: договор, соглашение и основание — того же клиента и организации. Раньше сверка была только в Бухгалтерии, а в
 * тестах у всех объектов одна ссылка — чужой договор в них не мог появиться.
 */
const g = (n: number) => `77777777-0000-4000-8000-${String(n).padStart(12, "0")}`;
const [ORG, CP, PARTNER, CONTRACT, AGREEMENT, BASIS, OTHER, ITEM, HEAD] = [1, 2, 3, 4, 5, 6, 7, 8, 9].map(
  g,
) as [string, string, string, string, string, string, string, string, string];
type Row = Record<string, unknown>;
type Spoil = Partial<Record<"contract" | "agreement" | "basis" | "partner", Row>>;

function setup(schema: FakeSchema, spoil: Spoil = {}, denied = "") {
  const own = { Организация_Key: ORG, Контрагент_Key: CP, Партнер_Key: PARTNER };
  const fake = fake1C(
    { READ_ONLY: "true", ODATA_RETRIES: "0" },
    {
      schema,
      data: (q) => {
        if (q.fn) return undefined;
        if (q.base === "Catalog_ДоговорыКонтрагентов")
          return [{ Ref_Key: CONTRACT, ...own, ...spoil.contract }];
        if (q.base.startsWith("Catalog_Соглашения"))
          return [{ Ref_Key: AGREEMENT, Description: "А", ...own, Статус: "Действует", ...spoil.agreement }];
        if (q.base === "Catalog_Организации") return [{ Ref_Key: ORG, Description: "О" }];
        if (q.base === "Catalog_Контрагенты") return [{ Ref_Key: CP, Партнер_Key: PARTNER }];
        if (q.base === "Catalog_Партнеры") return [{ Ref_Key: PARTNER, Parent_Key: g(0), ...spoil.partner }];
        if (["Document_РеализацияТоваровУслуг", "Document_ПриобретениеТоваровУслуг"].includes(q.base))
          return [
            {
              Ref_Key: BASIS,
              Posted: true,
              НалогообложениеНДС: "ПродажаНеОблагаетсяНДС",
              ...own,
              ...spoil.basis,
            },
          ];
        return undefined;
      },
    },
  );
  if (denied) {
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) =>
      decodeURIComponent(String(url)).includes(`/${denied}(`)
        ? new Response("{}", { status: 403 })
        : inner(url, init),
    );
  }
  return async (name: string, args: Row) => {
    const r = await callServer(fake.ctx, name, args);
    return { error: !!r.isError, text: (r.content ?? []).map((c) => c.text).join("\n"), fake };
  };
}

const lines = [{ nomenclatureRef: ITEM, quantity: 1, price: 100, vatRate: "БезНДС" }];
const party = { organization: ORG, counterpartyRef: CP, contractRef: CONTRACT };
const goods = { ...party, warehouse: g(10), lines };
const client = { ...goods, agreementRef: AGREEMENT, vatTaxation: "ПродажаНеОблагаетсяНДС" };
const DOCS: Array<[string, Row]> = [
  ["write.sales.create_invoice", { ...party, lines }],
  ["write.sales.create_shipment", client],
  ["write.sales.create_customer_order", client],
  ["write.warehouse.create_return_from_customer", { ...client, basisRef: BASIS }],
  ["write.purchase.create_purchase", { ...goods, agreementRef: AGREEMENT }],
  ["write.purchase.create_supplier_order", { ...goods, agreementRef: AGREEMENT }],
  ["write.warehouse.create_return_to_supplier", { ...goods, agreementRef: AGREEMENT, basisRef: BASIS }],
  [
    "write.money.create_payment",
    { ...party, amount: 5, cashflowItemRef: g(11), operationKind: "ПоступлениеОплатыОтКлиента" },
  ],
  [
    "write.money.create_bank_writeoff",
    { ...party, amount: 5, cashflowItemRef: g(11), operationKind: "ОплатаПоставщику" },
  ],
];
const having = (field: string) => DOCS.filter(([, a]) => field in a);

describe.each(["ut11", "ka26"] as const)("%s: чужое не принимается", (schema) => {
  it.each(DOCS)("%s: свой договор — да, чужого контрагента или организации — нет", async (name, args) => {
    const own = await setup(schema)(name, args);
    expect(own.error, own.text).toBe(false);
    expect(own.text).not.toContain("не провер");
    expect(own.fake.violations).toEqual([]);
    expect((await setup(schema, { contract: { Контрагент_Key: OTHER } })(name, args)).text).toContain(
      "принадлежит другому контрагенту",
    );
    expect((await setup(schema, { contract: { Организация_Key: OTHER } })(name, args)).text).toContain(
      "другой организации",
    );
  });

  it.each(having("agreementRef"))("%s: соглашение чужого партнёра — отказ", async (name, args) => {
    const r = await setup(schema, { agreement: { Партнер_Key: OTHER } })(name, args);
    expect(r.error).toBe(true);
    expect(r.text).toContain("другого партнёра");
    // Типовое подходит любому, у вышестоящего партнёра — своё; организация соглашения поставщика законно расходится.
    for (const spoil of [
      { agreement: { Партнер_Key: HEAD }, partner: { Parent_Key: HEAD } },
      { agreement: { Организация_Key: OTHER } },
      ...(/purchase|supplier/.test(name) ? [] : [{ agreement: { Партнер_Key: OTHER, Типовое: true } }]),
    ]) {
      const ok = await setup(schema, spoil)(name, args);
      expect(ok.error, `${JSON.stringify(spoil)} ${ok.text}`).toBe(false);
    }
  });

  it.each([
    ...having("basisRef"),
    ["write.sales.create_invoice", { ...party, lines, basisRef: BASIS }] as [string, Row],
  ])("%s: чужое основание — отказ", async (name, args) => {
    const own = await setup(schema)(name, args);
    expect(own.error, own.text).toBe(false);
    for (const field of ["Организация_Key", "Партнер_Key", "Контрагент_Key"]) {
      const r = await setup(schema, { basis: { [field]: OTHER } })(name, args);
      expect(r.text, field).toMatch(/Документ-основание basisRef — друго/);
    }
  });
});

it("нет прав на договоры или соглашения — документ создаётся, заметка это называет", async () => {
  const [name, args] = DOCS[4]!;
  const contract = await setup("ut11", {}, "Catalog_ДоговорыКонтрагентов")(name, args);
  expect(contract.error, contract.text).toBe(false);
  expect(contract.text).toContain("Владелец договора не проверен");
  const agreement = await setup("ut11", {}, "Catalog_СоглашенияСПоставщиками")(name, args);
  expect(agreement.error, agreement.text).toBe(false);
  expect(agreement.text).toContain("Партнёр соглашения не проверен");
});

it("незаполненное поле карточки — не расхождение", async () => {
  const empty = "00000000-0000-0000-0000-000000000000";
  const [name, args] = DOCS[0]!;
  const r = await setup("ut11", { contract: { Контрагент_Key: empty, Организация_Key: empty } })(name, args);
  expect(r.error, r.text).toBe(false);
});
