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
const ACCOUNT = g(21);
type Row = Record<string, unknown>;
type Spoil = Partial<Record<"contract" | "agreement" | "basis" | "org" | "account", Row>>;

function setup(schema: FakeSchema, spoil: Spoil = {}, denied = "", hidden: string[] = []) {
  const own = { Организация_Key: ORG, Контрагент_Key: CP, Партнер_Key: PARTNER };
  const fake = fake1C(
    { READ_ONLY: "true", ODATA_RETRIES: "0" },
    {
      schema,
      hidden,
      data: (q) => {
        if (q.fn) return undefined;
        if (q.base === "Catalog_ДоговорыКонтрагентов")
          return [{ Ref_Key: CONTRACT, ...own, ...spoil.contract }];
        if (q.base.startsWith("Catalog_Соглашения"))
          return [{ Ref_Key: AGREEMENT, Description: "А", ...own, Статус: "Действует", ...spoil.agreement }];
        if (q.base === "Catalog_Организации") return [{ Ref_Key: ORG, Description: "О", ...spoil.org }];
        if (q.base === "Catalog_Контрагенты") return [{ Ref_Key: CP, Партнер_Key: PARTNER }];
        if (q.base === "Catalog_Партнеры") return [{ Ref_Key: PARTNER, Parent_Key: g(0) }];
        if (q.base === "Catalog_БанковскиеСчетаОрганизаций") {
          const owner = String(spoil.account?.["Owner_Key"] ?? ORG);
          return (q.params.get("$filter") ?? "").includes(owner)
            ? [{ Ref_Key: ACCOUNT, Description: "Р/с", Owner_Key: owner }]
            : [];
        }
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
      decodeURIComponent(String(url)).match(new RegExp(`/${denied}[(?]`))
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
    expect(
      (await setup(schema, { contract: { Контрагент_Key: OTHER, Партнер_Key: OTHER } })(name, args)).text,
    ).toContain("принадлежит другому контрагенту");
    expect((await setup(schema, { contract: { Организация_Key: OTHER } })(name, args)).text).toContain(
      "другой организации",
    );
  });

  it.each(having("agreementRef"))("%s: соглашение чужого партнёра — предупреждение", async (name, args) => {
    const r = await setup(schema, { agreement: { Партнер_Key: OTHER } })(name, args);
    expect(r.error, r.text).toBe(false);
    expect(r.text).toContain("соглашение agreementRef — другого партнёра");
    // Типовое подходит любому; организация соглашения поставщика законно расходится.
    for (const agreement of [{ Организация_Key: OTHER }, { Партнер_Key: OTHER, Типовое: true }]) {
      if ("Типовое" in agreement && /purchase|supplier/.test(name)) continue;
      const ok = await setup(schema, { agreement })(name, args);
      expect(ok.error, ok.text).toBe(false);
      expect(ok.text).not.toContain("другого партнёра");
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
  expect(contract.text).toContain("Договор: владелец не проверен");
  const agreement = await setup("ut11", {}, "Catalog_СоглашенияСПоставщиками")(name, args);
  expect(agreement.error, agreement.text).toBe(false);
  expect(agreement.text).toContain("Соглашение agreementRef: владелец не проверен");
});

it("незаполненное поле карточки — не расхождение", async () => {
  const empty = "00000000-0000-0000-0000-000000000000";
  const [name, args] = DOCS[0]!;
  const r = await setup("ut11", { contract: { Контрагент_Key: empty, Организация_Key: empty } })(name, args);
  expect(r.error, r.text).toBe(false);
});

/**
 * Законное не отвергается: матрица «каждый документ × причина, по которой владельца не сверить или он законно другой».
 * Ревью нашло четыре ложных отказа одного вида — исключения были не во всех копиях сверки.
 */
describe.each(["ut11", "ka26"] as const)("%s: законное проходит", (schema) => {
  const withBasis = having("basisRef");
  const hides: Array<[string, string, Array<[string, Row]>]> = [
    ["договоры", "Catalog_ДоговорыКонтрагентов", DOCS.filter(([n]) => !/money/.test(n))],
    [
      "реализация-основание",
      "Document_РеализацияТоваровУслуг",
      withBasis.filter(([n]) => /from_customer/.test(n)),
    ],
    [
      "приобретение-основание",
      "Document_ПриобретениеТоваровУслуг",
      withBasis.filter(([n]) => /to_supplier/.test(n)),
    ],
  ];
  it.each(hides)("%s: не опубликованы или нет прав — заметка", async (_, set, docs) => {
    expect(docs.length).toBeGreaterThan(0);
    for (const [name, args] of docs)
      for (const call of [setup(schema, {}, "", [set]), setup(schema, {}, set)]) {
        const r = await call(name, args);
        expect(r.error, `${name}: ${r.text}`).toBe(false);
        expect(r.text, name).toContain("владелец не проверен");
      }
  });

  it.each(DOCS)(
    "%s: договор головной организации, того же партнёра, с дочерними партнёрами",
    async (name, args) => {
      const org = { ГоловнаяОрганизация_Key: HEAD };
      const head = await setup(schema, { org, contract: { Организация_Key: HEAD } })(name, args);
      expect(head.error, head.text).toBe(false);
      const samePartner = await setup(schema, { contract: { Контрагент_Key: OTHER } })(name, args);
      expect(samePartner.error, samePartner.text).toBe(false);
      expect(samePartner.text).toContain("того же партнёра");
      const child = { Контрагент_Key: OTHER, Партнер_Key: OTHER, РазрешенаРаботаСДочернимиПартнерами: true };
      const r = await setup(schema, { contract: child })(name, args);
      expect(r.error, r.text).toBe(false);
      expect(r.text).toContain("дочерними партнёрами");
    },
  );

  it.each(DOCS.filter(([n]) => /invoice|shipment/.test(n)))(
    "%s: счёт организации — свой, головной, в скобках; нет доступа — документ без счёта",
    async (name, args) => {
      const BANKS = "Catalog_БанковскиеСчетаОрганизаций";
      for (const orgBankAccount of [ACCOUNT, `{${ACCOUNT}}`, "Р/с"]) {
        const own = await setup(schema)(name, { ...args, orgBankAccount });
        expect(own.error, own.text).toBe(false);
        expect(own.text).toContain(ACCOUNT);
      }
      const given = { ...args, orgBankAccount: ACCOUNT };
      const account = { Owner_Key: HEAD };
      const head = await setup(schema, { account, org: { ГоловнаяОрганизация_Key: HEAD } })(name, given);
      expect(head.error, head.text).toBe(false);
      expect(head.text).toContain("головной организации");
      expect((await setup(schema, { account: { Owner_Key: OTHER } })(name, given)).error).toBe(true);
      for (const call of [setup(schema, {}, "", [BANKS]), setup(schema, {}, BANKS)]) {
        const r = await call(name, given);
        expect(r.error, r.text).toBe(false);
        expect(r.text).toContain("orgBankAccount не записан");
      }
    },
  );

  it.each(DOCS.filter(([n]) => !/money/.test(n)))(
    "%s: договора нет в базе — отказ называет параметр",
    async (name, args) => {
      const r = await setup(schema)(name, { ...args, contractRef: "deadbeef-0000-4000-8000-00000000dead" });
      expect(r.error, r.text).toBe(true);
    },
  );
});

it("счета головной организации не прочитались — ошибка сервера, а не «счёт не найден»", async () => {
  const [name, args] = DOCS[0]!;
  const call = setup("ut11", { account: { Owner_Key: HEAD }, org: { ГоловнаяОрганизация_Key: HEAD } });
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) => {
    const at = decodeURIComponent(String(url));
    return at.includes("Catalog_БанковскиеСчетаОрганизаций") && at.includes(HEAD)
      ? new Response("{}", { status: 500 })
      : inner(url, init);
  });
  const r = await call(name, { ...args, orgBankAccount: ACCOUNT });
  expect(r.error).toBe(true);
  expect(r.text).toContain("500");
  expect(r.text).not.toContain("не найден");
});
