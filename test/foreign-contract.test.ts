import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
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
  [
    "write.money.create_payout_order",
    {
      number: "1",
      counterpartyRef: SNAPSHOT_REF,
      contractRef: CONTRACT,
      amount: 100,
      purposeText: "Оплата по договору",
      recipientText: "Получатель",
    },
  ],
];

/** Документы без счетов расчётов: карточка договора читается только ради сверки. */
const WITHOUT_ACCOUNTS = CASES.filter(([name]) => /invoice|payout_order/.test(name));

afterEach(() => vi.unstubAllGlobals());

/**
 * Карточка договора с этим владельцем и организацией или отказ 1С её прочитать (refusal — код ответа); остальное —
 * синтетика поддельной 1С.
 */
const run = async (
  name: string,
  args: Record<string, unknown>,
  contract: Record<string, unknown>,
  refusal?: number,
) => {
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
  if (refusal) {
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) =>
      decodeURIComponent(String(input)).includes("/Catalog_ДоговорыКонтрагентов(")
        ? new Response("{}", { status: refusal })
        : inner(input, init),
    );
  }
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

  it.each(WITHOUT_ACCOUNTS)("%s: нет прав на договоры — заметка, а не отказ", async (name, args) => {
    const denied = await run(name, args, { Owner_Key: OTHER }, 403);
    expect(denied.r.isError, denied.text).toBeFalsy();
    expect(denied.text).toContain("Договор: владелец не проверен — нет прав на чтение.");

    const missing = await run(name, args, {}, 404);
    expect(missing.r.isError, missing.text).toBe(true);
  });
});

/**
 * Документы, у которых счёт расчётов задан не по договору: сверка раньше их пропускала. Договор у кассы — субконто
 * счёта, в шапке его нет.
 */
const g = (n: number) => `88888888-0000-4000-8000-${String(n).padStart(12, "0")}`;
const KINDS = [
  { Ref_Key: g(1), PredefinedDataName: "Контрагенты", Description: "Контрагенты" },
  { Ref_Key: g(2), PredefinedDataName: "Договоры", Description: "Договоры" },
];
const account = (n: number, Code: string) => ({
  Ref_Key: g(n),
  Code,
  Description: Code,
  ЗапретитьИспользоватьВПроводках: false,
  ExtDimensionTypes: KINDS.map((k, i) => ({ LineNumber: String(i + 1), ExtDimensionType_Key: k.Ref_Key })),
});
const party = { counterpartyRef: SNAPSHOT_REF, contractRef: CONTRACT, amount: 100 };
const OTHER_OPERATIONS: Array<[string, Record<string, unknown>]> = [
  [
    "write.money.create_payment",
    { ...party, operationKind: "ПоступленияОтПродажПоПлатежнымКартамИБанковскимКредитам" },
  ],
  ["write.money.create_payment", { ...party, operationKind: "ПрочееПоступление", corrAccount: "76.09" }],
  ["write.money.create_bank_writeoff", { ...party, operationKind: "ПрочееСписание", corrAccount: "76.09" }],
  ["write.money.create_cash_receipt", { ...party, operationKind: "ПрочийПриход", corrAccount: "76.09" }],
  ["write.money.create_cash_payment", { ...party, operationKind: "ПрочийРасход", corrAccount: "76.09" }],
];
const SALE = "Document_РеализацияТоваровУслуг";
const DOC = g(9);
const BRANCH = g(10);

function bp(
  contract: Record<string, unknown>,
  o: { hidden?: string[]; source?: Record<string, unknown>; organization?: Record<string, unknown> } = {},
) {
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-foreign-")),
    },
    {
      hidden: o.hidden ?? [],
      data: (q) => {
        if (q.fn) return undefined;
        if (q.base === "Catalog_ДоговорыКонтрагентов")
          return [{ Ref_Key: CONTRACT, Owner_Key: SNAPSHOT_REF, Организация_Key: SNAPSHOT_REF, ...contract }];
        if (q.base === "ChartOfAccounts_Хозрасчетный")
          return [
            account(3, "76.09"),
            account(4, "57.03"),
            { ...account(5, "62.01"), Ref_Key: SNAPSHOT_REF },
          ];
        if (q.base === "ChartOfCharacteristicTypes_ВидыСубконтоХозрасчетные") return KINDS;
        if (q.base === SALE && o.source) return [{ Ref_Key: DOC, ...o.source }];
        if (q.base === "Catalog_Организации" && o.organization) return [o.organization];
        return undefined;
      },
    },
  );
  return async (name: string, args: Record<string, unknown>) => {
    const r = await callServer(fake.ctx, name, args);
    return { error: !!r.isError, text: (r.content ?? []).map((c) => c.text).join("\n"), fake };
  };
}

describe("договор сверяется и там, где счёт расчётов задан не по нему", () => {
  it.each(OTHER_OPERATIONS)("%s %j", async (name, args) => {
    const own = await bp({})(name, args);
    expect(own.error, own.text).toBe(false);
    expect(own.text).not.toContain("не проверен");
    expect(own.fake.violations).toEqual([]);

    expect((await bp({ Owner_Key: OTHER })(name, args)).text).toContain("принадлежит другому контрагенту");
    expect((await bp({ Организация_Key: OTHER })(name, args)).text).toContain("другой организации");
  });

  const source = {
    Контрагент_Key: SNAPSHOT_REF,
    ДоговорКонтрагента_Key: CONTRACT,
    Организация_Key: SNAPSHOT_REF,
    ВидОперации: "Товары",
  };
  const copy = (fields?: Record<string, unknown>) => ({
    entitySet: SALE,
    ref: DOC,
    ...(fields ? { fields } : {}),
  });
  const COPY = "write.document.copy_document";

  it("копия: сменили контрагента, а договор остался от образца — отказ", async () => {
    const r = await bp({}, { source })(COPY, copy({ Контрагент_Key: OTHER }));
    expect(r.error).toBe(true);
    expect(r.text).toContain("принадлежит другому контрагенту");
  });

  it("копия: чужой договор вместе со счётом расчётов — отказ", async () => {
    const r = await bp({ Owner_Key: OTHER }, { source: { ...source, ДоговорКонтрагента_Key: g(11) } })(
      COPY,
      copy({ ДоговорКонтрагента_Key: CONTRACT, СчетУчетаРасчетовСКонтрагентом_Key: g(3) }),
    );
    expect(r.error).toBe(true);
    expect(r.text).toContain("принадлежит другому контрагенту");
  });

  it("копия без смены сторон создаётся как есть, даже если договор в образце чужой", async () => {
    const same = { Контрагент_Key: `{${SNAPSHOT_REF.toUpperCase()}}`, Комментарий: "x" };
    for (const fields of [undefined, { Комментарий: "x" }, same]) {
      const r = await bp({ Owner_Key: OTHER }, { source })(COPY, copy(fields));
      expect(r.error, r.text).toBe(false);
    }
  });

  it("скобки и регистр ссылки — тот же контрагент", async () => {
    const fields = { Контрагент_Key: `{${OTHER.toUpperCase()}}`, ДоговорКонтрагента_Key: CONTRACT };
    const r = await bp({ Owner_Key: OTHER }, { source: { ...source, ДоговорКонтрагента_Key: g(11) } })(
      COPY,
      copy(fields),
    );
    expect(r.error, r.text).toBe(false);
  });

  it("справочник договоров не опубликован — документ создаётся, заметка это называет", async () => {
    const r = await bp({}, { hidden: ["Catalog_ДоговорыКонтрагентов"] })("write.sales.create_invoice", head);
    expect(r.error, r.text).toBe(false);
    expect(r.text).toContain("Договор: владелец не проверен — объект не опубликован");
  });

  it.each(["write.sales.create_shipment", "write.sales.create_invoice"])(
    "%s: договор головной организации у филиала — заметка; посторонней — отказ",
    async (name) => {
      const branch = (head: string) => ({
        organization: { Ref_Key: BRANCH, Description: "Филиал", ГоловнаяОрганизация_Key: head },
      });
      const args = { ...head, organization: BRANCH };
      const ok = await bp({ Организация_Key: OTHER }, branch(OTHER))(name, args);
      expect(ok.error, ok.text).toBe(false);
      expect(ok.text).toContain("с головной организацией");
      const foreign = await bp({ Организация_Key: OTHER }, branch(g(12)))(name, args);
      expect(foreign.text).toContain("другой организации");
    },
  );
});

describe("копия денежного документа: стороны не меняются", () => {
  const WRITEOFF = "Document_СписаниеСРасчетногоСчета";
  const source = {
    Ref_Key: DOC,
    Posted: true,
    ВидОперации: "ОплатаПоставщику",
    Организация_Key: SNAPSHOT_REF,
    Контрагент: SNAPSHOT_REF,
    Контрагент_Type: "StandardODATA.Catalog_Контрагенты",
    ДоговорКонтрагента_Key: CONTRACT,
    СуммаДокумента: 100,
    РасшифровкаПлатежа: [{ LineNumber: "1", ДоговорКонтрагента_Key: CONTRACT, СуммаПлатежа: 100 }],
  };
  const copy = async (entitySet: string, doc: Record<string, unknown>, fields: Record<string, unknown>) => {
    const fake = fake1C({ READ_ONLY: "true" }, { data: (q) => (q.base === entitySet ? [doc] : undefined) });
    const r = await callServer(fake.ctx, "write.document.copy_document", { entitySet, ref: DOC, fields });
    return { error: !!r.isError, text: (r.content ?? []).map((c) => c.text).join("\n") };
  };

  it.each([
    [WRITEOFF, source, { Контрагент: OTHER, ДоговорКонтрагента_Key: g(11) }],
    [WRITEOFF, source, { Контрагент: OTHER }],
    [WRITEOFF, source, { ДоговорКонтрагента_Key: null }],
    [WRITEOFF, source, { Организация_Key: BRANCH }],
    ["Document_ПоступлениеНаРасчетныйСчет", source, { ДоговорКонтрагента_Key: g(11) }],
    [
      "Document_РасходныйКассовыйОрдер",
      { Ref_Key: DOC, ВидОперации: "ПрочийРасход", СубконтоДт1: SNAPSHOT_REF, СубконтоДт2: CONTRACT },
      { СубконтоДт1: OTHER },
    ],
    [
      "Document_ПлатежноеПоручение",
      { Ref_Key: DOC, Контрагент: SNAPSHOT_REF, СчетКонтрагента_Key: g(13) },
      { Контрагент: OTHER },
    ],
  ])("%s: %#", async (entitySet, doc, fields) => {
    const r = await copy(entitySet, doc, fields);
    expect(r.error, r.text).toBe(true);
    expect(r.text).toContain("Создайте новый документ");
  });

  it("сумма, комментарий и те же стороны — копия создаётся", async () => {
    for (const fields of [
      { Комментарий: "x" },
      { СуммаДокумента: 200 },
      { Контрагент: `{${SNAPSHOT_REF.toUpperCase()}}`, ДоговорКонтрагента_Key: CONTRACT },
    ]) {
      const r = await copy(WRITEOFF, source, fields);
      expect(r.error, r.text).toBe(false);
    }
  });
});

it("справочник договоров не опубликован: заметка и у документа со счетами расчётов", async () => {
  const r = await bp({}, { hidden: ["Catalog_ДоговорыКонтрагентов"] })("write.sales.create_shipment", head);
  expect(r.error, r.text).toBe(false);
  expect(r.text).toContain("Договор: владелец не проверен — объект не опубликован");
});

it("филиал: счёт головной организации допустим, посторонней — отказ", async () => {
  const ACCOUNT = g(14);
  const call = (head: string) => {
    const fake = fake1C(
      { READ_ONLY: "true" },
      {
        data: (q) =>
          q.base === "Catalog_БанковскиеСчета"
            ? [{ Ref_Key: ACCOUNT, Owner: OTHER }]
            : q.base === "Catalog_Организации"
              ? [{ Ref_Key: BRANCH, Description: "Филиал", ГоловнаяОрганизация_Key: head }]
              : undefined,
      },
    );
    return callServer(fake.ctx, "write.sales.create_invoice", {
      counterpartyRef: SNAPSHOT_REF,
      lines: [line],
      organization: BRANCH,
      orgBankAccount: ACCOUNT,
    });
  };
  const own = await call(OTHER);
  expect(own.isError, JSON.stringify(own.content)).toBeFalsy();
  expect(JSON.stringify((await call(g(12))).content)).toContain("принадлежит не этой организации");
});
