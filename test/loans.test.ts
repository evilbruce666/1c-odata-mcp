import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { callServer, callTool } from "./helpers/call-tool.js";
import { ODataError } from "../src/odata/errors.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as ORG } from "./helpers/metadata-snapshot.js";

/**
 * Кредиты, займы, депозиты. Поля и движения — как на живой УТ 11 (utm, 30.12.2026) и в документах рабочей БП 3.0.
 * Данные вымышленные.
 */
const id = (n: number) => `abcdef03-0000-4000-8000-${String(n).padStart(12, "0")}`;
const [CP, PARTNER, LOAN, ISSUED, DEPOSIT, MARKED, DRAFT, ALIEN, DOC, USD, FOREIGN, CTR, A6701, ITEM, RUB] = [
  1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15,
].map(id) as [string, ...string[]] & Record<number, string>;
const card = (Ref_Key: string, ХарактерДоговора: string, over: Record<string, unknown> = {}) => ({
  Ref_Key,
  Description: "Договор",
  Номер: "1",
  Дата: "2026-01-10T00:00:00",
  DeletionMark: false,
  Организация_Key: ORG,
  Контрагент_Key: CP,
  Партнер_Key: PARTNER,
  ВалютаВзаиморасчетов_Key: ORG,
  ХарактерДоговора,
  Статус: "Действует",
  ...over,
});
const LOANS = [
  card(LOAN!, "КредитИлиЗайм"),
  card(ISSUED!, "ЗаймВыданный"),
  card(DEPOSIT!, "Депозит"),
  card(MARKED!, "КредитИлиЗайм", { DeletionMark: true }),
  card(DRAFT!, "КредитИлиЗайм", { Статус: "НеСогласован" }),
  card(ALIEN!, "КредитИлиЗайм", { Организация_Key: id(99) }),
  card(FOREIGN!, "КредитИлиЗайм", { ВалютаВзаиморасчетов_Key: USD }),
];
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

async function call(
  name: string,
  args: Record<string, unknown>,
  schema: FakeSchema = "ut11",
  extra: Record<string, Array<Record<string, unknown>>> = {},
  bpContract: Record<string, unknown> = {},
) {
  const dir = mkdtempSync(join(tmpdir(), "1c-odata-loans-"));
  dirs.push(dir);
  const f = fake1C(
    { READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_WRITE_JOURNAL_DIR: dir },
    {
      schema,
      data: (q) => {
        const filter = q.params.get("$filter") ?? "";
        const pick = (rows: Array<{ Ref_Key: string }>) => rows.filter((r) => filter.includes(r.Ref_Key));
        if (extra[q.base]) return extra[q.base];
        if (q.base === "Catalog_ДоговорыКредитовИДепозитов")
          return filter.includes("Контрагент_Key") ? LOANS : pick(LOANS);
        if (q.base === "Catalog_ДоговорыКонтрагентов" && schema === "bp30")
          return pick([
            {
              Ref_Key: CTR!,
              Owner_Key: CP,
              DeletionMark: false,
              Организация_Key: ORG,
              ВалютаВзаиморасчетов_Key: RUB,
              РасчетыВУсловныхЕдиницах: false,
              ...bpContract,
            } as { Ref_Key: string },
          ]);
        if (q.base === "ChartOfAccounts_Хозрасчетный") return [{ Ref_Key: A6701, Code: "67.01" }];
        if (q.base === "Document_ВводОстатков" && filter) return [];
        return undefined;
      },
    },
  );
  if (schema === "bp30") {
    const read = f.conn.client.getEntity.bind(f.conn.client);
    f.conn.client.getEntity = (async (path: string) => {
      if (!path.startsWith("Catalog_Валюты(")) return read(path);
      if (extra["Catalog_Валюты"]) throw new ODataError({ kind: "auth", message: "нет прав", status: 403 });
      return { Code: path.includes(USD!) ? "840" : "643" };
    }) as never;
  }
  const r = await callServer(f.ctx, name, args);
  const text = (r.content ?? []).map((c) => c.text).join("\n");
  expect(f.violations).toEqual([]);
  return { r, text, payload: r.structuredContent?.["payload"] as Record<string, unknown>, f };
}
const rowOf = (p: Record<string, unknown>) => (p["РасшифровкаПлатежа"] as Array<Record<string, unknown>>)[0]!;
const IN = "write.money.create_payment";
const OUT = "write.money.create_bank_writeoff";

describe("УТ, КА, ERP: договор кредита, займа, депозита", () => {
  const args = { counterpartyRef: CP, number: "7", date: "2026-12-01" };
  it.each([
    [
      "КредитВБанке",
      "long",
      { ХарактерДоговора: "КредитИлиЗайм", ТипДоговора: "КредитВБанке", ТипСрочности: "Долгосрочный" },
    ],
    [
      "ЗаемПолученный",
      "short",
      { ХарактерДоговора: "КредитИлиЗайм", ТипДоговора: "ВнешнийЗайм", ТипСрочности: "Краткосрочный" },
    ],
    ["ЗаемВыданный", "short", { ХарактерДоговора: "ЗаймВыданный", ТипДоговора: "ВнешнийЗайм" }],
    ["Депозит", "short", { ХарактерДоговора: "Депозит", ТипДоговора: "ДепозитВБанке" }],
  ])("%s", async (kind, loanTerm, want) => {
    const { text, payload, r } = await call("write.catalog.create_contract", { ...args, kind, loanTerm });
    expect(r.isError, text).toBeFalsy();
    expect(payload).toMatchObject({ ...want, Контрагент_Key: CP, Статус: "Действует", Согласован: true });
    expect(text).toContain("внесите их в карточку");
  });

  it("без срока — отказ; loanTerm у обычного договора — отказ; в Бухгалтерии — «Прочее»", async () => {
    const create = "write.catalog.create_contract";
    expect((await call(create, { ...args, kind: "Депозит" })).text).toContain("укажите loanTerm");
    expect((await call(create, { ...args, kind: "СПоставщиком", loanTerm: "long" })).r.isError).toBe(true);
    const bp = await call(create, { ...args, kind: "КредитВБанке", loanTerm: "long" }, "bp30");
    expect(bp.r.isError).toBe(true);
    expect(bp.text).toContain("Прочее");
    expect((await call(create, { ...args, kind: "Депозит", loanTerm: "long" }, "rtl30")).r.isError).toBe(
      true,
    );
  });

  it("справочник закрыт — отказ называет настройку, без которой 1С его прячет", async () => {
    const { result } = await callTool(
      "write.catalog.create_contract",
      { ...args, kind: "Депозит", loanTerm: "short" },
      undefined,
      "ut11",
      ["Catalog_ДоговорыКредитовИДепозитов"],
    );
    expect(result.isError).toBe(true);
    expect(result.content![0]!.text).toContain("Казначейство и взаиморасчеты");
  });

  it("list_contracts показывает их отдельно; в Бухгалтерии поля нет", async () => {
    const { r } = await call("read.counterparty.list_contracts", { counterpartyRef: CP });
    expect(r.structuredContent!["loanContracts"]).toContainEqual(
      expect.objectContaining({ ref: LOAN, kind: "КредитИлиЗайм", status: "Действует" }),
    );
    const bp = await callTool("read.counterparty.list_contracts", { counterpartyRef: CP });
    expect(bp.result.structuredContent).not.toHaveProperty("loanContracts");
  });
});

describe("list_contracts: справочник кредитов не прочитался", () => {
  it.each([
    [401, "auth"],
    [403, "auth"],
    [500, "server"],
  ] as const)("%s — обычные договоры на месте, неполнота названа", async (status, kind) => {
    const f = fake1C({ READ_ONLY: "true" }, { schema: "ut11" });
    const read = f.conn.client.getCollection.bind(f.conn.client);
    f.conn.client.getCollection = (async (path: string) => {
      if (path.startsWith("Catalog_ДоговорыКредитовИДепозитов"))
        throw new ODataError({ kind, message: "нет доступа", status });
      return read(path);
    }) as never;
    const r = await callServer(f.ctx, "read.counterparty.list_contracts", { counterpartyRef: CP });
    const text = r.content!.map((c) => c.text).join("\n");
    expect(r.isError, text).toBeFalsy();
    expect(r.structuredContent!["count"]).toBeGreaterThan(0);
    expect(text).toContain("договоры кредитов, займов и депозитов не прочитаны");
    expect(r.structuredContent).not.toHaveProperty("loanContracts");
  });
});

describe("УТ, КА, ERP: платежи по кредитам", () => {
  const args = { amount: 100, cashflowItem: ORG };
  it.each([
    [IN, "ПоступлениеДенежныхСредствПоКредитам", LOAN, undefined, undefined],
    [OUT, "ОплатаПоКредитам", LOAN, "principal", "ОсновнойДолг"],
    [OUT, "ОплатаПоКредитам", LOAN, "interest", "Проценты"],
    [OUT, "ОплатаПоКредитам", LOAN, "fee", "Комиссия"],
    [OUT, "ВыдачаЗаймов", ISSUED, undefined, undefined],
    [IN, "ПоступлениеДенежныхСредствПоЗаймамВыданным", ISSUED, "interest", "Проценты"],
    [OUT, "ПеречислениеНаДепозиты", DEPOSIT, undefined, undefined],
    [IN, "ПоступлениеДенежныхСредствПоДепозитам", DEPOSIT, "principal", "ОсновнойДолг"],
  ])("%s %s %s %s", async (tool, operationKind, contractRef, loanPart, type) => {
    const { r, text, payload } = await call(tool, {
      ...args,
      operationKind,
      contractRef,
      ...(loanPart ? { loanPart } : {}),
    });
    expect(r.isError, text).toBeFalsy();
    expect(payload).toMatchObject({
      ХозяйственнаяОперация: operationKind,
      Контрагент_Key: CP,
      Партнер_Key: PARTNER,
    });
    expect(payload).not.toHaveProperty("Договор");
    const row = rowOf(payload);
    expect(row).toMatchObject({
      ДоговорКредитаДепозита_Key: contractRef,
      Сумма: 100,
      СуммаВзаиморасчетов: 100,
    });
    expect(row["ТипСуммыКредитаДепозита"]).toBe(type);
    expect(text.includes("Начисления по кредитам")).toBe(loanPart === "interest" || loanPart === "fee");
  });

  const pay = { ...args, operationKind: "ОплатаПоКредитам", contractRef: LOAN, loanPart: "principal" };
  it.each([
    ["вид суммы не назван", { ...pay, loanPart: undefined }, "укажите loanPart"],
    ["договора нет", { ...pay, contractRef: undefined }, "укажите contractRef"],
    ["договор не кредитный", { ...pay, contractRef: CTR }, "не найден"],
    ["договор другого характера", { ...pay, contractRef: DEPOSIT }, "«депозит»"],
    ["помечен", { ...pay, contractRef: MARKED }, "помечен"],
    ["не согласован", { ...pay, contractRef: DRAFT }, "не действует"],
    ["другая организация", { ...pay, contractRef: ALIEN }, "другой организации"],
    ["валюта", { ...pay, contractRef: FOREIGN }, "в валюте"],
    ["чужой контрагент", { ...pay, counterpartyRef: id(77) }, "другому контрагенту"],
    [
      "loanPart у обычной оплаты",
      { ...pay, operationKind: "ОплатаПоставщику", counterpartyRef: CP },
      "loanPart",
    ],
    [
      "комиссия у депозита",
      { ...pay, operationKind: "ПеречислениеНаДепозиты", contractRef: DEPOSIT, loanPart: "fee" },
      "loanPart",
    ],
  ])("%s — отказ", async (_n, a, want) => {
    const { r, text } = await call(OUT, JSON.parse(JSON.stringify(a)) as Record<string, unknown>);
    expect(r.isError).toBe(true);
    expect(text).toContain(want);
  });

  it.each([
    ["сошлись", 100, "Receipt", true],
    ["сумма другая", 90, "Receipt", false],
    ["не в ту сторону", 100, "Expense", false],
  ])("проведение: движения расчётов %s", async (_n, sum, side, verified) => {
    const { verifyMoneyMovements } = await import("../src/tools/trade-money.js");
    const f = fake1C({}, { schema: "ut11" });
    const set = "Document_СписаниеБезналичныхДенежныхСредств";
    f.conn.client.getEntity = (async (path: string) => {
      if (path.startsWith(set))
        return { ХозяйственнаяОперация: "ОплатаПоКредитам", СуммаДокумента: 100, БанковскийСчет_Key: ORG };
      const loan = path.includes("РасчетыПоФинансовымИнструментам");
      return {
        RecordSet: [
          loan
            ? { Active: true, RecordType: side, Сумма: sum }
            : { Active: true, RecordType: "Expense", Сумма: 100, БанковскийСчет_Key: ORG },
        ],
      };
    }) as never;
    const r = await verifyMoneyMovements(f.conn, set, DOC!, true);
    expect(r!["movementsVerified"]).toBe(verified);
  });
});

describe("УТ, КА, ERP: начальные остатки по кредитам", () => {
  const OPEN = "write.money.create_opening_settlements";
  const args = { balance: "loan_debt", date: "2026-11-30" };
  const line = (o: Record<string, unknown> = {}) => ({
    contractRef: LOAN,
    amount: 700,
    loanPart: "principal",
    ...o,
  });

  it("долг и проценты одного договора — две строки", async () => {
    const { r, text, payload } = await call(OPEN, {
      ...args,
      lines: [line(), line({ loanPart: "interest", amount: 7 })],
    });
    expect(r.isError, text).toBeFalsy();
    expect(payload["ХозяйственнаяОперация"]).toBe("ВводОстатковПоДоговорамКредитовИДепозитов");
    expect(payload["РасчетыПоФинансовымИнструментам"]).toMatchObject([
      { Договор_Key: LOAN, Контрагент_Key: CP, Партнер_Key: PARTNER, ТипСуммы: "ОсновнойДолг", Сумма: 700 },
      { ТипСуммы: "Проценты", Сумма: 7, СуммаРегл: 7, СуммаУпр: 7 },
    ]);
    expect(payload).not.toHaveProperty("РасчетыСПартнерами");
  });

  it.each([
    ["без loanPart", [line({ loanPart: undefined })], "укажите loanPart"],
    ["две одинаковые строки", [line(), line()], "сложите суммы"],
    ["чужой характер", [line({ contractRef: DEPOSIT })], "депозит"],
    ["срок оплаты", [line({ dueDate: "2026-12-31" })], "не задаются"],
  ])("%s — отказ", async (_n, lines, want) => {
    const { r, text } = await call(
      OPEN,
      JSON.parse(JSON.stringify({ ...args, lines })) as Record<string, unknown>,
    );
    expect(r.isError).toBe(true);
    expect(text).toContain(want);
  });

  it.each([
    "Document_ВводОстатков",
    // Новый отдельный документ: через него остаток мог ввести человек в 1С.
    "Document_ВводОстатковПоФинансовымИнструментам",
  ])("повтор того же договора и вида суммы (%s) — отказ, другой вид суммы — нет", async (set) => {
    const entered = {
      [set]: [
        {
          Ref_Key: DOC!,
          Number: "5",
          Date: "2026-11-30T12:00:00",
          РасчетыПоФинансовымИнструментам: [{ Договор_Key: LOAN, ТипСуммы: "ОсновнойДолг" }],
        },
      ],
    };
    const same = await call(OPEN, { ...args, lines: [line()] }, "ut11", entered);
    expect(same.r.isError).toBe(true);
    expect(same.text).toContain("уже введён");
    const other = await call(OPEN, { ...args, lines: [line({ loanPart: "interest" })] }, "ut11", entered);
    expect(other.r.isError, other.text).toBeFalsy();
  });

  it("loanPart у расчётов с партнёром и кредиты в Рознице — отказ", async () => {
    const partner = await call(OPEN, { ...args, balance: "supplier_debt", lines: [line()] });
    expect(partner.text).toContain("loanPart");
    expect((await call(OPEN, { ...args, lines: [line()] }, "rtl30")).r.isError).toBe(true);
  });
});

describe("Бухгалтерия: платежи по кредитам и займам", () => {
  const args = {
    amount: 500,
    counterpartyRef: CP,
    contractRef: CTR,
    corrAccount: "67.01",
    cashflowItemRef: ITEM,
  };
  it.each([
    [IN, "ПолучениеКредита", undefined, undefined],
    [OUT, "ВозвратКредита", "principal", "ПогашениеДолга"],
    [OUT, "ВозвратКредита", "interest", "УплатаПроцентов"],
  ])("%s %s %s", async (tool, operationKind, loanPart, want) => {
    const { r, text, payload } = await call(
      tool,
      { ...args, operationKind, ...(loanPart ? { loanPart } : {}) },
      "bp30",
    );
    expect(r.isError, text).toBeFalsy();
    expect(payload).toMatchObject({
      ВидОперации: operationKind,
      Контрагент: CP,
      ДоговорКонтрагента_Key: CTR,
    });
    expect(rowOf(payload)).toMatchObject({
      ДоговорКонтрагента_Key: CTR,
      СуммаПлатежа: 500,
      СуммаВзаиморасчетов: 500,
      СчетУчетаРасчетовСКонтрагентом_Key: A6701,
      СтатьяДвиженияДенежныхСредств_Key: ITEM,
    });
    expect(rowOf(payload)["ВидПлатежаПоКредитамЗаймам"]).toBe(want);
    // Счёт расчётов — в строке; в шапке он делал бы операцию прочей.
    expect(payload).not.toHaveProperty("СчетУчетаРасчетовСКонтрагентом_Key");
  });

  const pay = { ...args, operationKind: "ВозвратКредита", loanPart: "principal" };
  it.each([
    ["нет счёта", { ...pay, corrAccount: undefined }, "укажите corrAccount"],
    ["счёт не 66 и не 67", { ...pay, corrAccount: "60.01" }, "66 и 67"],
    ["счёта нет в плане", { ...pay, corrAccount: "67.99" }, "не найден"],
    ["вид суммы не назван", { ...pay, loanPart: undefined }, "укажите loanPart"],
    ["комиссия", { ...pay, loanPart: "fee" }, "укажите loanPart"],
    ["договор другого контрагента", { ...pay, counterpartyRef: id(77) }, "другому контрагенту"],
    [
      "несколько договоров",
      { ...pay, settlementLines: [{ contractRef: CTR, amount: 500 }] },
      "settlementLines",
    ],
    ["loanPart у налога", { ...pay, operationKind: "ПеречислениеНалога", corrAccount: "67.01" }, "loanPart"],
  ])("%s — отказ", async (_n, a, want) => {
    const { r, text } = await call(OUT, JSON.parse(JSON.stringify(a)) as Record<string, unknown>, "bp30");
    expect(r.isError).toBe(true);
    expect(text).toContain(want);
  });

  it.each([
    ["в валюте", { ВалютаВзаиморасчетов_Key: USD }, "в валюте или у.е."],
    ["в у.е.", { РасчетыВУсловныхЕдиницах: true }, "в валюте или у.е."],
    ["другой организации", { Организация_Key: id(99) }, "другой организации"],
    ["помечен", { DeletionMark: true }, "помечен на удаление"],
  ])("договор %s — отказ, как в УТ и КА", async (_n, contract, want) => {
    const { r, text } = await call(OUT, pay, "bp30", {}, contract);
    expect(r.isError).toBe(true);
    expect(text).toContain(want);
  });

  it("валюта договора не прочиталась — предупреждение, а не молчаливый курс 1", async () => {
    const { r, text } = await call(OUT, pay, "bp30", { Catalog_Валюты: [] });
    expect(r.isError, text).toBeFalsy();
    expect(text).toContain("Валюта договора не прочитана");
    expect((await call(OUT, pay, "bp30")).text).not.toContain("не прочитана");
  });

  it.each([
    ["write.money.create_cash_payment", "ВозвратЗайма", {}],
    ["write.money.create_cash_receipt", "ПолучениеЗайма", {}],
    [IN, "ВозвратОтПодотчетногоЛица", { person: id(50) }],
    [IN, "ОплатаПокупателя", {}],
    [OUT, "ОплатаПоставщику", {}],
  ])("%s, %s: loanPart не к месту — отказ, а не тихая потеря", async (tool, operationKind, over) => {
    const { r, text } = await call(
      tool,
      { amount: 500, counterpartyRef: CP, contractRef: CTR, operationKind, loanPart: "interest", ...over },
      "bp30",
    );
    expect(r.isError).toBe(true);
    expect(text).toContain("loanPart в Бухгалтерии — только у ВозвратКредита и ВозвратЗайма");
  });
});
