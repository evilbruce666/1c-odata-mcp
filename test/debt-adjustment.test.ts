import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as ORG } from "./helpers/metadata-snapshot.js";

/**
 * Корректировка долга (живые ip, utm, rtl — 17.12.2026). Бухгалтерия: дебетовые остатки — «Дебиторская», кредитовые
 * — «Кредиторская»; новая сторона переноса — КонтрагентКредитор и КорДоговор. Управление торговлей: долг переносится
 * из «Дебиторской» в «Кредиторскую», аванс — наоборот (по остаткам объектов расчётов). Розница: у строки документ
 * расчётов, во взаимозачёте поставщик — в «Контрагент», покупатель — в «Контрагент-источник».
 */

const A = "aaaaaaaa-0000-4000-8000-00000000da01";
const B = "aaaaaaaa-0000-4000-8000-00000000da02";
const A_BUY = "aaaaaaaa-0000-4000-8000-00000000dc01";
const A_SUP = "aaaaaaaa-0000-4000-8000-00000000dc02";
const B_BUY = "aaaaaaaa-0000-4000-8000-00000000dc03";
const B_SUP = "aaaaaaaa-0000-4000-8000-00000000dc04";
const PA = "aaaaaaaa-0000-4000-8000-00000000d501";
const PB = "aaaaaaaa-0000-4000-8000-00000000d502";
const OBJ_A_CLIENT = "aaaaaaaa-0000-4000-8000-00000000d0a1";
const OBJ_A_SUPPLIER = "aaaaaaaa-0000-4000-8000-00000000d0a2";
const OBJ_B_CLIENT = "aaaaaaaa-0000-4000-8000-00000000d0b1";
const SALE = "aaaaaaaa-0000-4000-8000-00000000dd01";
const PURCHASE = "aaaaaaaa-0000-4000-8000-00000000dd02";
const CASH_IN = "aaaaaaaa-0000-4000-8000-00000000dd03";
const DOC = "aaaaaaaa-0000-4000-8000-00000000de01";
const A_USD = "aaaaaaaa-0000-4000-8000-00000000dc05";
const USD = "aaaaaaaa-0000-4000-8000-00000000cc01";
const OBJ_A2 = "aaaaaaaa-0000-4000-8000-00000000d0a3";
const A2 = "aaaaaaaa-0000-4000-8000-00000000da03";
const SALE_USD = "aaaaaaaa-0000-4000-8000-00000000dd04";
/** Приходная накладная — возврат от покупателя A: остатка за ним самим нет (его движение — по отгрузке). */
const RETURN = "aaaaaaaa-0000-4000-8000-00000000dd05";
/** Поступление от покупателя A, закрывшее отгрузку: движение «долг» по отгрузке, своего остатка нет. */
const CASH_CLOSED = "aaaaaaaa-0000-4000-8000-00000000dd06";
/**
 * Открытые остатки, которые числятся за документом (измерение «Документ» регистра расчётов): [регистр, документ,
 * контрагент, договор, вид, остаток]. Долг — положительный, аванс — отрицательный, как в живой rtl. По ним инструмент
 * проверяет сторону, вид и сумму строки (ревью 1.5.0: ни тип документа, ни движения регистратора этого не дают).
 */
const ORDER_C = "aaaaaaaa-0000-4000-8000-00000000ab01";
const ORDER_S = "aaaaaaaa-0000-4000-8000-00000000ab02";
/** Отгрузка A, остаток которой разделён: 30 — без заказа, 70 — по заказу покупателя (как у 20 из 23 в живой rtl). */
const SALE_ORDER = "aaaaaaaa-0000-4000-8000-00000000dd07";
/** Поступление от B: остаток 100 — весь по заказу поставщику. */
const PURCHASE_ORDER = "aaaaaaaa-0000-4000-8000-00000000dd08";
const BALANCES: Array<[string, string, string, string, "Долг" | "Аванс", number, string?]> = [
  ["РасчетыСПокупателями", SALE, A, A_BUY, "Долг", 100],
  ["РасчетыСПокупателями", SALE_ORDER, A, A_BUY, "Долг", 30],
  ["РасчетыСПокупателями", SALE_ORDER, A, A_BUY, "Долг", 70, ORDER_C],
  ["РасчетыСПоставщиками", PURCHASE_ORDER, B, B_SUP, "Долг", 100, ORDER_S],
  ["РасчетыСПокупателями", SALE_USD, A, A_USD, "Долг", 100],
  ["РасчетыСПокупателями", CASH_IN, A, A_BUY, "Аванс", -50],
  ["РасчетыСПоставщиками", PURCHASE, B, B_SUP, "Долг", 100],
];
const TOOL = "write.money.create_debt_adjustment";

const contract = (Ref_Key: string, owner: string, kind: string) => ({
  Ref_Key,
  Owner_Key: owner,
  Owner: owner,
  Owner_Type: "StandardODATA.Catalog_Контрагенты",
  Организация_Key: ORG,
  ВидДоговора: kind,
  DeletionMark: false,
  РасчетыВУсловныхЕдиницах: false,
});
const CONTRACTS = [
  contract(A_BUY, A, "СПокупателем"),
  contract(A_SUP, A, "СПоставщиком"),
  contract(B_BUY, B, "СПокупателем"),
  contract(B_SUP, B, "СПоставщиком"),
  // Валютный договор: в Бухгалтерии — валюта взаиморасчётов, в Рознице — валюта расчётов.
  { ...contract(A_USD, A, "СПокупателем"), ВалютаВзаиморасчетов_Key: USD, ВалютаРасчетов_Key: USD },
];
const object = (Ref_Key: string, partner: string, type: string) => ({
  Ref_Key,
  ТипРасчетов: type,
  Партнер_Key: partner,
  Организация_Key: ORG,
  ВалютаВзаиморасчетов_Key: ORG,
  DeletionMark: false,
});
const OBJECTS = [
  object(OBJ_A_CLIENT, PA, "РасчетыСКлиентом"),
  object(OBJ_A_SUPPLIER, PA, "РасчетыСПоставщиком"),
  object(OBJ_B_CLIENT, PB, "РасчетыСКлиентом"),
  // Объект второго юрлица того же партнёра A.
  {
    ...object(OBJ_A2, PA, "РасчетыСКлиентом"),
    Контрагент: A2,
    Контрагент_Type: "StandardODATA.Catalog_Контрагенты",
  },
];
const unfDoc = (Ref_Key: string, counterparty: string, contractRef: string, payment = false) => ({
  Ref_Key,
  Posted: true,
  Организация_Key: ORG,
  Контрагент_Key: counterparty,
  ...(payment ? { РасшифровкаПлатежа: [{ Договор_Key: contractRef }] } : { Договор_Key: contractRef }),
});

const dirs: string[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

const ACC = "aaaaaaaa-0000-4000-8000-00000000ac01";
const KIND = "aaaaaaaa-0000-4000-8000-00000000ac02";

function setup(
  schema: FakeSchema,
  o: { movements?: number[]; timeout?: boolean; hidden?: string[]; chart76?: boolean } = {},
) {
  const dir = mkdtempSync(join(tmpdir(), "1c-odata-debt-"));
  dirs.push(dir);
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_REQUIRE_PREVIEW: "false",
      ODATA_WRITE_JOURNAL_DIR: dir,
    },
    {
      schema,
      ...(o.hidden ? { hidden: o.hidden } : {}),
      data: (q) => {
        // Остаток регистра расчётов Розницы по документу, контрагенту, договору и виду (Condition виртуальной таблицы).
        if (q.fn === "Balance" && /РасчетыСП(окупателями|оставщиками)$/.test(q.base)) {
          const cond = q.args["Condition"] ?? "";
          const doc = /Документ eq cast\(guid'([0-9a-f-]{36})'/.exec(cond)?.[1];
          const kind = /ТипРасчетов eq '([^']+)'/.exec(cond)?.[1];
          return BALANCES.filter(
            ([reg, d, cp, ct, k]) =>
              q.base === `AccumulationRegister_${reg}` &&
              d === doc &&
              cond.includes(cp) &&
              cond.includes(ct) &&
              k === kind,
          ).map(([reg, , , , , СуммаBalance, order]) =>
            // Заказ: у покупателей — составное поле, у поставщиков — ссылка (как в живой rtl и снимке).
            reg === "РасчетыСПокупателями"
              ? {
                  СуммаBalance,
                  Заказ: order ?? "00000000-0000-0000-0000-000000000000",
                  Заказ_Type: "StandardODATA.Document_ЗаказПокупателя",
                }
              : { СуммаBalance, Заказ_Key: order ?? "00000000-0000-0000-0000-000000000000" },
          );
        }
        if (q.fn) return undefined;
        // Счёт 76.09 с субконто «Контрагенты»: отказ по субконто называет параметр инструмента.
        if (q.base === "ChartOfAccounts_Хозрасчетный" && o.chart76)
          return [
            {
              Ref_Key: ACC,
              Code: "76.09",
              Description: "76.09",
              ЗапретитьИспользоватьВПроводках: false,
              ExtDimensionTypes: [{ LineNumber: "1", ExtDimensionType_Key: KIND }],
            },
          ];
        if (q.base === "ChartOfCharacteristicTypes_ВидыСубконтоХозрасчетные")
          return [{ Ref_Key: KIND, PredefinedDataName: "Контрагенты", Description: "Контрагенты" }];
        if (q.base === "Catalog_ДоговорыКонтрагентов") return CONTRACTS;
        if (q.base === "Catalog_Контрагенты" && schema === "ut11")
          return [
            { Ref_Key: A, Партнер_Key: PA, DeletionMark: false },
            { Ref_Key: B, Партнер_Key: PB, DeletionMark: false },
          ];
        if (q.base === "Catalog_ОбъектыРасчетов") {
          const filter = q.params.get("$filter") ?? "";
          if (!filter) return OBJECTS;
          // Объект по договору: договор A-покупатель — объект клиента A, и т.д.
          const by: Record<string, string> = {
            [A_BUY]: OBJ_A_CLIENT,
            [A_SUP]: OBJ_A_SUPPLIER,
            [B_BUY]: OBJ_B_CLIENT,
          };
          const ref = /guid'([0-9a-f-]{36})'/.exec(filter)?.[1] ?? "";
          return OBJECTS.filter((x) => x.Ref_Key === by[ref]);
        }
        if (q.base === "Document_РасходнаяНакладная")
          return [unfDoc(SALE, A, A_BUY), unfDoc(SALE_USD, A, A_USD), unfDoc(SALE_ORDER, A, A_BUY)];
        if (q.base === "Document_ПриходнаяНакладная")
          return [unfDoc(PURCHASE, B, B_SUP), unfDoc(RETURN, A, A_BUY), unfDoc(PURCHASE_ORDER, B, B_SUP)];
        if (q.base === "Document_ПоступлениеВКассу")
          return [unfDoc(CASH_IN, A, A_BUY, true), unfDoc(CASH_CLOSED, A, A_BUY, true)];
        if (
          ["Document_РасходИзКассы", "Document_ПоступлениеНаСчет", "Document_РасходСоСчета"].includes(q.base)
        )
          return [];
        // Сумма документа для сверки движений (остальные чтения документа — синтетика с признаком проведения).
        if (q.base === "Document_ВзаимозачетЗадолженности" && q.params.get("$select") === "СуммаДокумента")
          return [{ Ref_Key: DOC, СуммаДокумента: 15 }];
        // Движения — только в расчётах с клиентами (перенос долга клиента), в других регистрах пусто.
        if (q.base.endsWith("_RecordType") && o.movements)
          return q.base === "AccumulationRegister_РасчетыСКлиентами_RecordType"
            ? o.movements.map((Сумма) => ({ Сумма, Active: true }))
            : [];
        return undefined;
      },
    },
  );
  const posts: Array<{ set: string; body: Record<string, unknown> }> = [];
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = decodeURIComponent(
      typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
    );
    const set = /odata\/standard\.odata\/([^?(/]+)/.exec(url)?.[1] ?? "";
    if (
      (init?.method ?? "GET").toUpperCase() === "POST" &&
      set.startsWith("Document_") &&
      !/\/Post/.test(url)
    ) {
      posts.push({ set, body: JSON.parse(String(init?.body)) as Record<string, unknown> });
      if (o.timeout)
        throw Object.assign(new Error("The operation was aborted due to timeout"), { name: "TimeoutError" });
    }
    return inner(input, init);
  });
  const call = async (name: string, args: Record<string, unknown>) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name, arguments: args })) as {
      isError?: boolean;
      structuredContent?: Record<string, unknown>;
      content: { text: string }[];
    };
    return { ...r, sc: r.structuredContent ?? {}, text: r.content.map((c) => c.text).join("") };
  };
  const run = async (args: Record<string, unknown>) => {
    const preview = await call(TOOL, args);
    if (preview.isError) return preview;
    return call(TOOL, { ...args, confirm: true, operationId: preview.sc["operationId"] });
  };
  return { call, run, posts, fake };
}

const side = (counterpartyRef: string, lines: Array<Record<string, unknown>>) => ({ counterpartyRef, lines });

describe("Бухгалтерия: Корректировка долга", () => {
  it("offset — «Зачёт задолженности»: долг покупателя в «Дебиторской», наш долг поставщику в «Кредиторской»", async () => {
    const s = setup("bp30");
    const r = await s.run({
      operation: "offset",
      debtor: side(A, [{ contractRef: A_BUY, amount: 100 }]),
      creditor: side(B, [{ contractRef: B_SUP, amount: 100 }]),
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Document_КорректировкаДолга"]);
    const body = s.posts[0]!.body;
    expect(body).toMatchObject({
      ВидОперации: "ЗачетЗадолженности",
      КонтрагентДебитор_Key: A,
      КонтрагентКредитор_Key: B,
      ТипАвансаЗадолженности: "ТретьегоЛица",
      СуммаДтЗадолженности: 100,
      СуммаКтЗадолженности: 100,
    });
    expect((body["ДебиторскаяЗадолженность"] as unknown[]).length).toBe(1);
    expect((body["КредиторскаяЗадолженность"] as Array<Record<string, unknown>>)[0]).toMatchObject({
      ДоговорКонтрагента_Key: B_SUP,
      Сумма: 100,
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("transfer: долг покупателя — «Дебиторская», наш долг поставщику — «Кредиторская»; получатель — КорДоговор", async () => {
    const s = setup("bp30");
    const customer = await s.call(TOOL, {
      operation: "transfer",
      balance: "customer_debt",
      from: side(A, [{ contractRef: A_BUY, amount: 30, toContractRef: B_BUY }]),
      to: { counterpartyRef: B },
    });
    expect(customer.isError, customer.text.slice(0, 400)).toBeFalsy();
    const p = customer.sc["payload"] as Record<string, unknown>;
    expect(p).toMatchObject({
      ВидОперации: "ПереносЗадолженности",
      ВидАвансаЗадолженности: "ЗадолженностьПокупателя",
      КонтрагентКредитор_Key: B,
    });
    expect((p["ДебиторскаяЗадолженность"] as Array<Record<string, unknown>>)[0]).toMatchObject({
      ДоговорКонтрагента_Key: A_BUY,
      КорДоговорКонтрагента_Key: B_BUY,
    });
    expect(p).not.toHaveProperty("КредиторскаяЗадолженность");
    const supplier = await s.call(TOOL, {
      operation: "transfer",
      balance: "supplier_debt",
      from: side(A, [{ contractRef: A_SUP, amount: 30, toContractRef: B_SUP }]),
      to: { counterpartyRef: B },
    });
    const q = supplier.sc["payload"] as Record<string, unknown>;
    expect(q).toHaveProperty("КредиторскаяЗадолженность");
    expect(q).not.toHaveProperty("ДебиторскаяЗадолженность");
    expect(q["ВидАвансаЗадолженности"]).toBe("ЗадолженностьПоставщику");
  });

  it("чужой договор, договор не того вида, разные суммы зачёта — отказ без записи", async () => {
    const s = setup("bp30");
    const foreign = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [{ contractRef: B_BUY, amount: 10 }]),
      creditor: side(B, [{ contractRef: B_SUP, amount: 10 }]),
    });
    expect(foreign.isError).toBe(true);
    expect(foreign.text).toContain("другому контрагенту");
    const kind = await s.call(TOOL, {
      operation: "transfer",
      balance: "supplier_debt",
      from: side(A, [{ contractRef: A_BUY, amount: 10, toContractRef: B_SUP }]),
      to: { counterpartyRef: B },
    });
    expect(kind.isError).toBe(true);
    expect(kind.text).toContain("СПоставщиком");
    const sums = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [{ contractRef: A_BUY, amount: 10 }]),
      creditor: side(B, [{ contractRef: B_SUP, amount: 9 }]),
    });
    expect(sums.isError).toBe(true);
    expect(sums.text).toContain("совпадать");
    const noTo = await s.call(TOOL, {
      operation: "transfer",
      balance: "customer_debt",
      from: side(A, [{ contractRef: A_BUY, amount: 10 }]),
      to: { counterpartyRef: B },
    });
    expect(noTo.isError).toBe(true);
    expect(noTo.text).toContain("toContractRef");
    expect(s.posts).toEqual([]);
  });

  /** Сторона и вид остатка: перепутанные местами удваивают долг вместо того, чтобы его закрыть. */
  it.each([
    ["customer_debt", "Дебиторская", "ЗадолженностьПокупателя", A_BUY, B_BUY],
    ["customer_advance", "Кредиторская", "АвансыПокупателя", A_BUY, B_BUY],
    ["supplier_debt", "Кредиторская", "ЗадолженностьПоставщику", A_SUP, B_SUP],
    ["supplier_advance", "Дебиторская", "АвансыПоставщику", A_SUP, B_SUP],
  ])("transfer и writeoff %s — только «%s»", async (balance, table, kind, from, to) => {
    const s = setup("bp30");
    const other = table === "Дебиторская" ? "Кредиторская" : "Дебиторская";
    const check = (r: { isError?: boolean; text: string; sc: Record<string, unknown> }, row: object) => {
      expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
      const p = r.sc["payload"] as Record<string, unknown>;
      expect(p[`${table}Задолженность`]).toMatchObject([row]);
      expect(p).not.toHaveProperty(`${other}Задолженность`);
      const [dt, kt] = table === "Дебиторская" ? [30.55, 0] : [0, 30.55];
      expect(p).toMatchObject({
        СуммаДтЗадолженности: dt,
        СуммаКтЗадолженности: kt,
        ВидАвансаЗадолженности: kind,
      });
      return p;
    };
    const moved = await s.call(TOOL, {
      operation: "transfer",
      balance,
      from: side(A, [{ contractRef: from, amount: 30.55, toContractRef: to }]),
      to: { counterpartyRef: B },
    });
    check(moved, { ДоговорКонтрагента_Key: from, КорДоговорКонтрагента_Key: to, Сумма: 30.55 });
    const off = await s.call(TOOL, {
      operation: "writeoff",
      balance,
      from: side(A, [{ contractRef: from, amount: 30.55 }]),
    });
    const p = check(off, { ДоговорКонтрагента_Key: from, Сумма: 30.55 });
    expect(p).toHaveProperty(table === "Дебиторская" ? "СчетДт_Key" : "СчетКт_Key");
    expect(s.fake.violations).toEqual([]);
  });

  it.each([
    ["customer_advance", A_BUY, "debt"],
    ["supplier_advance", A_SUP, "advance"],
  ])("advance_offset %s: дебетовая сторона — %s", async (balance, contractRef, debitSide) => {
    const s = setup("bp30");
    const r = await s.call(TOOL, {
      operation: "advance_offset",
      balance,
      advance: side(A, [{ contractRef, amount: 10 }]),
      debt: side(A, [
        { contractRef, amount: 4 },
        { contractRef, amount: 6 },
      ]),
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    const p = r.sc["payload"] as Record<string, unknown[]>;
    expect(p).toMatchObject({ ВидОперации: "ЗачетАвансов", ТипАвансаЗадолженности: "СамогоКонтрагента" });
    expect([p["ДебиторскаяЗадолженность"]!.length, p["КредиторскаяЗадолженность"]!.length]).toEqual(
      debitSide === "debt" ? [2, 1] : [1, 2],
    );
    expect(s.fake.violations).toEqual([]);
  });

  it("other: сторона creditor — «Кредиторская» и счёт в кредит", async () => {
    const s = setup("bp30");
    const r = await s.call(TOOL, {
      operation: "other",
      creditor: { ...side(B, [{ contractRef: B_SUP, amount: 7 }]), corrAccount: "91.01" },
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    const p = r.sc["payload"] as Record<string, unknown>;
    expect(p).toMatchObject({ ВидОперации: "Прочее", СуммаДтЗадолженности: 0, СуммаКтЗадолженности: 7 });
    expect(p).toHaveProperty("СчетКт_Key");
    expect(p).not.toHaveProperty("СчетДт_Key");
  });

  it.each([
    ["помечен на удаление", { DeletionMark: true }, "помечен на удаление"],
    ["другой организации", { Организация_Key: B }, "договор другой организации"],
    ["в условных единицах", { РасчетыВУсловныхЕдиницах: true }, "в условных единицах"],
    ["не с покупателем и не с поставщиком", { ВидДоговора: "Прочее" }, "нужен договор с покупателем"],
  ])("договор %s — отказ", async (_, change, text) => {
    const card = CONTRACTS.find((c) => c.Ref_Key === A_BUY)!;
    const before = { ...card };
    Object.assign(card, change);
    try {
      const s = setup("bp30");
      const r = await s.call(TOOL, {
        operation: "offset",
        debtor: side(A, [{ contractRef: A_BUY, amount: 10 }]),
        creditor: side(B, [{ contractRef: B_SUP, amount: 10 }]),
      });
      expect(r.isError).toBe(true);
      expect(r.text).toContain(text);
      expect(s.posts).toEqual([]);
    } finally {
      Object.assign(card, before);
    }
  });

  const L = [{ contractRef: A_BUY, amount: 10 }];
  const TO = [{ contractRef: A_BUY, amount: 10, toContractRef: B_BUY }];
  it.each<[string, Record<string, unknown>, string]>([
    ["other без сторон", { operation: "other" }, "укажите debtor и/или creditor"],
    ["other с лишней стороной", { operation: "other", debtor: side(A, L), from: side(A, L) }, "уберите from"],
    ["other без счёта", { operation: "other", debtor: side(A, L) }, "debtor.corrAccount: укажите"],
    ["offset без стороны", { operation: "offset", debtor: side(A, L) }, "укажите creditor"],
    [
      "offset с balance",
      { operation: "offset", balance: "customer_debt", debtor: side(A, L), creditor: side(A, L) },
      "balance — только для transfer",
    ],
    [
      "advance_offset с долгом вместо аванса",
      { operation: "advance_offset", balance: "customer_debt", advance: side(A, L), debt: side(A, L) },
      "укажите balance — customer_advance",
    ],
    [
      "advance_offset у разных контрагентов",
      { operation: "advance_offset", balance: "customer_advance", advance: side(A, L), debt: side(B, L) },
      "по одному контрагенту",
    ],
    [
      "получатель не у переноса",
      { operation: "writeoff", balance: "customer_debt", from: side(A, TO) },
      "только в строках from у transfer",
    ],
    [
      "счёт у переноса",
      {
        operation: "transfer",
        balance: "customer_debt",
        from: { ...side(A, TO), corrAccount: "91.02" },
        to: { counterpartyRef: B },
      },
      "счёт 1С берёт из договора",
    ],
    [
      "договор получателя чужой",
      {
        operation: "transfer",
        balance: "customer_debt",
        from: side(A, [{ ...L[0]!, toContractRef: A_BUY }]),
        to: { counterpartyRef: B },
      },
      "принадлежит не контрагенту to",
    ],
    [
      "договор получателя другого вида",
      {
        operation: "transfer",
        balance: "customer_debt",
        from: side(A, [{ ...L[0]!, toContractRef: B_SUP }]),
        to: { counterpartyRef: B },
      },
      "другого вида",
    ],
  ])("%s — отказ, ничего не записано", async (_, args, text) => {
    const s = setup("bp30");
    const r = await s.call(TOOL, args);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(s.posts).toEqual([]);
  });

  it("writeoff: дебетовый остаток — в дебет 91.02 по умолчанию, кредитовый — в кредит 91.01", async () => {
    const s = setup("bp30");
    const debit = await s.call(TOOL, {
      operation: "writeoff",
      balance: "customer_debt",
      from: side(A, [{ contractRef: A_BUY, amount: 20 }]),
    });
    expect(debit.isError, debit.text.slice(0, 400)).toBeFalsy();
    const p = debit.sc["payload"] as Record<string, unknown>;
    expect(p["ВидОперации"]).toBe("СписаниеЗадолженности");
    expect(p).toHaveProperty("СчетДт_Key");
    expect(p).not.toHaveProperty("СчетКт_Key");
    expect(JSON.stringify(debit.sc["notes"])).toContain("91.02");
    const credit = await s.call(TOOL, {
      operation: "writeoff",
      balance: "supplier_debt",
      from: side(A, [{ contractRef: A_SUP, amount: 20 }]),
    });
    expect(credit.sc["payload"]).toHaveProperty("СчетКт_Key");
    expect(JSON.stringify(credit.sc["notes"])).toContain("91.01");
  });

  it("форма вызова: лишняя сторона, нет balance, документ строки — отказ", async () => {
    const s = setup("bp30");
    const extra = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [{ contractRef: A_BUY, amount: 1 }]),
      creditor: side(B, [{ contractRef: B_SUP, amount: 1 }]),
      from: side(A, [{ contractRef: A_BUY, amount: 1 }]),
    });
    expect(extra.isError).toBe(true);
    expect(extra.text).toContain("from");
    const noBalance = await s.call(TOOL, {
      operation: "writeoff",
      from: side(A, [{ contractRef: A_BUY, amount: 1 }]),
    });
    expect(noBalance.isError).toBe(true);
    expect(noBalance.text).toContain("balance");
    const doc = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [{ contractRef: A_BUY, documentRef: SALE, amount: 1 }]),
      creditor: side(B, [{ contractRef: B_SUP, amount: 1 }]),
    });
    expect(doc.isError).toBe(true);
    expect(doc.text).toContain("подбирает");
  });

  it("сверка после потерянного ответа: в журнале назначенный Ref_Key", async () => {
    const s = setup("bp30", { timeout: true });
    const args = {
      operation: "offset",
      debtor: side(A, [{ contractRef: A_BUY, amount: 5 }]),
      creditor: side(B, [{ contractRef: B_SUP, amount: 5 }]),
    };
    const preview = await s.call(TOOL, args);
    expect(preview.isError, preview.text.slice(0, 300)).toBeFalsy();
    const operationId = preview.sc["operationId"];
    const confirmed = await s.call(TOOL, { ...args, confirm: true, operationId });
    expect(confirmed.isError).toBe(true);
    const status = await s.call("write.operation.status", { operationId });
    expect(status.sc["status"]).toBe("found_reconciled");
  });
});

describe("ревью 1.5.0: атрибуты объекта строки сверяются до записи", () => {
  // Раньше тесты давали только объекты «своего» контрагента, рублёвые договоры и документы нужной стороны — дыры
  // проверок не было видно (ревью ed85b74..b40344a, пункты 1–3).
  it("Бухгалтерия: валютный договор — отказ (курс не подбирается)", async () => {
    const s = setup("bp30");
    const r = await s.call(TOOL, {
      operation: "transfer",
      balance: "customer_debt",
      from: side(A, [{ contractRef: A_USD, amount: 10, toContractRef: B_BUY }]),
      to: { counterpartyRef: B },
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("в валюте");
  });

  it("УТ: объект расчётов другого юрлица того же партнёра — отказ", async () => {
    const s = setup("ut11");
    const r = await s.call(TOOL, {
      operation: "transfer",
      balance: "customer_debt",
      from: side(A, [{ documentRef: OBJ_A2, amount: 1, toContractRef: B_BUY }]),
      to: { counterpartyRef: B },
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("другого контрагента");
  });

  it("Розница: документ не той стороны — отказ по его движениям, не по типу; валюта без «Валют» — заметка", async () => {
    const s = setup("rtl30");
    const side1 = await s.call(TOOL, {
      operation: "offset",
      debtor: side(B, [{ documentRef: PURCHASE, amount: 1 }]),
      creditor: side(B, [{ documentRef: PURCHASE, amount: 1 }]),
    });
    expect(side1.isError).toBe(true);
    expect(side1.text).toContain("нет открытого долга в расчётах покупателя");
    // Возврат от покупателя — приходная накладная, но расчёты у неё с покупателем: в строке поставщика — отказ
    // (раунд 2: 1С такой взаимозачёт проводила, у покупателя появлялся остаток в расчётах с поставщиками).
    const ret = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [{ documentRef: SALE, amount: 1 }]),
      creditor: side(A, [{ documentRef: RETURN, amount: 1 }]),
    });
    expect(ret.isError).toBe(true);
    expect(ret.text).toContain("нет открытого долга в расчётах поставщика");
    // Платёж, закрывший долг, — не аванс.
    const adv = await s.call(TOOL, {
      operation: "advance_offset",
      balance: "customer_advance",
      advance: side(A, [{ documentRef: SALE, amount: 1 }]),
      debt: side(A, [{ documentRef: SALE, amount: 1 }]),
    });
    expect(adv.isError).toBe(true);
    expect(adv.text).toContain("нет открытого аванса");
    // Раунд 3 (новый способ): возврат и платёж, закрывший отгрузку, двигают долг по отгрузке, но своего остатка у них
    // нет — в строке долга покупателя тоже отказ (по движениям регистратора они проходили).
    for (const documentRef of [RETURN, CASH_CLOSED]) {
      const r = await s.call(TOOL, {
        operation: "offset",
        debtor: side(A, [{ documentRef, amount: 1 }]),
        creditor: side(B, [{ documentRef: PURCHASE, amount: 1 }]),
      });
      expect(r.isError, documentRef).toBe(true);
      expect(r.text).toContain("нет открытого долга в расчётах покупателя");
    }
    // Сумма строк по документу больше его остатка — отказ до записи (1С не провела бы без пояснения).
    const over = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [
        { documentRef: SALE, amount: 60 },
        { documentRef: SALE, amount: 50 },
      ]),
      creditor: side(B, [{ documentRef: PURCHASE, amount: 110 }]),
    });
    expect(over.isError).toBe(true);
    expect(over.text).toContain("сумма больше остатка");
    // Справочник «Валюты» в Рознице не опубликован (живая rtl и снимок): валюту не с чем сравнить — заметка, не отказ.
    const usd = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [{ documentRef: SALE_USD, amount: 1 }]),
      creditor: side(B, [{ documentRef: PURCHASE, amount: 1 }]),
    });
    expect(usd.isError, usd.text.slice(0, 300)).toBeFalsy();
    expect(JSON.stringify(usd.sc["notes"])).toContain("Валюта договоров не проверена");
    expect(s.posts).toEqual([]);
  });
});

describe("Розница: строки — по строкам остатка документа, с заказом (как «Заполнить»)", () => {
  it("сумма раскладывается: сначала без заказа, затем по заказу; заказ поставщику — ссылкой; больше остатка — отказ", async () => {
    const s = setup("rtl30");
    const r = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [{ documentRef: SALE_ORDER, amount: 90 }]),
      creditor: side(B, [{ documentRef: PURCHASE_ORDER, amount: 90 }]),
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    const p = r.sc["payload"] as Record<string, Array<Record<string, unknown>>>;
    expect(p["Дебитор"]!.map((x) => [x["Заказ"], x["СуммаРасчетов"], x["LineNumber"]])).toEqual([
      ["00000000-0000-0000-0000-000000000000", 30, "1"],
      [ORDER_C, 60, "2"],
    ]);
    expect(p["Дебитор"]![1]!["Заказ_Type"]).toBe("StandardODATA.Document_ЗаказПокупателя");
    expect(p["Кредитор"]).toEqual([
      expect.objectContaining({
        Заказ: ORDER_S,
        Заказ_Type: "StandardODATA.Document_ЗаказПоставщику",
        СуммаРасчетов: 90,
      }),
    ]);
    expect(s.fake.violations).toEqual([]);
    const over = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [{ documentRef: SALE_ORDER, amount: 100.01 }]),
      creditor: side(B, [{ documentRef: PURCHASE_ORDER, amount: 100.01 }]),
    });
    expect(over.isError).toBe(true);
    expect(over.text).toContain("сумма больше остатка");
    // Несколько строк по одному документу: отказ называет остаток документа и сумму строк, а не «нет остатка»
    // (ревью 806e7ac: третья строка получала «нет открытого долга», а «открыто» — остаток после первой строки).
    const lines = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [
        { documentRef: SALE_ORDER, amount: 60 },
        { documentRef: SALE_ORDER, amount: 40 },
        { documentRef: SALE_ORDER, amount: 1 },
      ]),
      creditor: side(B, [{ documentRef: PURCHASE_ORDER, amount: 101 }]),
    });
    expect(lines.isError).toBe(true);
    expect(lines.text).toContain("открыто 100, а в строках по нему — 101");
  });
});

describe("ревью 1.5.0, раунд 2: мелочи", () => {
  it("отказ по субконто называет corrCounterpartyRef, а не параметр денежных документов", async () => {
    const s = setup("bp30", { chart76: true });
    const r = await s.call(TOOL, {
      operation: "other",
      debtor: { ...side(A, [{ contractRef: A_BUY, amount: 1 }]), corrAccount: "76.09" },
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("corrCounterpartyRef");
  });

  it("регистр расчётов не опубликован — проведённый документ не превращается в ошибку", async () => {
    const s = setup("ut11", { hidden: ["AccumulationRegister_РасчетыСКлиентами_RecordType"] });
    const r = await s.call("write.document.post_document", {
      entitySet: "Document_ВзаимозачетЗадолженности",
      ref: DOC,
      confirm: true,
    });
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect(String(r.sc["movementsNote"]), r.text.slice(0, 400)).toContain("прочитать не удалось");
  });
});

describe("Управление торговлей: Взаимозачёт задолженности", () => {
  it("offset — «Бартер»: клиент против поставщика, строки — объекты расчётов, стабильный идентификатор строки", async () => {
    const s = setup("ut11");
    const r = await s.run({
      operation: "offset",
      debtor: side(A, [{ contractRef: A_BUY, amount: 15 }]),
      creditor: side(A, [{ contractRef: A_SUP, amount: 15 }]),
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    const body = s.posts[0]!.body;
    expect(body).toMatchObject({
      ВидОперации: "Бартер",
      ТипДебитора: "Клиент",
      ТипКредитора: "Поставщик",
      СуммаДокумента: 15,
    });
    const deb = (body["ДебиторскаяЗадолженность"] as Array<Record<string, unknown>>)[0]!;
    expect(deb).toMatchObject({
      ОбъектРасчетов_Key: OBJ_A_CLIENT,
      Партнер_Key: PA,
      ТипРасчетов: "РасчетыСКлиентом",
    });
    expect(String(deb["ИдентификаторСтроки"])).toMatch(/^[0-9a-f]{8}-[0-9a-f]{4}-5/);
    expect(s.fake.violations).toEqual([]);
  });

  it("transfer: долг — исходный объект в «Дебиторской»; аванс — в «Кредиторской» (так переносит 1С)", async () => {
    const s = setup("ut11");
    const args = (balance: string) => ({
      operation: "transfer",
      balance,
      from: side(A, [{ contractRef: A_BUY, amount: 11, toContractRef: B_BUY }]),
      to: { counterpartyRef: B },
    });
    const debt = await s.call(TOOL, args("customer_debt"));
    expect(debt.isError, debt.text.slice(0, 400)).toBeFalsy();
    const d = debt.sc["payload"] as Record<string, unknown>;
    expect(d).toMatchObject({ ВидОперации: "ПереносДолгаКлиентаМеждуКонтрагентами", КонтрагентДебитор: A });
    expect((d["ДебиторскаяЗадолженность"] as Array<Record<string, unknown>>)[0]!["ОбъектРасчетов_Key"]).toBe(
      OBJ_A_CLIENT,
    );
    const adv = await s.call(TOOL, args("customer_advance"));
    const a = adv.sc["payload"] as Record<string, unknown>;
    expect(a).toMatchObject({
      ВидОперации: "ПереносАвансаКлиентаМеждуКонтрагентами",
      КонтрагентДебитор: B,
      КонтрагентКредитор: A,
    });
    expect((a["КредиторскаяЗадолженность"] as Array<Record<string, unknown>>)[0]!["ОбъектРасчетов_Key"]).toBe(
      OBJ_A_CLIENT,
    );
    expect((a["ДебиторскаяЗадолженность"] as Array<Record<string, unknown>>)[0]!["ОбъектРасчетов_Key"]).toBe(
      OBJ_B_CLIENT,
    );
    expect(s.fake.violations).toEqual([]);
  });

  it("зачёт аванса, списание, объект не того вида расчётов, чужой партнёр — отказ", async () => {
    const s = setup("ut11");
    const adv = await s.call(TOOL, {
      operation: "advance_offset",
      balance: "customer_advance",
      advance: side(A, [{ contractRef: A_BUY, amount: 1 }]),
      debt: side(A, [{ contractRef: A_BUY, amount: 1 }]),
    });
    expect(adv.isError).toBe(true);
    expect(adv.text).toContain("transfer");
    const wo = await s.call(TOOL, {
      operation: "writeoff",
      balance: "customer_debt",
      from: side(A, [{ contractRef: A_BUY, amount: 1 }]),
    });
    expect(wo.isError).toBe(true);
    const type = await s.call(TOOL, {
      operation: "transfer",
      balance: "customer_debt",
      from: side(A, [{ contractRef: A_SUP, amount: 1, toContractRef: B_BUY }]),
      to: { counterpartyRef: B },
    });
    expect(type.isError).toBe(true);
    expect(type.text).toContain("РасчетыСКлиентом");
    const partner = await s.call(TOOL, {
      operation: "transfer",
      balance: "customer_debt",
      from: side(B, [{ contractRef: A_BUY, amount: 1, toContractRef: B_BUY }]),
      to: { counterpartyRef: B },
    });
    expect(partner.isError).toBe(true);
    expect(partner.text).toContain("другого партнёра");
    expect(s.posts).toEqual([]);
  });

  it("проведение сверяет движения по расчётам: оборот — две суммы документа", async () => {
    const good = setup("ut11", { movements: [15, -15] });
    const ok = await good.call("write.document.post_document", {
      entitySet: "Document_ВзаимозачетЗадолженности",
      ref: DOC,
      confirm: true,
    });
    expect(ok.isError, ok.text.slice(0, 400)).toBeFalsy();
    expect(ok.sc["movementsVerified"]).toBe(true);
    const bad = setup("ut11", { movements: [15] });
    const r = await bad.call("write.document.post_document", {
      entitySet: "Document_ВзаимозачетЗадолженности",
      ref: DOC,
      confirm: true,
    });
    expect(r.sc["movementsVerified"]).toBe(false);
  });
});

describe("Розница: Корректировка долга", () => {
  it("offset — «Взаимозачёт»: поставщик в «Контрагент», покупатель — в «Контрагент-источник», договор из документа", async () => {
    const s = setup("rtl30");
    const r = await s.run({
      operation: "offset",
      debtor: side(A, [{ documentRef: SALE, amount: 15 }]),
      creditor: side(B, [{ documentRef: PURCHASE, amount: 15 }]),
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    const body = s.posts[0]!.body;
    expect(body).toMatchObject({
      ВидОперации: "Взаимозачет",
      Контрагент_Key: B,
      КонтрагентИсточник_Key: A,
      СуммаРасчетов: 15,
    });
    expect((body["Дебитор"] as Array<Record<string, unknown>>)[0]).toMatchObject({
      Договор_Key: A_BUY,
      Документ: SALE,
      Документ_Type: "StandardODATA.Document_РасходнаяНакладная",
      ПризнакАванса: false,
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("advance_offset: аванс — платёж (договор из расшифровки) в «Дебитор», долг — накладная в «Кредитор»", async () => {
    const s = setup("rtl30");
    const r = await s.call(TOOL, {
      operation: "advance_offset",
      balance: "customer_advance",
      advance: side(A, [{ documentRef: CASH_IN, amount: 12 }]),
      debt: side(A, [{ documentRef: SALE, amount: 12 }]),
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    const p = r.sc["payload"] as Record<string, unknown>;
    expect(p["ВидОперации"]).toBe("ЗачетАвансовПокупателя");
    expect((p["Дебитор"] as Array<Record<string, unknown>>)[0]).toMatchObject({
      Документ: CASH_IN,
      Договор_Key: A_BUY,
      ПризнакАванса: true,
    });
    expect((p["Кредитор"] as Array<Record<string, unknown>>)[0]).toMatchObject({ Документ: SALE });
    const swapped = await s.call(TOOL, {
      operation: "advance_offset",
      balance: "customer_advance",
      advance: side(A, [{ documentRef: SALE, amount: 12 }]),
      debt: side(A, [{ documentRef: SALE, amount: 12 }]),
    });
    expect(swapped.isError).toBe(true);
    expect(swapped.text).toContain("нет открытого аванса");
  });

  it("без документа, чужой документ, списание, перенос аванса — отказ", async () => {
    const s = setup("rtl30");
    const noDoc = await s.call(TOOL, {
      operation: "offset",
      debtor: side(A, [{ contractRef: A_BUY, amount: 1 }]),
      creditor: side(B, [{ documentRef: PURCHASE, amount: 1 }]),
    });
    expect(noDoc.isError).toBe(true);
    expect(noDoc.text).toContain("documentRef");
    const foreign = await s.call(TOOL, {
      operation: "offset",
      debtor: side(B, [{ documentRef: SALE, amount: 1 }]),
      creditor: side(B, [{ documentRef: PURCHASE, amount: 1 }]),
    });
    expect(foreign.isError).toBe(true);
    expect(foreign.text).toContain("другого контрагента");
    const wo = await s.call(TOOL, {
      operation: "writeoff",
      balance: "customer_debt",
      from: side(A, [{ documentRef: SALE, amount: 1 }]),
    });
    expect(wo.isError).toBe(true);
    expect(wo.text).toContain("план счетов");
    const adv = await s.call(TOOL, {
      operation: "transfer",
      balance: "customer_advance",
      from: side(A, [{ documentRef: CASH_IN, amount: 1, toContractRef: B_BUY }]),
      to: { counterpartyRef: B },
    });
    expect(adv.isError).toBe(true);
    expect(s.posts).toEqual([]);
  });

  it("transfer: переуступка долга покупателя — договор получателя в шапке", async () => {
    const s = setup("rtl30");
    const r = await s.call(TOOL, {
      operation: "transfer",
      balance: "customer_debt",
      from: side(A, [{ documentRef: SALE, amount: 14, toContractRef: B_BUY }]),
      to: { counterpartyRef: B },
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({
      ВидОперации: "ПереуступкаДолгаПокупателя",
      Контрагент_Key: B,
      КонтрагентИсточник_Key: A,
      Договор_Key: B_BUY,
    });
    const wrong = await s.call(TOOL, {
      operation: "transfer",
      balance: "customer_debt",
      from: side(A, [{ documentRef: SALE, amount: 14, toContractRef: B_SUP }]),
      to: { counterpartyRef: B },
    });
    expect(wrong.isError).toBe(true);
    expect(wrong.text).toContain("СПокупателем");
  });
});
