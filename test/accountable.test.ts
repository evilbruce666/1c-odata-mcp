import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeQuery } from "./helpers/fake-1c.js";

/**
 * Подотчётные деньги в Бухгалтерии (src/odata/accountable.ts). В документах рабочей БП 3.0 (ooo, 16.12.2026) у РКО
 * «Выдача подотчётному лицу» и списания «Перечисление подотчётному лицу» получатель — физическое лицо
 * (Контрагент_Type = Catalog_ФизическиеЛица), без договора и расшифровки по договору; проводка Дт 71.01. Раньше
 * коннектор писал сюда ссылку с типом «Контрагенты».
 */

const g = (p: string, n: number) => `${p.repeat(8)}-0000-0000-0000-${String(n).padStart(12, "0")}`;
const PERSON = g("a", 1);
const PERSON2 = g("a", 2);
const CARD = g("b", 1);
const CARD2 = g("b", 2);
const CP = g("c", 1);
const PERSON_TYPE = "StandardODATA.Catalog_ФизическиеЛица";

function setup(o: { cards?: Array<Record<string, unknown>> } = {}) {
  const persons = [
    {
      Ref_Key: PERSON,
      Description: "Петров Пётр Петрович",
      Code: "1",
      ИНН: "770000000001",
      DeletionMark: false,
    },
    { Ref_Key: PERSON2, Description: "Иванова Анна", Code: "2", ИНН: "", DeletionMark: false },
  ];
  const cards = o.cards ?? [{ Ref_Key: CARD, НомерСчета: "40817810000000002710", Owner: PERSON }];
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-acc-")),
    },
    {
      data: (q: FakeQuery) => {
        if (q.fn) return undefined;
        const f = q.params.get("$filter") ?? "";
        if (q.base === "Catalog_ФизическиеЛица") {
          const ref = /Ref_Key eq guid'([^']+)'/.exec(f)?.[1];
          const name = /Description eq '([^']*)'/.exec(f)?.[1];
          const code = /Code eq '([^']*)'/.exec(f)?.[1];
          const part = /substringof\('([^']*)',\s*Description\)/.exec(f)?.[1];
          return persons.filter(
            (p) =>
              (!ref || p.Ref_Key === ref) &&
              (name === undefined || p.Description === name) &&
              (code === undefined || p.Code === code) &&
              (part === undefined || p.Description.toLowerCase().includes(part.toLowerCase())),
          );
        }
        if (q.base === "Catalog_БанковскиеСчета") {
          const owner = /Owner eq cast\(guid'([^']+)'/.exec(f)?.[1];
          return owner ? cards.filter((c) => c["Owner"] === owner) : undefined;
        }
        return undefined;
      },
    },
  );
  const tools = (
    createServer(fake.ctx) as unknown as {
      _registeredTools: Record<
        string,
        {
          inputSchema: { parse: (v: unknown) => Record<string, unknown> };
          handler: (
            a: unknown,
            e: unknown,
          ) => Promise<{
            isError?: boolean;
            structuredContent?: Record<string, unknown>;
            content?: { text: string }[];
          }>;
        }
      >;
    }
  )._registeredTools;
  const call = async (name: string, args: Record<string, unknown>) => {
    const t = tools[name]!;
    const r = await t.handler(t.inputSchema.parse(args), {});
    return {
      err: !!r.isError,
      sc: r.structuredContent ?? {},
      text: r.content?.map((c) => c.text).join("") ?? "",
    };
  };
  return { call, fake };
}
const payloadOf = (r: { sc: Record<string, unknown> }) => r.sc["payload"] as Record<string, unknown>;

describe("подотчётные деньги — Бухгалтерия", () => {
  it("РКО «Выдача подотчётному лицу»: получатель — физическое лицо, без договора и расшифровки", async () => {
    const s = setup();
    const r = await s.call("write.money.create_cash_payment", {
      operationKind: "ВыдачаПодотчетномуЛицу",
      amount: 1000,
      person: "Петров Пётр Петрович",
    });
    expect(r.err, r.text).toBe(false);
    const p = payloadOf(r);
    expect(p).toMatchObject({
      ВидОперации: "ВыдачаПодотчетномуЛицу",
      Контрагент: PERSON,
      Контрагент_Type: PERSON_TYPE,
    });
    expect(p).not.toHaveProperty("ДоговорКонтрагента_Key");
    expect(p).not.toHaveProperty("РасшифровкаПлатежа");
    expect(s.fake.violations).toEqual([]);
  });

  it("ПКО «Возврат от подотчётного лица» и поступление на счёт — то же", async () => {
    const s = setup();
    for (const name of ["write.money.create_cash_receipt", "write.money.create_payment"]) {
      const r = await s.call(name, {
        operationKind: "ВозвратОтПодотчетногоЛица",
        amount: 50,
        person: PERSON,
      });
      expect(r.err, `${name}: ${r.text}`).toBe(false);
      expect(payloadOf(r)).toMatchObject({ Контрагент: PERSON, Контрагент_Type: PERSON_TYPE });
      expect(payloadOf(r)).not.toHaveProperty("ДоговорКонтрагента_Key");
    }
    expect(s.fake.violations).toEqual([]);
  });

  it("отказы до записи: без person, с контрагентом, person у неподотчётной операции", async () => {
    const s = setup();
    const cases: Array<[string, Record<string, unknown>, string]> = [
      ["write.money.create_cash_payment", { operationKind: "ВыдачаПодотчетномуЛицу" }, "укажите person"],
      [
        "write.money.create_cash_payment",
        { operationKind: "ВыдачаПодотчетномуЛицу", person: PERSON, counterpartyRef: CP },
        "counterpartyRef и contractRef уберите",
      ],
      [
        "write.money.create_bank_writeoff",
        { operationKind: "ПрочееСписание", person: PERSON, corrAccount: "91.02" },
        "только для подотчётных операций",
      ],
      [
        "write.money.create_cash_payment",
        { operationKind: "ВыдачаПодотчетномуЛицу", person: "Сидоров" },
        "не найдено",
      ],
      [
        "write.money.create_cash_payment",
        { operationKind: "ВыдачаПодотчетномуЛицу", person: PERSON, corrAccount: "91.02" },
        "corrAccount и otherItemRef не применяются",
      ],
      [
        "write.money.create_bank_writeoff",
        { operationKind: "ВыдачаПодотчетномуЛицу", person: PERSON },
        "вид операции другого документа",
      ],
      [
        "write.money.create_cash_receipt",
        { operationKind: "ВыдачаПодотчетномуЛицу", person: PERSON },
        "вид операции другого документа",
      ],
      [
        "write.money.create_bank_writeoff",
        {
          operationKind: "ОплатаПоставщику",
          counterpartyRef: CP,
          contractRef: CP,
          personBankAccount: "2710",
        },
        "personBankAccount — только",
      ],
    ];
    for (const [name, args, text] of cases) {
      const r = await s.call(name, { amount: 10, ...args });
      expect(r.err, JSON.stringify(args)).toBe(true);
      expect(r.text).toContain(text);
    }
    expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });

  it("списание «Перечисление подотчётному лицу»: счёт получателя — единственная карта лица", async () => {
    const s = setup();
    const r = await s.call("write.money.create_bank_writeoff", {
      operationKind: "ПеречислениеПодотчетномуЛицу",
      amount: 8808,
      person: PERSON,
      purposeText: "Возмещение по авансовому отчёту",
    });
    expect(r.err, r.text).toBe(false);
    expect(payloadOf(r)).toMatchObject({
      Контрагент: PERSON,
      Контрагент_Type: PERSON_TYPE,
      СчетКонтрагента_Key: CARD,
      СуммаДокумента: 8808,
    });
    // Строка расшифровки с суммой документа: без неё 1С добавляет нулевую, и сверка суммы останавливает проведение.
    expect(payloadOf(r)["РасшифровкаПлатежа"]).toEqual([{ LineNumber: 1, СуммаПлатежа: 8808 }]);
    expect(s.fake.violations).toEqual([]);
  });

  it("несколько карт: без уточнения — предупреждение, по последним цифрам — нужная, чужие цифры — отказ", async () => {
    const s = setup({
      cards: [
        { Ref_Key: CARD, НомерСчета: "40817810000000002710", Owner: PERSON },
        { Ref_Key: CARD2, НомерСчета: "40817810000000009999", Owner: PERSON },
      ],
    });
    const base = { operationKind: "ПеречислениеПодотчетномуЛицу", amount: 1, person: PERSON };
    const plain = await s.call("write.money.create_bank_writeoff", base);
    expect(plain.err, plain.text).toBe(false);
    expect(payloadOf(plain)).not.toHaveProperty("СчетКонтрагента_Key");
    expect(JSON.stringify(plain.sc["notes"])).toContain("несколько счетов (••2710, ••9999)");
    const pick = await s.call("write.money.create_bank_writeoff", { ...base, personBankAccount: "9999" });
    expect(payloadOf(pick)).toMatchObject({ СчетКонтрагента_Key: CARD2 });
    const bad = await s.call("write.money.create_bank_writeoff", { ...base, personBankAccount: "1234" });
    expect(bad.err).toBe(true);
    expect(bad.text).toContain("нет счёта, оканчивающегося на 1234");
  });

  it("платёжное поручение подотчётному лицу: получатель, карта, текст и ИНН — из физического лица", async () => {
    const s = setup();
    const r = await s.call("write.money.create_payout_order", {
      operationKind: "ПеречислениеПодотчетномуЛицу",
      person: "Петров Пётр Петрович",
      amount: 8808,
      number: "ZZ-1",
      purposeText: "Перевод на карту в возмещение расходов по авансовому отчёту",
    });
    expect(r.err, r.text).toBe(false);
    expect(payloadOf(r)).toMatchObject({
      Контрагент: PERSON,
      Контрагент_Type: PERSON_TYPE,
      СчетКонтрагента_Key: CARD,
      ТекстПолучателя: "Петров Пётр Петрович",
      ИННПолучателя: "770000000001",
    });
    expect(payloadOf(r)).not.toHaveProperty("ДоговорКонтрагента_Key");
    expect(s.fake.violations).toEqual([]);
    // Без карты банк платёж не примет — отказ.
    const none = await s.call("write.money.create_payout_order", {
      operationKind: "ПеречислениеПодотчетномуЛицу",
      person: PERSON2,
      amount: 1,
      number: "ZZ-2",
      purposeText: "x",
    });
    expect(none.err).toBe(true);
    expect(none.text).toContain("нет банковского счёта");
    // Контрагенту — как раньше: без получателя и текста — отказ.
    const cp = await s.call("write.money.create_payout_order", {
      amount: 1,
      number: "ZZ-3",
      purposeText: "x",
    });
    expect(cp.err).toBe(true);
    expect(cp.text).toContain("counterpartyRef");
  });
});
