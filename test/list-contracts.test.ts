import { describe, expect, it } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Договоры контрагента (read.counterparty.list_contracts). Ref_Key договора нужен в contractRef инструментов записи,
 * а до этого инструмента договоры в ядре было нечем показать. В БП договор подчинён контрагенту (Owner_Key) и бывает
 * группой; в УТ — ссылка Контрагент_Key, ТипДоговора и Статус.
 */

const g = (p: string, n: number) => `${p.repeat(8)}-0000-0000-0000-${String(n).padStart(12, "0")}`;
const CP = g("e", 1);
const OTHER = g("e", 2);
const ORG1 = g("b", 1);
const ORG2 = g("b", 2);
const RUB = g("a", 1);
const USD = g("a", 2);
const CONTRACTS = "Catalog_ДоговорыКонтрагентов";

type Row = Record<string, unknown>;

/** Отбор подделки: те условия, что ставит инструмент (владелец, организация, пометка, группа). */
function filtered(rows: Row[], q: FakeQuery, owner: string): Row[] {
  const f = q.params.get("$filter") ?? "";
  const guid = (field: string) => new RegExp(`${field} eq guid'([0-9a-f-]+)'`).exec(f)?.[1];
  const ownerRef = guid(owner);
  const org = guid("Организация_Key");
  return rows.filter(
    (r) =>
      (!ownerRef || r[owner] === ownerRef) &&
      (!org || r["Организация_Key"] === org) &&
      (!f.includes("DeletionMark eq false") || r["DeletionMark"] !== true) &&
      (!f.includes("IsFolder eq false") || r["IsFolder"] !== true),
  );
}

function setup(schema: FakeSchema, contracts: Row[]) {
  const owner = schema === "bp30" ? "Owner_Key" : "Контрагент_Key";
  const queries: FakeQuery[] = [];
  const fake = fake1C(
    {},
    {
      schema,
      data: (q) => {
        if (q.base === CONTRACTS) {
          queries.push(q);
          return filtered(contracts, q, owner);
        }
        if (q.base === "Catalog_Организации")
          return [
            { Ref_Key: ORG1, Description: "ТЕСТ", ИНН: "7700000001" },
            { Ref_Key: ORG2, Description: "Вторая", ИНН: "7700000002" },
          ];
        if (q.base === "Catalog_Валюты")
          return [
            { Ref_Key: RUB, Description: "руб." },
            { Ref_Key: USD, Description: "USD" },
          ];
        return undefined;
      },
    },
  );
  const call = async (args: Record<string, unknown>) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name: "read.counterparty.list_contracts", arguments: args })) as {
      isError?: boolean;
      structuredContent: { rows: Row[]; truncated: boolean };
      content: { text: string }[];
    };
    await client.close();
    return { ...r, text: r.content.map((c) => c.text).join("\n") };
  };
  return { call, queries, fake };
}

describe("list_contracts — Бухгалтерия 3.0", () => {
  const rows: Row[] = [
    {
      Ref_Key: g("c", 1),
      Description: "Договор поставки № 15",
      Owner_Key: CP,
      Номер: "15",
      Дата: "2026-03-01T00:00:00",
      ВидДоговора: "СПоставщиком",
      Организация_Key: ORG1,
      ВалютаВзаиморасчетов_Key: RUB,
      СрокДействия: "2026-12-31T00:00:00",
      ДоговорЗакрыт: false,
      DeletionMark: false,
      IsFolder: false,
    },
    {
      Ref_Key: g("c", 2),
      Description: "Основной договор",
      Owner_Key: CP,
      Номер: "",
      Дата: "0001-01-01T00:00:00",
      ВидДоговора: "СПокупателем",
      Организация_Key: ORG2,
      ВалютаВзаиморасчетов_Key: USD,
      СрокДействия: "0001-01-01T00:00:00",
      ДоговорЗакрыт: true,
      DeletionMark: false,
      IsFolder: false,
    },
    { Ref_Key: g("c", 3), Description: "Удалённый", Owner_Key: CP, DeletionMark: true, IsFolder: false },
    {
      Ref_Key: g("c", 4),
      Description: "Группа договоров",
      Owner_Key: CP,
      DeletionMark: false,
      IsFolder: true,
    },
    { Ref_Key: g("c", 5), Description: "Чужой", Owner_Key: OTHER, DeletionMark: false, IsFolder: false },
  ];

  it("договоры контрагента с видом, организацией и валютой; без групп, чужих и удалённых", async () => {
    const s = setup("bp30", rows);
    const r = await s.call({ counterpartyRef: CP });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent.rows).toEqual([
      {
        ref: g("c", 1),
        name: "Договор поставки № 15",
        number: "15",
        date: "2026-03-01",
        kind: "СПоставщиком",
        role: "поставщик",
        organization: "ТЕСТ",
        organizationRef: ORG1,
        currency: "руб.",
        currencyRef: RUB,
        validTo: "2026-12-31",
        closed: false,
      },
      {
        ref: g("c", 2),
        name: "Основной договор",
        kind: "СПокупателем",
        role: "покупатель",
        organization: "Вторая",
        organizationRef: ORG2,
        currency: "USD",
        currencyRef: USD,
        closed: true,
      },
    ]);
    expect(s.fake.violations).toEqual([]);
    const f = s.queries[0]!.params.get("$filter")!;
    expect(f).toContain(`Owner_Key eq guid'${CP}'`);
    expect(f).toContain("IsFolder eq false");
  });

  it("organization сужает до договоров организации; includeDeleted показывает помеченные", async () => {
    const s = setup("bp30", rows);
    const org = await s.call({ counterpartyRef: CP, organization: "Вторая" });
    expect(org.structuredContent.rows.map((x) => x["ref"])).toEqual([g("c", 2)]);
    const del = await s.call({ counterpartyRef: `{${CP}}`, includeDeleted: true });
    expect(del.structuredContent.rows.map((x) => x["ref"])).toEqual([g("c", 1), g("c", 2), g("c", 3)]);
    expect(del.structuredContent.rows[2]).toMatchObject({ deletionMark: true });
  });

  it("не GUID в counterpartyRef — отказ без запроса договоров", async () => {
    const s = setup("bp30", rows);
    const r = await s.call({ counterpartyRef: "Ромашка" });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("find_counterparty");
    expect(s.queries).toEqual([]);
  });
});

describe("list_contracts — Управление торговлей 11", () => {
  it("ссылка Контрагент_Key, тип договора, статус и партнёр", async () => {
    const PARTNER = g("d", 1);
    const s = setup("ut11", [
      {
        Ref_Key: g("c", 1),
        Description: "Договор 7",
        Контрагент_Key: CP,
        Партнер_Key: PARTNER,
        Номер: "7",
        Дата: "2026-05-05T00:00:00",
        ТипДоговора: "СПокупателем",
        Статус: "Закрыт",
        Организация_Key: ORG1,
        ВалютаВзаиморасчетов_Key: RUB,
        ДатаОкончанияДействия: "2027-01-31T00:00:00",
        DeletionMark: false,
      },
      {
        Ref_Key: g("c", 3),
        Description: "Без статуса",
        Контрагент_Key: CP,
        ТипДоговора: "СКомитентомНаЗакупку",
        Статус: "",
        DeletionMark: false,
      },
      { Ref_Key: g("c", 2), Description: "Чужой", Контрагент_Key: OTHER, DeletionMark: false },
    ]);
    const r = await s.call({ counterpartyRef: CP });
    expect(r.isError, r.text).toBeFalsy();
    expect(r.structuredContent.rows).toEqual([
      {
        ref: g("c", 1),
        name: "Договор 7",
        number: "7",
        date: "2026-05-05",
        kind: "СПокупателем",
        role: "покупатель",
        organization: "ТЕСТ",
        organizationRef: ORG1,
        currency: "руб.",
        currencyRef: RUB,
        partnerRef: PARTNER,
        validTo: "2027-01-31",
        status: "Закрыт",
        closed: true,
      },
      // Пустой статус — без поля status и без признака «закрыт».
      { ref: g("c", 3), name: "Без статуса", kind: "СКомитентомНаЗакупку", role: "комитент на закупку" },
    ]);
    expect(s.fake.violations).toEqual([]);
    const f = s.queries[0]!.params.get("$filter")!;
    expect(f).toContain(`Контрагент_Key eq guid'${CP}'`);
    expect(f).not.toContain("IsFolder");
  });
});
