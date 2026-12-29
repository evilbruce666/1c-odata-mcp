import { afterEach, describe, expect, it, vi } from "vitest";
import { ODataError } from "../src/odata/errors.js";
import { callTool } from "./helpers/call-tool.js";
import { g } from "./helpers/mini-1c.js";

/** Учётная политика и счета групп (КА 2). Структура регистров — с живой КА 2.6, 29.12.2026; данные вымышленные. */
afterEach(() => vi.unstubAllGlobals());

type Row = Record<string, unknown>;
type Tables = Record<string, Row[]>;
const [ORG, ORG2, METAL, GOODS, SHOP, A41, A10, RATE] = [
  g("a", 1),
  g("a", 2),
  g("b", 1),
  g("b", 2),
  g("c", 1),
  g("d", 1),
  g("d", 2),
  g("e", 1),
];
const NONE = "00000000-0000-0000-0000-000000000000";
const R = (n: string) => `InformationRegister_${n}`;
const REGIME = R("НастройкиСистемыНалогообложения");
const USN = R("НастройкиУчетаУСН");
const ACC = R("ПорядокОтраженияНаСчетахУчета");
const at = (d: string) => `${d}T00:00:00`;

const base = (): Tables => ({
  Catalog_Организации: [
    { Ref_Key: ORG, Description: "Тест УСН", DeletionMark: false },
    { Ref_Key: ORG2, Description: "Тест ОСНО", DeletionMark: false },
  ],
  Catalog_СтавкиНДС: [{ Ref_Key: RATE, Description: "5%" }],
  [REGIME]: [
    {
      Period: at("2026-12-01"),
      Организация_Key: ORG,
      СистемаНалогообложения: "Упрощенная",
      ПрименяетсяПСН: true,
    },
    {
      Period: at("2026-12-01"),
      Организация_Key: ORG2,
      СистемаНалогообложения: "Общая",
      ПрименяетсяПСН: false,
    },
  ],
  [USN]: [
    {
      Period: at("2026-10-01"),
      Организация_Key: ORG,
      ОбъектНалогообложенияУСН: "Доходы",
      СтавкаНалогаУСН: 6,
    },
  ],
  [R("УчетнаяПолитикаБухУчета")]: [
    { Period: at("2026-01-01"), Организация_Key: ORG2, ВедетсяУчетПостоянныхИВременныхРазниц: false },
  ],
  [R("НастройкиУчетаНДСПриУСН")]: [{ Period: at("2026-01-01"), Организация_Key: ORG, СтавкаНДС_Key: RATE }],
});

/** Как настоящая 1С: отбор по организации и дате, новые первыми. */
const serve = (tables: Tables) => (q: { base: string; params: URLSearchParams }) => {
  const f = q.params.get("$filter") ?? "";
  const until = /Period le datetime'([^']+)'/.exec(f)?.[1];
  const org = /Организация_Key eq guid'([^']+)'/.exec(f)?.[1];
  return (tables[q.base] ?? [])
    .filter((r) => !until || String(r["Period"]) <= until)
    .filter((r) => !org || r["Организация_Key"] === org)
    .sort((a, b) => String(b["Period"] ?? "").localeCompare(String(a["Period"] ?? "")));
};
interface Section extends Row {
  status: string;
}
interface Policy {
  organizations: Array<{
    name: string;
    taxRegime?: { regimes: string[]; system?: string };
    taxRegimeNotes?: string[];
    sections: Record<string, Section>;
  }>;
  notes: string[];
}
const policy = async (tables: Tables, args: Row = {}, hidden: string[] = []) => {
  const r = await callTool(
    "read.accounting.get_accounting_policy",
    { asOf: "2026-12-31", ...args },
    serve(tables),
    "ka26",
    hidden,
  );
  expect(r.violations).toEqual([]);
  expect(r.result.isError, r.result.content?.[0]?.text).toBeFalsy();
  return { ...r, data: r.result.structuredContent as unknown as Policy };
};

describe("учётная политика КА", () => {
  it("режим, объект и ставка УСН берутся из двух регистров, патент — из своего поля", async () => {
    const { data } = await policy(base());
    const [usn, osno] = data.organizations;
    expect(usn!.taxRegime).toMatchObject({ regimes: ["usn_income", "psn"], system: "Упрощенная" });
    expect(usn!.sections["usn"]).toEqual({ status: "set", from: "2026-10-01", object: "Доходы", rate: 6 });
    expect(usn!.sections["vatOnUsn"]).toMatchObject({ status: "set", rate: "5%" });
    expect(osno!.taxRegime).toMatchObject({ regimes: [], system: "Общая" });
    expect(osno!.sections["accounting"]).toMatchObject({ status: "set", pbu18: false });
  });

  it("закрытый регистр — «не прочитано», пустой — «не задано»", async () => {
    const closed = R("НастройкиУчетаНДС");
    const { data } = await policy(base(), {}, [closed]);
    const s = data.organizations[0]!.sections;
    expect(s["vat"]!.status).toBe("not_read");
    expect(s["vat"]!["reason"]).toContain(closed);
    expect(s["profitTax"]!.status).toBe("not_set");
    expect(data.notes.join(" ")).toMatch(/не значит, что настройка не задана/);
  });

  it("закрыт сам регистр режима — ответ это называет", async () => {
    const { data } = await policy(base(), {}, [REGIME]);
    expect(data.organizations[0]!.taxRegime).toBeUndefined();
    expect(data.organizations[0]!.taxRegimeNotes?.[0]).toMatch(/не прочитан.*закрыт в OData/);
  });

  it("закрыт регистр УСН — объект не выдаётся за незаполненный", async () => {
    const { data } = await policy(base(), {}, [USN]);
    expect(data.organizations[0]!.taxRegime?.regimes).toEqual(["psn"]);
    expect(data.organizations[0]!.taxRegimeNotes?.join()).toMatch(/Объект УСН не прочитан/);
  });

  it("дата и организация меняют ответ: будущая запись не действует", async () => {
    const t = base();
    t[USN]!.push({
      Period: at("2027-01-01"),
      Организация_Key: ORG,
      ОбъектНалогообложенияУСН: "ДоходыМинусРасходы",
      СтавкаНалогаУСН: 15,
    });
    const rate = async (asOf: string) =>
      (await policy(t, { asOf, organization: "Тест УСН" })).data.organizations.map(
        (o) => o.sections["usn"]!["rate"],
      );
    await expect(rate("2026-12-31")).resolves.toEqual([6]);
    await expect(rate("2027-01-01")).resolves.toEqual([15]);
    const regimes = async (asOf: string) =>
      (await policy(t, { asOf })).data.organizations[0]!.taxRegime?.regimes;
    await expect(regimes("2026-12-31")).resolves.toEqual(["usn_income", "psn"]);
    await expect(regimes("2027-01-01")).resolves.toEqual(["usn_income_expense", "psn"]);
  });

  it("нет прав на один регистр — остальные прочитаны", async () => {
    const own = serve(base());
    const { result } = await callTool(
      "read.accounting.get_accounting_policy",
      { asOf: "2026-12-31" },
      (q) => {
        if (q.base === R("НастройкиУчетаНДС")) throw new ODataError({ kind: "auth", message: "нет прав" });
        return own(q);
      },
      "ka26",
    );
    const s = (result.structuredContent as unknown as Policy | undefined)?.organizations[0]!.sections;
    expect(s?.["vat"]!.status).toBe("not_read");
    expect(s?.["usn"]!.status).toBe("set");
  });

  const denied = (tool: string, register: string, kind: "auth" | "timeout" = "auth") => {
    const own = serve(base());
    return callTool(
      tool,
      tool.endsWith("policy") ? { asOf: "2026-12-31" } : { organization: "Тест УСН" },
      (q) => {
        if (q.base === register) throw new ODataError({ kind, message: "нет прав" });
        return own(q);
      },
      "ka26",
    );
  };

  it("нет прав на регистр УСН — система налогообложения остаётся, объект назван непрочитанным", async () => {
    const { result } = await denied("read.accounting.get_accounting_policy", USN);
    expect(result.isError, result.content?.[0]?.text).toBeFalsy();
    const org = (result.structuredContent as unknown as Policy).organizations[0]!;
    expect(org.taxRegime).toMatchObject({ regimes: ["psn"], system: "Упрощенная" });
    expect(org.taxRegimeNotes?.join()).toMatch(/Объект УСН не прочитан.*нет прав/);
    expect(org.sections["usn"]!.status).toBe("not_read");
    expect(org.sections["vatOnUsn"]!.status).toBe("set");
  });

  it("нет прав на регистр режима — остальные разделы прочитаны", async () => {
    const { result } = await denied("read.accounting.get_accounting_policy", REGIME);
    expect(result.isError, result.content?.[0]?.text).toBeFalsy();
    const org = (result.structuredContent as unknown as Policy).organizations[0]!;
    expect(org.taxRegime).toBeUndefined();
    expect(org.taxRegimeNotes?.join()).toMatch(/Режим налогообложения не прочитан: .*нет прав/);
    expect(org.sections["usn"]!.status).toBe("set");
  });

  it("потеря связи на регистре УСН — ошибка вызова, а не «не прочитано»", async () => {
    const { result } = await denied("read.accounting.get_accounting_policy", USN, "timeout");
    expect(result.isError).toBe(true);
  });

  it("карточка организации: нет прав на регистр УСН — режим не пропадает", async () => {
    const { result } = await denied("read.organization.get_organization_card", USN);
    const card = result.structuredContent as unknown as { taxRegime?: { system?: string } };
    expect(card.taxRegime?.system, result.content?.[0]?.text).toBe("Упрощенная");
  });
});

const line = (extra: Row): Row => ({
  Period: at("2026-12-01"),
  Организация_Key: NONE,
  АналитикаУчета: METAL,
  АналитикаУчета_Type: "StandardODATA.Catalog_ГруппыФинансовогоУчетаНоменклатуры",
  МестоУчета: "",
  МестоУчета_Type: "StandardODATA.Undefined",
  ВидСчета: "НаСкладе",
  Долгосрочный: false,
  СчетУчета_Key: A41,
  ...extra,
});
const shop = { МестоУчета: SHOP, МестоУчета_Type: "StandardODATA.Catalog_Склады", СчетУчета_Key: A10 };
const groupTables = (rows: Row[]): Tables => ({
  ...base(),
  Catalog_ГруппыФинансовогоУчетаНоменклатуры: [
    { Ref_Key: METAL, Description: "Металл", IsFolder: false, DeletionMark: false },
    { Ref_Key: GOODS, Description: "Товары", IsFolder: false, DeletionMark: false },
  ],
  Catalog_Склады: [{ Ref_Key: SHOP, Description: "Цех" }],
  ChartOfAccounts_Хозрасчетный: [
    { Ref_Key: A41, Code: "41.01" },
    { Ref_Key: A10, Code: "10.01" },
  ],
  [ACC]: rows,
});
interface Groups {
  groups: Array<{
    name: string;
    accounts: Array<{ account?: string; place?: { name?: string }; organization?: Row }>;
  }>;
  withoutAccounts: Array<{ name: string }>;
}
const accounts = async (rows: Row[], args: Row = {}, hidden: string[] = []) => {
  const r = await callTool(
    "read.accounting.get_item_group_accounts",
    { asOf: "2026-12-31", ...args },
    serve(groupTables(rows)),
    "ka26",
    hidden,
  );
  expect(r.violations).toEqual([]);
  return { result: r.result, data: r.result.structuredContent as unknown as Groups };
};

describe("счета групп финансового учёта", () => {
  it("общий счёт 41.01 и уточнение для склада 10.01; группы без счетов названы", async () => {
    const { data } = await accounts([line({}), line(shop)]);
    expect(data.groups).toHaveLength(1);
    expect(data.groups[0]!.accounts.map((a) => [a.account, a.place?.name])).toEqual([
      ["41.01", undefined],
      ["10.01", "Цех"],
    ]);
    expect(data.withoutAccounts.map((x) => x.name)).toEqual(["Товары"]);
  });

  it("действует последняя запись; снятый счёт — это «не задан»", async () => {
    const later = (extra: Row) => line({ Period: at("2026-12-15"), ...extra });
    const changed = await accounts([line({}), later({ СчетУчета_Key: A10 })]);
    expect(changed.data.groups[0]!.accounts.map((a) => a.account)).toEqual(["10.01"]);
    const removed = await accounts([line({}), later({ СчетУчета_Key: NONE })]);
    expect(removed.data.withoutAccounts.map((x) => x.name)).toEqual(["Металл", "Товары"]);
  });

  it("group, organization и asOf меняют ответ", async () => {
    const rows = [line({}), line({ Организация_Key: ORG2, СчетУчета_Key: A10 })];
    const codes = async (args: Row) =>
      (await accounts(rows, args)).data.groups.flatMap((x) => x.accounts.map((a) => a.account));
    await expect(codes({})).resolves.toEqual(["41.01", "10.01"]);
    await expect(codes({ organization: "Тест УСН" })).resolves.toEqual(["41.01"]);
    await expect(codes({ asOf: "2026-11-30" })).resolves.toEqual([]);
    await expect(codes({ group: "товар" })).resolves.toEqual([]);
  });

  it("закрытый регистр — отказ «не прочитаны», а не пустой список", async () => {
    const { result } = await accounts([], {}, [ACC]);
    expect(result.isError).toBe(true);
    expect(result.content![0]!.text).toMatch(/не прочитаны.*не значит, что счета не заданы/s);
  });

  it("неизвестная группа — отказ со списком", async () => {
    const { result } = await accounts([line({})], { group: "Нет такой" });
    expect(result.isError).toBe(true);
    expect(result.content![0]!.text).toMatch(/Металл, Товары/);
  });
});
