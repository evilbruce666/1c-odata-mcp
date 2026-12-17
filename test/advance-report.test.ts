import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { createServer } from "../src/mcp/server.js";
import { fake1C } from "./helpers/fake-1c.js";
import { A1904, A4401, ACCOUNTS, CATALOG, COST, DEPT, KINDS, byFilter, g } from "./helpers/bp-analytics.js";

/**
 * Авансовый отчёт в Бухгалтерии (create_advance_report). Как его заполняет 1С на рабочих БП 3.0 (16.12.2026, ip и ooo,
 * 4 отчёта): вид операции «Покупка, оплата, прочее», физическое лицо в шапке; во вкладке «Прочее» — вид, номер и дата
 * документа расхода, содержание, сумма, счёт затрат 26 со статьёй затрат и подразделением, те же счёт и статья НУ,
 * НДС 19.04 «Списывается»; проводка Дт 26 Кт 71.01 по физическому лицу.
 */

const PERSON = g("9", 1);
const OTHER_REPORT = g("8", 1);
const SET = "Document_АвансовыйОтчет";

function setup(o: { previous?: boolean; posted?: boolean } = {}) {
  const persons = [{ Ref_Key: PERSON, Description: "Петров Пётр Петрович", Code: "1", DeletionMark: false }];
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-adv-")),
    },
    {
      data: (q) => {
        if (q.fn) return undefined;
        if (q.base === "ChartOfAccounts_Хозрасчетный") {
          const code = /Code eq '([^']*)'/.exec(q.params.get("$filter") ?? "")?.[1];
          return code === undefined ? ACCOUNTS : ACCOUNTS.filter((a) => a.Code === code);
        }
        if (q.base === "ChartOfCharacteristicTypes_ВидыСубконтоХозрасчетные") return KINDS;
        if (CATALOG[q.base]) return byFilter(CATALOG[q.base]!, q);
        if (q.base === "Catalog_ФизическиеЛица") return byFilter(persons, q);
        // Другой отчёт того же лица с чеком № 914 от 09.12.2026.
        if (q.base === `${SET}_Прочее`)
          return o.previous && (q.params.get("$filter") ?? "").includes("'914'")
            ? [
                {
                  Ref_Key: OTHER_REPORT,
                  НомерВходящегоДокумента: "914",
                  ДатаВходящегоДокумента: "2026-12-09T00:00:00",
                },
              ]
            : [];
        if (q.base === SET && o.posted !== undefined)
          return [
            {
              Ref_Key: OTHER_REPORT,
              Posted: o.posted,
              Организация_Key: PERSON,
              Прочее: [{ LineNumber: "1", Сумма: 100 }],
            },
          ];
        if (q.base === SET)
          return o.previous
            ? [{ Ref_Key: OTHER_REPORT, Number: "КСБП-000100", Date: "2026-12-10T12:00:00" }]
            : [];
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
const receipt = (n: string, date: string, amount: number) => ({
  documentNumber: n,
  documentDate: date,
  content: "ООО «Деловые Линии», перевозка груза",
  amount,
  expenseAccount: "44.01",
  costItem: "Аренда",
  department: "Офис",
});
const base = { person: "Петров Пётр Петрович", purpose: "Транспортные расходы" };

describe("create_advance_report — Бухгалтерия", () => {
  it("два чека: шапка и строки «Прочее» как у 1С", async () => {
    const s = setup();
    const r = await s.call("write.money.create_advance_report", {
      ...base,
      expenses: [receipt("914", "2026-12-09", 4818), receipt("1020", "2026-12-14", 3990)],
    });
    expect(r.err, r.text).toBe(false);
    const p = payloadOf(r);
    expect(p).toMatchObject({
      ВидОперации: "ПокупкаОплатаПрочее",
      ФизЛицо_Key: PERSON,
      НазначениеАванса: "Транспортные расходы",
      СуммаДокумента: 8808,
      СуммаВключаетНДС: true,
      НДСНеВыделять: true,
    });
    for (const t of ["Товары", "ВыданныеАвансы", "ОплатаПоставщикам"]) expect(p).not.toHaveProperty(t);
    const rows = p["Прочее"] as Record<string, unknown>[];
    expect(rows[0]).toEqual({
      LineNumber: 1,
      ВидДокВходящий: "Кассовый чек",
      НомерВходящегоДокумента: "914",
      ДатаВходящегоДокумента: "2026-12-09T00:00:00",
      Содержание: "ООО «Деловые Линии», перевозка груза",
      Сумма: 4818,
      СтавкаНДС: "БезНДС",
      СуммаНДС: 0,
      СчетЗатрат_Key: A4401,
      Субконто1: COST,
      Субконто1_Type: "StandardODATA.Catalog_СтатьиЗатрат",
      Субконто2_Type: "StandardODATA.Undefined",
      Субконто3_Type: "StandardODATA.Undefined",
      ПодразделениеЗатрат_Key: DEPT,
      СчетЗатратНУ_Key: A4401,
      СубконтоНУ1: COST,
      СубконтоНУ1_Type: "StandardODATA.Catalog_СтатьиЗатрат",
      СубконтоНУ2_Type: "StandardODATA.Undefined",
      СубконтоНУ3_Type: "StandardODATA.Undefined",
      СчетУчетаНДС_Key: A1904,
      СпособУчетаНДС: "Списывается",
      ОтражениеВУСН: "Принимаются",
    });
    expect(rows[1]).toMatchObject({ LineNumber: 2, НомерВходящегоДокумента: "1020", Сумма: 3990 });
    expect(s.fake.violations).toEqual([]);
  });

  it("чек уже в другом отчёте того же лица — предупреждение, запись не запрещена", async () => {
    const s = setup({ previous: true });
    const r = await s.call("write.money.create_advance_report", {
      ...base,
      expenses: [receipt("914", "2026-12-09", 4818)],
    });
    expect(r.err, r.text).toBe(false);
    expect(JSON.stringify(r.sc["notes"])).toContain(
      "уже есть в авансовом отчёте № КСБП-000100 от 2026-12-10",
    );
    const fresh = await setup({ previous: true }).call("write.money.create_advance_report", {
      ...base,
      expenses: [receipt("1020", "2026-12-14", 3990)],
    });
    expect(JSON.stringify(fresh.sc["notes"] ?? [])).not.toContain("уже есть");
  });

  it("отказы до записи: без статьи, лицо не найдено", async () => {
    const s = setup();
    const noCost = await s.call("write.money.create_advance_report", {
      ...base,
      expenses: [{ ...receipt("1", "2026-12-01", 1), costItem: undefined, expenseAccount: "26" }],
    });
    expect(noCost.err).toBe(true);
    expect(noCost.text).toContain("статья затрат (costItem)");
    const nobody = await s.call("write.money.create_advance_report", {
      ...base,
      person: "Сидоров",
      expenses: [receipt("1", "2026-12-01", 1)],
    });
    expect(nobody.err).toBe(true);
    expect(nobody.text).toContain("Физическое лицо");
    // Счёт затрат в схеме необязателен (в Рознице счетов нет), в Бухгалтерии без него — отказ.
    const noAccount = await s.call("write.money.create_advance_report", {
      ...base,
      expenses: [{ ...receipt("1", "2026-12-01", 1), expenseAccount: undefined }],
    });
    expect(noAccount.err).toBe(true);
    expect(noAccount.text).toContain("expenseAccount");
    expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });

  it("НДС в строке: сумма налога — выделенная часть суммы; дата не в формате YYYY-MM-DD — отказ схемы", async () => {
    const s = setup();
    const r = await s.call("write.money.create_advance_report", {
      ...base,
      expenses: [{ ...receipt("5", "2026-12-01", 120), vatRate: "НДС20" }],
    });
    expect(r.err, r.text).toBe(false);
    expect((payloadOf(r)["Прочее"] as Record<string, unknown>[])[0]).toMatchObject({
      СтавкаНДС: "НДС20",
      СуммаНДС: 20,
    });
    expect(payloadOf(r)).toMatchObject({ НДСНеВыделять: false });
    await expect(
      s.call("write.money.create_advance_report", { ...base, expenses: [receipt("5", "01.12.2026", 1)] }),
    ).rejects.toThrow("YYYY-MM-DD");
  });
});

describe("правка строк авансового отчёта", () => {
  it.each([false, true])("проведён: %s — сразу «не поддерживается», без записи", async (posted) => {
    const s = setup({ posted });
    for (const [name, args] of [
      ["write.document.remove_document_line", { lineNumber: 1 }],
      ["write.document.add_document_line", { line: { nomenclatureRef: PERSON, quantity: 1, price: 1 } }],
    ] as const) {
      const r = await s.call(name, { entitySet: SET, ref: OTHER_REPORT, ...args });
      expect(r.err, name).toBe(true);
      expect(r.text, name).toContain("не поддерживается");
    }
    expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});
