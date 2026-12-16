import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { createServer } from "../src/mcp/server.js";
import { fake1C } from "./helpers/fake-1c.js";
import {
  A1001,
  A1006,
  A26,
  ACCOUNTS,
  CATALOG,
  COST,
  DEPT,
  KINDS,
  byFilter,
  g,
} from "./helpers/bp-analytics.js";

/**
 * Требование-накладная в Бухгалтерии (create_requisition). Как её заполняет 1С на рабочих БП 3.0 (16.12.2026, ip — 1,
 * ooo — 12 документов): вид операции «Использование материалов»; счёт затрат 26, статья и подразделение — в шапке
 * (СчетаУчетаЗатратВТаблице = false) и продублированы в строках; в строке — материал, единица, количество, счёт
 * материала 10.01 или 10.06; проводка Дт 26 со статьёй Кт 10 по номенклатуре.
 */

const MAT = g("7", 1);
const MAT2 = g("7", 2);
const UNIT = g("6", 1);
const EMPTY = "00000000-0000-0000-0000-000000000000";

function setup(o: { register?: boolean; posted?: boolean } = {}) {
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-req-")),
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
        if (q.base === "Document_ТребованиеНакладная")
          return [
            {
              Ref_Key: g("5", 1),
              Posted: o.posted === true,
              Организация_Key: g("9", 1),
              Материалы: [{ LineNumber: "1", Номенклатура_Key: MAT, Количество: 1 }],
            },
          ];
        if (q.base === "Catalog_Номенклатура")
          return [
            { Ref_Key: MAT, ЕдиницаИзмерения_Key: UNIT },
            { Ref_Key: MAT2, ЕдиницаИзмерения_Key: UNIT },
          ];
        // Счёт учёта материала MAT в регистре — 10.01; у MAT2 записи нет.
        if (q.base === "InformationRegister_СчетаУчетаНоменклатуры")
          return o.register === false
            ? []
            : [
                {
                  Организация_Key: EMPTY,
                  Номенклатура_Key: MAT,
                  ВидНоменклатуры_Key: EMPTY,
                  Склад_Key: EMPTY,
                  ТипСклада: "",
                  СчетУчета_Key: A1001,
                  СчетУчетаНДСПоПриобретеннымЦенностям_Key: EMPTY,
                  СчетУчетаНДСПоРеализации_Key: EMPTY,
                  СчетДоходовОтРеализации_Key: EMPTY,
                  СчетРасходовОтРеализации_Key: EMPTY,
                },
              ];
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
  const call = async (args: Record<string, unknown>) => {
    const t = tools["write.warehouse.create_requisition"]!;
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
const base = { expenseAccount: "26", costItem: "Аренда", department: "Офис" };

describe("create_requisition — Бухгалтерия", () => {
  it("материалы на 26 со статьёй: аналитика в шапке и строках, счёт материала из регистра", async () => {
    const s = setup();
    const r = await s.call({
      ...base,
      lines: [
        { nomenclatureRef: MAT, quantity: 2 },
        { nomenclatureRef: MAT2, quantity: 1, materialAccount: "10.06" },
      ],
    });
    expect(r.err, r.text).toBe(false);
    const p = payloadOf(r);
    expect(p).toMatchObject({
      ВидОперации: "ИспользованиеМатериалов",
      СчетаУчетаЗатратВТаблице: false,
      СчетЗатрат_Key: A26,
      Субконто1: COST,
      Субконто1_Type: "StandardODATA.Catalog_СтатьиЗатрат",
      ПодразделениеЗатрат_Key: DEPT,
      ОтражениеВУСН: "Принимаются",
      НДСвСтоимостиТоваров: "НеИзменять",
    });
    const rows = p["Материалы"] as Record<string, unknown>[];
    expect(rows[0]).toMatchObject({
      Номенклатура_Key: MAT,
      ЕдиницаИзмерения_Key: UNIT,
      Количество: 2,
      Коэффициент: 1,
      Счет_Key: A1001,
      СчетЗатрат_Key: A26,
      Субконто1: COST,
      ПодразделениеЗатрат_Key: DEPT,
    });
    expect(rows[1]).toMatchObject({ Счет_Key: A1006 });
    // Ссылка в фигурных скобках — без скобок в документе, единица и счёт находятся.
    const braced = await s.call({ ...base, lines: [{ nomenclatureRef: `{${MAT}}`, quantity: 1 }] });
    expect((payloadOf(braced)["Материалы"] as Record<string, unknown>[])[0]).toMatchObject({
      Номенклатура_Key: MAT,
      ЕдиницаИзмерения_Key: UNIT,
      Счет_Key: A1001,
    });
    for (const row of [p, ...rows])
      expect(Object.keys(row).filter((k) => /НУ\d?_|НУ_Key/.test(k))).toEqual([]);
    expect(s.fake.violations).toEqual([]);
  });

  it("отказы до записи: нет счёта материала, нет статьи", async () => {
    const s = setup({ register: false });
    const noAcc = await s.call({ ...base, lines: [{ nomenclatureRef: MAT, quantity: 1 }] });
    expect(noAcc.err).toBe(true);
    expect(noAcc.text).toContain("укажите materialAccount");
    const noCost = await s.call({
      ...base,
      costItem: undefined,
      lines: [{ nomenclatureRef: MAT, quantity: 1, materialAccount: "10.01" }],
    });
    expect(noCost.err).toBe(true);
    expect(noCost.text).toContain("статья затрат (costItem)");
    expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });

  it.each([false, true])(
    "правка строк требования (проведён: %s) — сразу «не поддерживается», без записи",
    async (posted) => {
      const s = setup({ posted });
      const tools = (
        createServer(s.fake.ctx) as unknown as {
          _registeredTools: Record<
            string,
            {
              inputSchema: { parse: (v: unknown) => unknown };
              handler: (
                a: unknown,
                e: unknown,
              ) => Promise<{ isError?: boolean; content?: { text: string }[] }>;
            }
          >;
        }
      )._registeredTools;
      for (const [name, args] of [
        ["write.document.remove_document_line", { lineNumber: 1 }],
        ["write.document.add_document_line", { line: { nomenclatureRef: MAT, quantity: 1, price: 0 } }],
      ] as const) {
        const t = tools[name]!;
        const r = await t.handler(
          t.inputSchema.parse({ entitySet: "Document_ТребованиеНакладная", ref: g("5", 1), ...args }),
          {},
        );
        expect(r.isError, name).toBe(true);
        expect(r.content?.map((c) => c.text).join("")).toContain("не поддерживается");
      }
      await expect(s.call({ ...base, lines: [{ nomenclatureRef: "Гвозди", quantity: 1 }] })).rejects.toThrow(
        "GUID",
      );
      expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
    },
  );
});
