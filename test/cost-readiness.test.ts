import { describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Готовность расчёта себестоимости в get_sales_report (УТ). Регистров закрытия месяца в снимке УТ нет: имена и типы полей
 * описаны здесь. Данные выдуманы.
 */
const g = (k: string, n: number) => `${k.repeat(8)}-0000-4000-8000-${String(n).padStart(12, "0")}`;
const NONE = "00000000-0000-0000-0000-000000000000";
const RUNS = "InformationRegister_ВыполнениеОперацийЗакрытияМесяца";
const QUEUE = "InformationRegister_ЗаданияКРасчетуСебестоимости";
const OPERATIONS = "Catalog_ОперацииЗакрытияМесяца";
const EXTRA = {
  [RUNS]: {
    ПериодРасчета: "Edm.DateTime",
    Организация_Key: "Edm.Guid",
    Операция_Key: "Edm.Guid",
    РасчетВыполняется: "Edm.Boolean",
    ДатаОкончания: "Edm.DateTime",
    БылиОшибки: "Edm.Boolean",
  },
  [QUEUE]: {
    Месяц: "Edm.DateTime",
    НомерЗадания: "Edm.Int64",
    Организация_Key: "Edm.Guid",
    Документ: "Edm.String",
    Документ_Type: "Edm.String",
  },
  [OPERATIONS]: { Ref_Key: "Edm.Guid", Description: "Edm.String" },
};
const [ORG, HEAD, OTHER] = [g("c", 1), g("c", 2), g("c", 3)];
const OPERATION = g("9", 1);
const SALE = {
  АналитикаУчетаНоменклатуры: { Номенклатура_Key: g("a", 1) },
  АналитикаУчетаПоПартнерам: { Партнер_Key: g("b", 1), Организация_Key: ORG },
  Подразделение_Key: g("d", 1),
  КоличествоTurnover: 1,
  СуммаВыручкиTurnover: 100,
  СтоимостьTurnover: 60,
};
const run = (org: string, month: string, end: string, errors = false, busy = false) => ({
  ПериодРасчета: `${month}-01T00:00:00`,
  Организация_Key: org,
  РасчетВыполняется: busy,
  ДатаОкончания: end,
  БылиОшибки: errors,
});
const task = (month: string, doc: number | undefined, org = ORG) => ({
  Месяц: `${month}-01T00:00:00`,
  Организация_Key: org,
  Документ: doc ? g("8", doc) : NONE,
  Документ_Type: doc ? "StandardODATA.Document_РеализацияТоваровУслуг" : "StandardODATA.Undefined",
});

interface World {
  runs?: object[];
  queue?: object[];
  /** День документа по номеру. */
  dates?: Record<number, string>;
  calcs?: object[];
  operations?: object[];
}
async function report(
  w: World,
  args: object = {},
  o: { extra?: object; schema?: FakeSchema; env?: Record<string, string>; hang?: string } = {},
) {
  const seen: FakeQuery[] = [];
  const fake = fake1C(
    { READ_ONLY: "true", ...o.env },
    {
      schema: o.schema ?? "ut11",
      extra: (o.extra ?? EXTRA) as typeof EXTRA,
      data: (q) => {
        seen.push(q);
        const f = q.params.get("$filter") ?? "";
        const rows = (x: object[] | undefined) => (x ?? []) as Record<string, unknown>[];
        if (q.fn === "Turnovers") return rows([SALE]);
        if (q.base === OPERATIONS) return rows(w.operations ?? [{ Ref_Key: OPERATION }]);
        if (q.base === RUNS) return rows(w.runs);
        if (q.base === QUEUE)
          return rows(w.queue).filter(
            (r) => !f.includes("Организация_Key") || f.includes(String(r["Организация_Key"])),
          );
        if (q.base === "Document_РеализацияТоваровУслуг")
          return Object.entries(w.dates ?? {})
            .filter(([n]) => f.includes(g("8", Number(n))))
            .map(([n, d]) => ({ Ref_Key: g("8", Number(n)), Date: `${d}T10:00:00` }));
        if (q.base === "Document_РасчетСебестоимостиТоваров") return rows(w.calcs);
        if (q.base === "Catalog_Организации") return rows([{ Ref_Key: ORG, Description: "Ромашка" }]);
        if (q.base === "Catalog_Номенклатура") return [];
        return undefined;
      },
    },
  );
  if (o.hang) {
    // Этот объект не отвечает, пока запрос не прервут.
    const fast = globalThis.fetch;
    vi.stubGlobal("fetch", (input: string | URL | Request, init?: RequestInit) =>
      decodeURIComponent(String(input)).includes(`${o.hang}?`)
        ? new Promise((_, reject) =>
            init?.signal?.addEventListener("abort", () => reject(init.signal!.reason as Error)),
          )
        : fast(input, init),
    );
  }
  const [a, b] = InMemoryTransport.createLinkedPair();
  await createServer(fake.ctx).connect(a);
  const client = new Client({ name: "t", version: "1" });
  await client.connect(b);
  const r = (await client.callTool({
    name: "read.analytics.get_sales_report",
    arguments: { from: "2026-10-01", to: "2026-10-31", groupBy: ["department"], ...args },
  })) as { isError?: boolean; structuredContent: Record<string, unknown>; content: { text: string }[] };
  expect(r.isError, r.content[0]?.text).toBeFalsy();
  expect(fake.violations).toEqual([]);
  return { ready: r.structuredContent["costReadiness"], note: String(r.structuredContent["note"]), seen };
}
const DONE = "2026-11-02T10:00:00";

describe("готовность расчёта себестоимости (УТ)", () => {
  it("рассчитано без ошибок, очередь пуста — ни поля, ни фразы", async () => {
    const r = await report({ runs: [run(ORG, "2026-10", DONE)] });
    expect(r.ready).toBeUndefined();
    expect(r.note).not.toMatch(/пересчёт|расчёт себестоимости, проверить|могут измениться/);
  });

  it("ошибки: важен последний запуск за месяц и организацию; назван месяц и организация", async () => {
    const r = await report({
      runs: [
        run(ORG, "2026-10", "2026-11-01T09:00:00"),
        run(ORG, "2026-10", DONE, true),
        // У другой организации ошибку снял следующий запуск.
        run(OTHER, "2026-10", "2026-11-01T09:00:00", true),
        run(OTHER, "2026-10", DONE),
      ],
    });
    expect(r.ready).toEqual({
      failed: [{ month: "2026-10", organization: "Ромашка", organizationRef: ORG, finishedAt: DONE }],
    });
    expect(r.note).toContain("последний расчёт за 2026-10 прошёл с ошибками (Ромашка)");
  });

  it("расчёт идёт: сказано, а незаконченный запуск ошибкой не считается", async () => {
    const r = await report({ runs: [run(ORG, "2026-10", "0001-01-01T00:00:00", true, true)] });
    expect(r.ready).toEqual({ running: true });
    expect(r.note).toContain("идёт прямо сейчас");
  });

  it("очередь: документ в двух заданиях — один раз; задание без документа — месяц целиком", async () => {
    const r = await report({
      queue: [task("2026-10", 1), task("2026-09", 1), task("2026-10", 2), task("2026-08", undefined)],
    });
    expect(r.ready).toEqual({ pendingDocuments: 2, pendingFrom: "2026-09", pendingMonths: ["2026-08"] });
    // Отчёт по конец месяца: даты документов не нужны, лишних запросов нет.
    expect(r.seen.some((q) => q.base === "Document_РеализацияТоваровУслуг")).toBe(false);
  });

  it("отчёт до середины месяца: документы после даты «по» не считаются, без даты — остаются", async () => {
    const r = await report(
      {
        queue: [task("2026-10", 1), task("2026-10", 2), task("2026-10", 3), task("2026-09", 4)],
        dates: { 1: "2026-10-15", 2: "2026-10-16" },
      },
      { to: "2026-10-15" },
    );
    expect(r.ready).toEqual({ pendingDocuments: 3, pendingFrom: "2026-09" });
  });

  it("организация: свои запуски и общий расчёт из таблицы «Организации»; чужие — нет", async () => {
    const calcs = [{ Организация_Key: HEAD, Организации: [{ Организация_Key: ORG }] }];
    const world = {
      runs: [run(HEAD, "2026-10", DONE, true), run(OTHER, "2026-10", DONE, true)],
      queue: [task("2026-10", 1), task("2026-10", 2, OTHER)],
    };
    const joint = await report({ ...world, calcs }, { organization: ORG });
    expect(joint.ready).toMatchObject({ failed: [{ organizationRef: HEAD }], pendingDocuments: 1 });
    expect((joint.ready as { failed: unknown[] }).failed).toHaveLength(1);
    const alone = await report({ ...world, calcs: [] }, { organization: ORG });
    expect(alone.ready).toEqual({ pendingDocuments: 1, pendingFrom: "2026-10" });
  });

  it("не опубликовано — «проверить нельзя» с именами, а не «всё в порядке»", async () => {
    const { [QUEUE]: _q, ...rest } = EXTRA;
    const one = await report({}, {}, { extra: rest });
    expect(one.note).toContain(`проверить нельзя: опубликуйте в OData ${QUEUE}.`);
    const none = await report({}, {}, { extra: {} });
    expect(none.note).toContain(OPERATIONS);
    expect(none.ready).toBeUndefined();
  });

  it("операции нет в справочнике — сбой назван, отчёт цел; КА — проверки нет, пока форма не сверена", async () => {
    expect((await report({ operations: [] })).note).toContain("Не удалось проверить, закончен ли расчёт");
    const ka = await report({ runs: [run(ORG, "2026-10", DONE, true)] }, {}, { schema: "ka26" });
    expect(ka.ready).toBeUndefined();
    expect(ka.note).not.toContain("закончен ли расчёт");
    expect(ka.seen.some((q) => q.base === RUNS)).toBe(false);
  });

  it("медленный регистр: проверка прерывается в пределах лимита вызова, отчёт цел и это сказано", async () => {
    const r = await report({}, {}, { env: { ODATA_TOOL_DEADLINE_MS: "4000" }, hang: RUNS });
    expect(r.note).toContain("Закончен ли расчёт себестоимости, проверить не успели");
    expect(r.ready).toBeUndefined();
  });
});
