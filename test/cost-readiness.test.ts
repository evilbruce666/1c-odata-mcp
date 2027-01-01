import { describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Готовность расчёта себестоимости в get_sales_report (УТ). Схема — снимок УТ 11.5, данные выдуманы.
 */
const g = (k: string, n: number) => `${k.repeat(8)}-0000-4000-8000-${String(n).padStart(12, "0")}`;
const NONE = "00000000-0000-0000-0000-000000000000";
const RUNS = "InformationRegister_ВыполнениеОперацийЗакрытияМесяца";
const QUEUE = "InformationRegister_ЗаданияКРасчетуСебестоимости";
const OPERATIONS = "Catalog_ОперацииЗакрытияМесяца";
const [ORG, OTHER] = [g("c", 1), g("c", 3)];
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
  operations?: object[];
}
async function report(
  w: World,
  args: object = {},
  o: { hidden?: string[]; schema?: FakeSchema; env?: Record<string, string>; hang?: string } = {},
) {
  const seen: FakeQuery[] = [];
  const fake = fake1C(
    { READ_ONLY: "true", ...o.env },
    {
      schema: o.schema ?? "ut11",
      ...(o.hidden ? { hidden: o.hidden } : {}),
      data: (q) => {
        seen.push(q);
        // Живая УТ 11.5: с $top 1С сортирует эти регистры по составному ключу и не отвечает за минуту.
        if ((q.base === RUNS || q.base === QUEUE) && q.params.has("$top"))
          throw new Error("$top у регистра закрытия");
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
        if (q.base === "Document_РасчетСебестоимостиТоваров") return [];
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

  it("ошибки: назван месяц и организация; удачный расчёт другой организации не мешает", async () => {
    const r = await report({ runs: [run(ORG, "2026-10", DONE, true), run(OTHER, "2026-10", DONE)] });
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

  it("организация: её запуски и задания, чужих нет", async () => {
    const world = {
      runs: [run(ORG, "2026-10", DONE), run(OTHER, "2026-10", DONE, true)],
      queue: [task("2026-10", 1), task("2026-10", 2, OTHER)],
    };
    expect((await report(world, { organization: ORG })).ready).toEqual({
      pendingDocuments: 1,
      pendingFrom: "2026-10",
    });
    expect((await report(world)).ready).toMatchObject({
      failed: [{ organizationRef: OTHER }],
      pendingDocuments: 2,
    });
  });

  it("не опубликовано — «проверить нельзя» с названиями, а не «всё в порядке»", async () => {
    const one = await report({}, {}, { hidden: [QUEUE] });
    expect(one.note).toContain("проверить нельзя: опубликуйте в OData");
    expect(one.note).toContain("«Задания к расчету себестоимости»");
    expect(one.note).not.toContain("Выполнение операций");
    const none = await report({}, {}, { hidden: [RUNS, QUEUE, OPERATIONS] });
    expect(none.note).toContain("«Операции закрытия месяца»");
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
