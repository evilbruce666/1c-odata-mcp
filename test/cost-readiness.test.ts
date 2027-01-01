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
  /** Вид документов, который 1С не отдаёт. */
  closed?: string;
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
        if (w.closed && q.base === w.closed) throw new Error("нет прав");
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
    // У третьего даты нет (документ не нашёлся): остаётся в счёте, и это сказано.
    expect(r.ready).toEqual({
      pendingDocuments: 3,
      pendingFrom: "2026-09",
      pendingMayIncludeLater: true,
    });
    expect(r.note).toContain("у 1 дата не прочитана: они могут быть и позже 2026-10-15");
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
    expect((await report({ operations: [] })).note).toContain(
      "Закончен ли расчёт себестоимости, проверить не удалось",
    );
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

  // Ревью 01.01.2027: чтение дат было обязательным шагом. При 201 документе они не читались вовсе и все считались, а на
  // медленной базе вместе с датами пропадала уже найденная ошибка расчёта. Прежние тесты брали до четырёх документов.
  it("больше 200 документов месяца: даты прочитаны у всех, поздние не считаются", async () => {
    const all = Array.from({ length: 450 }, (_, n) => n + 1);
    const r = await report(
      {
        queue: all.map((n) => task("2026-10", n)),
        dates: Object.fromEntries(all.map((n) => [n, n % 3 ? "2026-10-20" : "2026-10-05"])),
      },
      { to: "2026-10-15" },
    );
    expect(r.ready).toEqual({ pendingDocuments: 150, pendingFrom: "2026-10" });
  });

  it("даты не успели: ошибка расчёта и очередь названы, про поздние документы сказано", async () => {
    const r = await report(
      { runs: [run(ORG, "2026-10", DONE, true)], queue: [task("2026-10", 1), task("2026-10", 2)] },
      { to: "2026-10-15" },
      { env: { ODATA_TOOL_DEADLINE_MS: "4000" }, hang: "Document_РеализацияТоваровУслуг" },
    );
    expect(r.ready).toMatchObject({
      failed: [{ month: "2026-10", organization: "Ромашка" }],
      pendingDocuments: 2,
      pendingMayIncludeLater: true,
    });
    expect(r.note).toContain("прошёл с ошибками (Ромашка)");
    expect(r.note).not.toContain("проверить не успели");
  });

  it("очередь не успели: ошибка расчёта названа, про очередь — «проверить не успели»", async () => {
    const r = await report(
      { runs: [run(ORG, "2026-10", DONE, true)] },
      {},
      { env: { ODATA_TOOL_DEADLINE_MS: "4000" }, hang: QUEUE },
    );
    expect(r.ready).toMatchObject({ failed: [{ month: "2026-10" }] });
    expect(r.note).toContain("Есть ли документы, ждущие пересчёта, проверить не успели");
  });

  it("один вид документов закрыт: остальные уточнены, его документы остаются в счёте", async () => {
    const closed = { ...task("2026-10", 9), Документ_Type: "StandardODATA.Document_ВозвратТоваровОтКлиента" };
    const r = await report(
      {
        queue: [closed, task("2026-10", 1)],
        dates: { 1: "2026-10-20" },
        closed: "Document_ВозвратТоваровОтКлиента",
      },
      { to: "2026-10-15" },
    );
    expect(r.ready).toEqual({
      pendingDocuments: 1,
      pendingFrom: "2026-10",
      pendingMayIncludeLater: true,
    });
  });

  it("много расчётов с ошибками: перечислены последние пять, остальные — числом", async () => {
    const months = ["03", "04", "05", "06", "07", "08", "09", "10"];
    const r = await report(
      { runs: months.map((m) => run(ORG, `2026-${m}`, DONE, true)) },
      { from: "2026-03-01" },
    );
    const ready = r.ready as { failed: Array<{ month: string }>; failedCount: number };
    expect(ready.failed.map((f) => f.month)).toEqual(["2026-10", "2026-09", "2026-08", "2026-07", "2026-06"]);
    expect(ready.failedCount).toBe(8);
    expect(r.note).toContain("и ещё 3 расчётов с ошибками");
  });
});
