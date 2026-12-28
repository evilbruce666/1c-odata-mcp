import { describe, expect, it } from "vitest";
import { callTool } from "./helpers/call-tool.js";
import type { FakeQuery, FakeSchema } from "./helpers/fake-1c.js";
import { uuidV1 } from "../src/odata/uuid-v1.js";
import {
  evaluateClosing,
  invoiceBases,
  lateDocuments,
  monthBounds,
  netByTopCode,
  overallStatus,
  wrongSideBalances,
  type BalanceSnapshot,
} from "../src/tools/month-close.js";

const A = (key: string, code: string) => ({ key, code, description: code });

describe("monthBounds", () => {
  it("последний день месяца, включая февраль високосного года", () => {
    expect(monthBounds("2026-09")).toEqual({ from: "2026-09-01", to: "2026-09-30" });
    expect(monthBounds("2028-02")).toEqual({ from: "2028-02-01", to: "2028-02-29" });
  });
});

describe("evaluateClosing", () => {
  const op = (kind: string, state = "Выполнено") => ({ month: "2026-08", kind, state });

  it("закрыт — есть «Закрытие счетов 90, 91» и нет ошибок; «Пропущено» не ошибка", () => {
    const r = evaluateClosing([
      op("ЗакрытиеСчета44"),
      op("НачислениеПроцентов", "Пропущено"),
      op("ЗакрытиеСчетов90_91"),
    ]);
    expect(r.closed).toBe(true);
    expect(r.failed).toEqual([]);
  });

  it("не закрыт — без ключевой операции или с ошибкой в любой", () => {
    expect(evaluateClosing([op("ЗакрытиеСчета44")]).closed).toBe(false);
    const withError = evaluateClosing([
      op("ЗакрытиеСчетов90_91"),
      op("ЗакрытиеСчета44", "ВыполненоСОшибками"),
    ]);
    expect(withError.closed).toBe(false);
    expect(withError.failed.map((f) => f.kind)).toEqual(["ЗакрытиеСчета44"]);
    expect(evaluateClosing([]).closed).toBe(false);
  });
});

describe("overallStatus", () => {
  const c = (status: "ok" | "warning" | "error" | "not_applicable" | "skipped") => ({
    id: status,
    title: status,
    status,
    message: "",
  });
  it("худший статус", () => {
    expect(overallStatus([c("ok"), c("not_applicable"), c("skipped")])).toBe("ok");
    expect(overallStatus([c("ok"), c("warning")])).toBe("warnings");
    expect(overallStatus([c("warning"), c("error")])).toBe("errors");
  });
});

describe("wrongSideBalances", () => {
  const row = (acc: string, dims: string[], dr: number, cr: number, qty = 0) => ({
    Account_Key: acc,
    ...Object.fromEntries(dims.map((d, i) => [`ExtDimension${i + 1}`, d])),
    СуммаBalanceDr: dr,
    СуммаBalanceCr: cr,
    КоличествоBalanceDr: qty > 0 ? qty : 0,
    КоличествоBalanceCr: qty < 0 ? -qty : 0,
  });

  it("сальдо копится по счёту и аналитике: документы одного договора взаимно гасятся", () => {
    const rows = [row("62.01", ["cp", "c1", "doc1"], 100, 0), row("62.01", ["cp", "c1", "doc2"], 0, 150)];
    const red = wrongSideBalances(rows, () => "debit", 2);
    expect(red).toEqual([{ accountKey: "62.01", dims: ["cp", "c1"], cents: -5000 }]);
    // По документам отдельно было бы одно красное; по договору итог тот же — красное −50.
    expect(wrongSideBalances([row("62.01", ["cp", "c1", "d"], 100, 0)], () => "debit", 2)).toEqual([]);
  });

  it("кредитовый счёт (62.02) красный при дебетовом сальдо; товар — при отрицательном количестве", () => {
    expect(wrongSideBalances([row("62.02", ["cp"], 10, 0)], () => "credit", 1)).toHaveLength(1);
    const stock = wrongSideBalances([row("10.06", ["item", "wh"], 0, 0, -1)], () => "debit", 2, true);
    expect(stock).toEqual([{ accountKey: "10.06", dims: ["item", "wh"], cents: 0, quantity: -1 }]);
  });

  it("счета вне проверки пропускаются", () => {
    expect(wrongSideBalances([row("x", ["cp"], 0, 10)], () => undefined, 1)).toEqual([]);
  });
});

describe("netByTopCode", () => {
  it("чистое сальдо по группе счетов с исключениями", () => {
    const snap: BalanceSnapshot = {
      byKey: new Map([
        ["k1", A("k1", "90.01.1")],
        ["k2", A("k2", "90.09")],
        ["k3", A("k3", "01.01")],
        ["k4", A("k4", "01.09")],
      ]),
      rows: [
        { Account_Key: "k1", СуммаBalanceDr: 0, СуммаBalanceCr: 1000 },
        { Account_Key: "k2", СуммаBalanceDr: 1000, СуммаBalanceCr: 0 },
        { Account_Key: "k3", СуммаBalanceDr: 500, СуммаBalanceCr: 0 },
        { Account_Key: "k4", СуммаBalanceDr: 70, СуммаBalanceCr: 0 },
      ],
    };
    expect(netByTopCode(snap, ["90"]).get("90")).toBe(0);
    expect(netByTopCode(snap, ["01"], (a) => a.code.startsWith("01.09")).get("01")).toBe(50000);
  });
});

describe("invoiceBases", () => {
  it("основание из шапки и из табличной части", () => {
    const sf = {
      ДокументОснование: "11111111-1111-1111-1111-111111111111",
      ДокументыОснования: [
        { ДокументОснование: "22222222-2222-2222-2222-222222222222" },
        { ДокументОснование: "" },
      ],
    };
    expect(invoiceBases(sf)).toEqual([
      "11111111-1111-1111-1111-111111111111",
      "22222222-2222-2222-2222-222222222222",
    ]);
  });
});

describe("lateDocuments", () => {
  // UUIDv1 с известным временем создания (как выдаёт 1С).
  const AUG_31 = "b92962b4-c598-11f1-9110-00155d97eb2d"; // создан в 2026
  const OLD = "13fb1222-a706-11e5-ba67-3085a93ddca2"; // создан в 2015
  const V4 = "123e4567-e89b-42d3-a456-426614174000";
  const rec = (ref: string, set: string, org = "org") => ({
    Recorder: ref,
    Recorder_Type: `StandardODATA.${set}`,
    Организация_Key: org,
  });

  it("документы, созданные позже закрытия своей организации; регламентные — не в счёт; повторы — один раз", () => {
    const closedAt = new Map([["org", "2020-01-01T00:00:00.000Z"]]);
    const r = lateDocuments(
      [
        rec(AUG_31, "Document_РеализацияТоваровУслуг"),
        rec(AUG_31, "Document_РеализацияТоваровУслуг"),
        rec(OLD, "Document_ПоступлениеТоваровУслуг"),
        rec("c0000000-c598-11f1-9110-00155d97eb2d", "Document_РегламентнаяОперация"),
        rec(V4, "Document_ОперацияБух"),
      ],
      closedAt,
    );
    expect(r.late.map((d) => [d.ref, d.set])).toEqual([[AUG_31, "Document_РеализацияТоваровУслуг"]]);
    expect(r.unknown).toBe(1);
  });

  it("у каждой организации своё время закрытия; незакрытая организация не сравнивается с чужим", () => {
    const t = Date.UTC(2026, 8, 3);
    const docA = uuidV1(t);
    const docB = uuidV1(t + 1);
    const r = lateDocuments(
      [rec(docA, "Document_X", "a"), rec(docB, "Document_X", "b")],
      new Map([["a", "2026-09-01T00:00:00.000Z"]]),
    );
    expect(r.late.map((d) => [d.ref, d.org])).toEqual([[docA, "a"]]);
  });
});

// ─── Инструмент целиком: read.accounting.check_month_close ────────────────────

type Rows = Array<Record<string, unknown>>;
const id = (n: number) => `aaaaaaaa-0000-4000-8000-${String(n).padStart(12, "0")}`;
const ORG = id(1);
const ORG2 = id(2);
const CP = id(3);
const BANK = id(4);
const ITEM = id(5);
const WH = id(6);
const REGULAR = "Document_РегламентнаяОперация";
const SALES = "Document_РеализацияТоваровУслуг";
const INVOICES = "Document_СчетФактураВыданный";

const CODES = [
  "01.01",
  "01.09",
  "04.01",
  "10.01",
  "20.01",
  "25",
  "26",
  "41.01",
  "44.01",
  "50.01",
  "51",
  "60.01",
  "60.02",
  "62.01",
  "62.02",
  "90.01.1",
  "91.01",
];
/** Ref_Key счёта по коду: у синтетического плана счетов все ссылки одинаковы. */
const acc = (code: string) => id(100 + CODES.indexOf(code));
const bal = (code: string, net: number, dims: string[] = [], qty = 0) => ({
  Account_Key: acc(code),
  ...Object.fromEntries(dims.map((d, i) => [`ExtDimension${i + 1}`, d])),
  СуммаBalanceDr: net > 0 ? net : 0,
  СуммаBalanceCr: net < 0 ? -net : 0,
  КоличествоBalanceDr: qty > 0 ? qty : 0,
  КоличествоBalanceCr: qty < 0 ? -qty : 0,
});

/**
 * Ссылка с меткой времени, как у 1С (UUIDv1): по ней видно, создан ли документ после закрытия. Не uuidV1 из src: тот
 * монотонен и для времени раньше уже выданного вернул бы другое.
 */
const createdRef = (ms: number) => {
  const h = (BigInt(ms) * 10_000n + 122_192_928_000_000_000n).toString(16).padStart(15, "0");
  return `${h.slice(7)}-${h.slice(3, 7)}-1${h.slice(0, 3)}-8000-010000000000`;
};
const CLOSE_REF = createdRef(Date.UTC(2026, 9, 3, 10));
const op = (
  month: string,
  kind = "ЗакрытиеСчетов90_91",
  state = "Выполнено",
  org = ORG,
  ref = CLOSE_REF,
) => ({
  Ref_Key: ref,
  Date: `${month}-28T23:59:59`,
  Организация_Key: org,
  ВидОперации: kind,
  Состояние: state,
});
const throughSeptember = (...extra: Rows) => [
  ...[1, 2, 3, 4, 5, 6, 7, 8, 9].map((m) => op(`2026-0${m}`)),
  ...extra,
];

interface World {
  ops?: Rows;
  orgs?: Rows;
  /** Сальдо на конец проверяемого месяца и на конец предыдущего. */
  end?: Rows;
  start?: Rows;
  moves?: Rows;
  /** Свои коллекции по имени объекта; фильтр передаётся для разбора «проведён / не проведён». */
  sets?: Record<string, (filter: string) => Rows>;
}

async function check(
  w: World = {},
  args: Record<string, unknown> = {},
  schema?: FakeSchema,
  hidden: string[] = [],
) {
  const month = (args["month"] as string | undefined) ?? "2026-09";
  const orgs = w.orgs ?? [{ Ref_Key: ORG, Description: "Ромашка" }];
  const data = (q: FakeQuery): Rows | undefined => {
    const filter = q.params.get("$filter") ?? "";
    if (q.base.startsWith("ChartOfAccounts_"))
      return CODES.map((c) => ({ Ref_Key: acc(c), Code: c, Description: c }));
    if (q.fn === "Balance")
      return q.args["Period"]?.includes(`${month}-01T`) ? (w.start ?? []) : (w.end ?? []);
    if (q.base === "AccountingRegister_Хозрасчетный_RecordType") return w.moves ?? [];
    const own = w.sets?.[q.base];
    if (own) return own(filter);
    if (q.base === REGULAR) return w.ops ?? throughSeptember();
    if (q.base === "Catalog_Организации") return orgs;
    return [];
  };
  const r = await callTool("read.accounting.check_month_close", { month, ...args }, data, schema, hidden);
  expect(r.result.isError, r.result.content?.[0]?.text.slice(0, 500)).toBeFalsy();
  expect(r.violations).toEqual([]);
  const sc = r.result.structuredContent as {
    status: string;
    organization?: string;
    checks: Array<{
      id: string;
      status: string;
      message: string;
      items?: Rows;
      itemsMore?: number;
    }>;
  };
  const by = (checkId: string) => sc.checks.find((c) => c.id === checkId)!;
  return { sc, by, queries: r.queries };
}

describe("проверка закрытия месяца: закрытие", () => {
  it("закрытый месяц без замечаний: все проверки зелёные, время создания закрытия названо", async () => {
    const r = await check();
    expect(r.sc.status).toBe("ok");
    expect(r.by("closing")).toMatchObject({
      status: "ok",
      items: [{ organization: "Ромашка", closingCreatedAt: "2026-10-03T10:00:00.000Z" }],
    });
    expect(r.by("earlierMonths").status).toBe("ok");
    expect(r.by("unposted").status).toBe("ok");
    expect(r.by("redBalances").status).toBe("ok");
    expect(r.by("afterClose").status).toBe("ok");
    expect(r.by("lateDocuments").status).toBe("not_applicable");
    expect(r.by("depreciation").status).toBe("not_applicable");
    expect(r.by("vatInvoices")).toMatchObject({
      status: "not_applicable",
      message: "Проведённых реализаций за месяц нет.",
    });
  });

  it("за год нет ни одной операции — ошибка по всем организациям базы, остатки после закрытия не проверяются", async () => {
    const r = await check({
      ops: [],
      orgs: [
        { Ref_Key: ORG, Description: "Ромашка" },
        { Ref_Key: ORG2, Description: "Лютик" },
      ],
    });
    expect(r.by("closing").status).toBe("error");
    expect(r.by("closing").message).toContain("нет ни одной регламентной операции");
    expect(r.by("closing").items).toEqual([{ organization: "Ромашка" }, { organization: "Лютик" }]);
    expect(r.by("afterClose").status).toBe("skipped");
    expect(r.by("lateDocuments").status).toBe("skipped");
    expect(r.by("earlierMonths").items).toHaveLength(16);
    expect(r.sc.status).toBe("errors");
  });

  it("операция с ошибкой — названы операция и состояние", async () => {
    const r = await check({
      ops: throughSeptember(op("2026-09", "РасчетСебестоимости", "ВыполненоСОшибками")),
    });
    expect(r.by("closing")).toMatchObject({
      status: "error",
      items: [{ organization: "Ромашка", operation: "РасчетСебестоимости", state: "ВыполненоСОшибками" }],
    });
  });

  it("нет «Закрытия счетов 90, 91» — не закрыт; ранний незакрытый месяц назван", async () => {
    const r = await check({ ops: [op("2026-02"), op("2026-03", "ЗакрытиеСчета44")] }, { month: "2026-03" });
    expect(r.by("closing")).toMatchObject({
      status: "error",
      items: [{ organization: "Ромашка" }, { organization: "Ромашка", operations: ["ЗакрытиеСчета44"] }],
    });
    expect(r.by("earlierMonths")).toMatchObject({
      status: "warning",
      items: [{ organization: "Ромашка", month: "2026-01" }],
    });
  });

  it("январь — предыдущих месяцев нет; отбор по организации уходит в запрос и в ответ", async () => {
    const r = await check({ ops: [op("2026-01")] }, { month: "2026-01", organization: "Ромашка" });
    expect(r.sc.organization).toBe("Ромашка");
    expect(r.by("closing").status).toBe("ok");
    expect(r.by("earlierMonths").status).toBe("not_applicable");
    const filter = r.queries.find((q) => q.base === REGULAR)!.params.get("$filter");
    expect(filter).toContain(`Организация_Key eq guid'${ORG}'`);
  });

  it("остатки на 90 на начало месяца: прошлые месяцы закрыты не полностью", async () => {
    const r = await check(
      {
        start: [bal("90.01.1", -150.25), bal("26", 10)],
        ops: [op("2026-02"), op("2026-03")],
      },
      { month: "2026-03" },
    );
    const earlier = r.by("earlierMonths");
    expect(earlier.status).toBe("warning");
    expect(earlier.message).toContain("На начало месяца");
    expect(earlier.message).toContain("незакрытые месяцы раньше");
    expect(earlier.items).toEqual([
      { organization: "Ромашка", month: "2026-01" },
      { account: "90", onDate: "2026-02-28", balance: -150.25 },
      { account: "26", onDate: "2026-02-28", balance: 10 },
    ]);
  });

  it("КА 2: у операции нет вида и состояния — не «закрыт», а предупреждение", async () => {
    const r = await check({}, {}, "ka26");
    expect(r.by("closing").status).toBe("warning");
    expect(r.by("closing").message).toContain("не видно, закрыт ли месяц");
    expect(r.by("earlierMonths").status).toBe("skipped");
    expect(r.by("vatInvoices").status).toBe("skipped");
    expect(r.by("vatInvoices").message).toContain("нет признака «Документ без НДС»");
    expect(r.sc.status).toBe("warnings");
  });

  it("«Регламентная операция» не в «Составе OData» — закрытие пропущено, а не объявлено выполненным", async () => {
    const r = await check({}, {}, undefined, [REGULAR]);
    expect(r.by("closing")).toMatchObject({ status: "skipped" });
    expect(r.by("closing").message).toContain("не опубликован");
    expect(r.by("earlierMonths").status).toBe("skipped");
    expect(r.by("afterClose").status).toBe("skipped");
  });
});

describe("проверка закрытия месяца: остатки и поздние документы", () => {
  const LATE = createdRef(Date.UTC(2026, 9, 5));
  const move = (ref: string, set = SALES) => ({
    Recorder: ref,
    Recorder_Type: `StandardODATA.${set}`,
    Организация_Key: ORG,
  });
  const doc = (ref: string) => ({ Ref_Key: ref, Number: "АБ-7", Date: "2026-09-10T12:00:00" });

  it("остаток на 90 — ошибка; названы документы, созданные после закрытия", async () => {
    const r = await check({
      end: [bal("90.01.1", -1000), bal("44.01", 50)],
      moves: [move(LATE), move(id(77), "Document_ОперацияБух")],
      sets: { [SALES]: (f) => (f.includes("Ref_Key") ? [doc(LATE)] : []) },
    });
    expect(r.by("afterClose")).toMatchObject({
      status: "error",
      items: [
        { account: "90", balance: -1000, severity: "error" },
        { account: "44", balance: 50, severity: "warning" },
      ],
    });
    const late = r.by("lateDocuments");
    expect(late.status).toBe("warning");
    expect(late.items).toEqual([
      {
        documentTitle: expect.any(String),
        number: "АБ-7",
        date: "2026-09-10",
        documentRef: LATE,
        documentCreatedAt: "2026-10-05T00:00:00.000Z",
        closingCreatedAt: "2026-10-03T10:00:00.000Z",
        organization: "Ромашка",
      },
    ]);
    expect(late.message).toContain("У 1 документов время создания не определить");
  });

  it("поздних документов нет — остаток объясняется не ими", async () => {
    const r = await check({ end: [bal("91.01", 5)], moves: [move(createdRef(Date.UTC(2026, 8, 1)))] });
    expect(r.by("afterClose").status).toBe("error");
    expect(r.by("lateDocuments").status).toBe("ok");
    expect(r.by("lateDocuments").message).toContain("созданных после закрытия, нет");
  });

  it("только незавершённое производство на 20 — предупреждение, не ошибка", async () => {
    const r = await check({ end: [bal("20.01", 700), bal("25", 0)] });
    expect(r.by("afterClose")).toMatchObject({
      status: "warning",
      items: [{ account: "20", balance: 700, severity: "warning" }],
    });
  });

  it("ссылка операции закрытия без метки времени — сравнивать не с чем", async () => {
    const r = await check({
      end: [bal("91.01", -5)],
      ops: throughSeptember().map((o) => ({ ...o, Ref_Key: id(50) })),
    });
    expect(r.by("lateDocuments")).toMatchObject({ status: "skipped" });
    expect(r.by("lateDocuments").message).toContain("без метки времени");
  });

  it("поздних документов больше 20 — показаны 20, остальные посчитаны", async () => {
    const refs = Array.from({ length: 23 }, (_, i) => createdRef(Date.UTC(2026, 9, 5) + i));
    const r = await check({ end: [bal("90.01.1", -1)], moves: refs.map((ref) => move(ref)) });
    expect(r.by("lateDocuments").items).toHaveLength(20);
    expect(r.by("lateDocuments").itemsMore).toBe(3);
  });
});

describe("проверка закрытия месяца: непроведённые и красное сальдо", () => {
  it("непроведённые документы: сумма, контрагент по имени, порядок по дате, сверх 20 — счётчиком", async () => {
    const r = await check({
      sets: {
        [SALES]: (f) =>
          f.includes("Posted eq false")
            ? Array.from({ length: 22 }, (_, i) => ({
                Ref_Key: id(200 + i),
                Number: ` Р-${i} `,
                Date: `2026-09-${String(22 - i).padStart(2, "0")}T00:00:00`,
                СуммаДокумента: 100 + i,
                Контрагент_Key: CP,
              }))
            : [],
        Catalog_Контрагенты: () => [{ Ref_Key: CP, Description: "Василёк" }],
      },
    });
    const c = r.by("unposted");
    expect(c.status).toBe("warning");
    expect(c.message).toContain("22 документ(ов)");
    expect(c.items![0]).toMatchObject({
      number: "Р-21",
      date: "2026-09-01",
      amount: 121,
      counterparty: "Василёк",
    });
    expect(c.itemsMore).toBe(2);
    expect(r.sc.status).toBe("warnings");
  });

  it("касса и товар в минусе — ошибка; расчёты не на той стороне и деньги без аналитики — в тех же строках", async () => {
    const r = await check({
      end: [
        {
          ...bal("51", -300, [BANK]),
          ExtDimension1_Type: "StandardODATA.Catalog_БанковскиеСчета",
        },
        bal("50.01", -20),
        bal("41.01", 10, [ITEM, WH], -2),
        bal("62.01", -40, [CP]),
        bal("62.02", -999, [CP]),
      ],
      sets: { Catalog_БанковскиеСчета: () => [{ Ref_Key: BANK, Description: "Расчётный" }] },
    });
    const c = r.by("redBalances");
    expect(c.status).toBe("error");
    expect(c.message).toContain("денег в минусе — 1");
    expect(c.message).toContain("минус по деньгам без аналитики — 1");
    expect(c.message).toContain("отрицательных остатков товаров — 1");
    expect(c.message).toContain("расчётов «не на той стороне» — 1");
    expect(c.items!.map((i) => [i["kind"], i["account"], i["balance"]])).toEqual([
      ["деньги в минусе", "51", -300],
      ["отрицательный остаток", "41.01", 10],
      ["минус без аналитики", "50.01", -20],
      ["расчёты не на той стороне", "62.01", -40],
    ]);
    expect(c.items![0]).toMatchObject({
      analytics: ["Расчётный"],
      analyticsRefs: [BANK],
      analyticsTypes: ["Catalog_БанковскиеСчета"],
    });
    expect(c.items![1]).toMatchObject({ quantity: -2, analyticsRefs: [ITEM, WH] });
  });

  it("только расчёты не на той стороне — предупреждение, не ошибка", async () => {
    const r = await check({ end: [bal("60.01", 15, [CP])] });
    expect(r.by("redBalances").status).toBe("warning");
  });
});

describe("проверка закрытия месяца: амортизация и счета-фактуры", () => {
  it("есть ОС и НМА без начисления — предупреждение по обоим; с начислением — ok; счёт выбытия не в счёт", async () => {
    const end = [bal("01.01", 100), bal("04.01", 50)];
    const none = await check({ end });
    expect(none.by("depreciation").status).toBe("warning");
    expect(none.by("depreciation").message).toContain("основные средства (01) и НМА (04)");
    const done = await check({
      end,
      ops: throughSeptember(
        op("2026-09", "АмортизацияИИзносОС"),
        op("2026-09", "АмортизацияНМАИсписаниеРасходовПоНИОКР"),
      ),
    });
    expect(done.by("depreciation").status).toBe("ok");
    // Начислена, но рядом операция с ошибкой: раньше проверка говорила «начисления нет».
    const beside = await check({
      end,
      ops: throughSeptember(
        op("2026-09", "АмортизацияИИзносОС"),
        op("2026-09", "АмортизацияНМАИсписаниеРасходовПоНИОКР"),
        op("2026-09", "ЗакрытиеСчета44", "ВыполненоСОшибками"),
      ),
    });
    expect(beside.by("closing").status).toBe("error");
    expect(beside.by("depreciation").status).toBe("ok");
    const retired = await check({ end: [bal("01.09", 100)] });
    expect(retired.by("depreciation").status).toBe("not_applicable");
  });

  const sale = (n: number, over: Record<string, unknown> = {}) => ({
    Ref_Key: id(300 + n),
    Number: `Р-${n}`,
    Date: "2026-09-10T00:00:00",
    СуммаДокумента: 1200,
    Контрагент_Key: CP,
    ДокументБезНДС: false,
    ...over,
  });
  const posted =
    (...rows: Rows) =>
    (f: string) =>
      f.includes("Posted eq true") ? rows : [];

  it("реализация с НДС без счёта-фактуры названа; реализация с фактурой и без НДС — нет", async () => {
    const r = await check({
      sets: {
        [SALES]: posted(sale(1), sale(2), sale(3, { ДокументБезНДС: true })),
        [INVOICES]: () => [{ Ref_Key: id(400), ДокументОснование: id(301) }],
        Catalog_Контрагенты: () => [{ Ref_Key: CP, Description: "Василёк" }],
      },
    });
    const c = r.by("vatInvoices");
    expect(c.status).toBe("warning");
    expect(c.message).toContain("1 из 2 реализаций с НДС");
    expect(c.message).toContain("2026-10-10");
    expect(c.items).toEqual([
      { number: "Р-2", date: "2026-09-10", ref: id(302), amount: 1200, counterparty: "Василёк" },
    ]);
  });

  it("на все реализации есть фактуры — ok; все без НДС — не нужны", async () => {
    const all = await check({
      sets: {
        [SALES]: posted(sale(1)),
        [INVOICES]: () => [{ Ref_Key: id(400), ДокументыОснования: [{ ДокументОснование: id(301) }] }],
      },
    });
    expect(all.by("vatInvoices").status).toBe("ok");
    const free = await check({ sets: { [SALES]: posted(sale(1, { ДокументБезНДС: true })) } });
    expect(free.by("vatInvoices").message).toContain("Все 1 реализаций месяца без НДС");
  });

  it("реализации или счета-фактуры не в «Составе OData» — проверка пропущена с причиной", async () => {
    const noInvoices = await check({ sets: { [SALES]: posted(sale(1)) } }, {}, undefined, [INVOICES]);
    expect(noInvoices.by("vatInvoices")).toMatchObject({ status: "skipped" });
    expect(noInvoices.by("vatInvoices").message).toContain("«Счёт-фактура выданный» не опубликован");
    const noSales = await check({}, {}, undefined, [SALES]);
    expect(noSales.by("vatInvoices").message).toBe("Документы реализации не опубликованы в OData.");
  });
});
