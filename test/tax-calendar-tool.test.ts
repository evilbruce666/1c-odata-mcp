import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { TAX_PATENT_DOCUMENTS } from "../src/config/mapping.js";
import { netAccruals } from "../src/odata/tax-calendar.js";
import { callTool } from "./helpers/call-tool.js";

const TOOL = "read.accounting.get_tax_calendar";
const ORG = "11111111-1111-4111-8111-111111111111";
const ref = (i: number) => `00000000-0000-4000-8000-${String(i).padStart(12, "0")}`;
const USN = ref(1);
const PSN = ref(2);
const IPFIX = ref(3);
const PATENT = ref(9);
const EMPTY = "00000000-0000-0000-0000-000000000000";
const SET = {
  org: "Catalog_Организации",
  chart: "ChartOfAccounts_Хозрасчетный",
  accruals: "InformationRegister_РасчетНачисленияНалоговНаЕНС_RecordType",
  settings: "InformationRegister_НастройкиСистемыНалогообложения",
  journal: "Document_РегламентированныйОтчет",
  notices: "Document_УведомлениеОбИсчисленныхСуммахНалогов",
  calc: "InformationRegister_РасчетНалогаУСН_RecordType",
  usnBook: "AccumulationRegister_КнигаУчетаДоходовИРасходов",
  patentBook: "AccumulationRegister_КнигаУчетаДоходовПатент",
  patents: TAX_PATENT_DOCUMENTS[0],
  payroll: "Document_НачислениеЗарплаты",
} as const;
const ACCOUNTS = [
  { Ref_Key: USN, Code: "68.12", Description: "Налог при УСН" },
  { Ref_Key: PSN, Code: "68.14", Description: "Налог при ПСН" },
  { Ref_Key: IPFIX, Code: "69.06.6", Description: "Взносы ИП" },
];
const KBK = "18210501011011000110";

type Rows = Record<string, Array<Record<string, unknown>> | Error>;
const accrual = (account: string, periodEnd: string, due: string, amount: number, patent = EMPTY) => ({
  СчетУчета_Key: account,
  ПериодРасчета: `${periodEnd}T00:00:00`,
  СрокУплаты: `${due}T00:00:00`,
  ДокументПатент_Key: patent,
  Начислено: amount,
  Active: true,
});
const setting = (extra: Record<string, unknown> = {}) => ({
  Period: "2020-01-01T00:00:00",
  СистемаНалогообложения: "Упрощенная",
  ОбъектНалогообложенияУСН: "Доходы",
  ПрименяетсяУСНПатент: false,
  ...extra,
});
const notice = (day: string, periodEnd: string, amount: number) => ({
  Ref_Key: ref(Number(day.replaceAll("-", "")) + amount),
  Date: `${day}T00:00:00`,
  Налоги: [{ КодБК: KBK, КонецПериода: `${periodEnd}T00:00:00`, Сумма: amount }],
});
const report = (year: number, extra: Record<string, unknown> = {}) => ({
  Ref_Key: ref(year),
  ИсточникОтчета: "РегламентированныйОтчетУСН",
  ДатаНачала: `${year}-01-01T00:00:00`,
  ДатаОкончания: `${year}-12-31T00:00:00`,
  Вид: 0,
  ДатаПодписи: `${year + 1}-04-01T00:00:00`,
  ДатаОтправки: "0001-01-01T00:00:00",
  ...extra,
});

interface Item {
  kind: string;
  title: string;
  due: string;
  status: string;
  dueSource: string;
  amount?: number;
  lawDue?: string;
  notices?: unknown[];
  reports?: Array<Record<string, unknown>>;
}
interface Calendar {
  taxpayer: string;
  regime: { regimes: string[]; source: string };
  items: Item[];
  warnings: string[];
  notes: string[];
  missing: string[];
  vatThreshold?: Array<{
    year: number;
    through: string;
    limit: number;
    basis: string;
    incomeUsn: number;
    incomePatent?: number;
    income: number;
    exceeded?: boolean;
  }>;
  rulesCoverage: { years: number[]; missing: number[] };
  notCovered: string[];
}

/** Сколько запросов к 1С сделал последний вызов, и обороты книг доходов, которые он спрашивал. */
let requests = 0;
let turnovers: Array<{ base: string; fn?: string; args: Record<string, string> }> = [];
/** Строки книги дохода по году начала оборотов. */
type Books = Partial<Record<string, Record<number, number>>>;

async function calendar(
  rows: Rows = {},
  args: Record<string, unknown> = {},
  options: { type?: string; registered?: string; books?: Books; hidden?: string[] } = {},
) {
  turnovers = [];
  const base: Rows = {
    [SET.org]: [
      {
        Ref_Key: ORG,
        Description: "Организация",
        ЮридическоеФизическоеЛицо: options.type ?? "ФизическоеЛицо",
        ДатаРегистрации: `${options.registered ?? "2015-01-01"}T00:00:00`,
      },
    ],
    [SET.chart]: ACCOUNTS,
    [SET.accruals]: [],
    [SET.settings]: [setting()],
    [SET.journal]: [],
    [SET.notices]: [],
    [SET.calc]: [],
    [SET.usnBook]: [],
    [SET.patentBook]: [],
    [SET.patents]: [],
    [SET.payroll]: [],
    ...rows,
  };
  const { result, violations, fake } = await callTool(
    TOOL,
    { from: "2027-01-01", to: "2027-04-30", ...args },
    (q) => {
      const own = base[q.base];
      if (own instanceof Error) throw own;
      if (q.base === SET.usnBook || q.base === SET.patentBook) {
        turnovers.push({ base: q.base, ...(q.fn ? { fn: q.fn } : {}), args: q.args });
        const year = Number(/\d{4}/.exec(q.args["StartPeriod"] ?? "")?.[0]);
        const income = options.books?.[q.base]?.[year];
        if (income === undefined) return own;
        // Графа 4 книги УСН — все поступления: в доход она не идёт.
        return q.base === SET.usnBook
          ? [{ Графа4Turnover: income * 3, Графа5Turnover: income }]
          : [{ Графа4Turnover: income }];
      }
      return own;
    },
    undefined,
    options.hidden,
  );
  requests = fake.requests.length;
  expect(violations).toEqual([]);
  expect(result.isError, JSON.stringify(result.content)).toBeFalsy();
  return result.structuredContent as unknown as Calendar;
}
const find = (c: Calendar, title: RegExp) => c.items.filter((i) => title.test(i.title));

beforeEach(() => {
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(new Date("2027-01-15T12:00:00"));
});
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

describe("сведение записей регистра начислений", () => {
  it("сторно на соседней дате гасит начисление того же патента: платить нечего", () => {
    const net = netAccruals([
      accrual(PSN, "2023-01-31", "2024-04-01", 100, PATENT),
      accrual(PSN, "2023-03-31", "2024-04-01", -100, PATENT),
      accrual(PSN, "2023-01-31", "2025-01-09", 200, PATENT),
      accrual(PSN, "2023-03-31", "2024-12-31", -200, PATENT),
    ]);
    expect(net).toEqual({ due: [], excess: [] });
  });

  it("чужой патент и далёкая дата сторно не гасят: остаток показан отдельно", () => {
    const net = netAccruals([
      accrual(PSN, "2026-01-31", "2026-04-01", 100, PATENT),
      accrual(PSN, "2026-03-31", "2026-04-01", -40, ref(10)),
      accrual(USN, "2026-03-31", "2026-04-28", 500),
      accrual(USN, "2026-06-30", "2026-07-28", -70),
    ]);
    expect(net.due.map((a) => a.amount).sort()).toEqual([100, 500]);
    expect(net.excess.map((a) => a.amount).sort()).toEqual([-40, -70].sort());
  });

  it("годовой налог и аванс за 1 квартал на одном счёте и сроке — две обязанности", () => {
    const net = netAccruals([
      accrual(USN, "2026-12-31", "2027-04-28", 900),
      accrual(USN, "2027-03-31", "2027-04-28", 100),
    ]);
    expect(net.due.map((a) => [a.periodEnd, a.amount]).sort()).toEqual([
      ["2026-12-31", 900],
      ["2027-03-31", 100],
    ]);
  });

  it("строки одного налога и срока складываются, неактивные не считаются", () => {
    const net = netAccruals([
      accrual(USN, "2026-03-31", "2026-04-28", 10.1),
      accrual(USN, "2026-03-31", "2026-04-28", 20.2),
      { ...accrual(USN, "2026-03-31", "2026-04-28", 999), Active: false },
    ]);
    expect(net.due).toMatchObject([{ amount: 30.3, periodEnd: "2026-03-31" }]);
  });
});

describe("платежи", () => {
  it("начисление 1С заменяет строку справочника: одна обязанность — одна строка, сумма и срок из 1С", async () => {
    const c = await calendar({ [SET.accruals]: [accrual(USN, "2026-12-31", "2027-04-28", 1234)] });
    expect(find(c, /^Налог по УСН за 2026/)).toMatchObject([
      { status: "accrued", dueSource: "1c", amount: 1234, due: "2027-04-28" },
    ]);
    expect(c.warnings).toEqual([]);
  });

  it("ИП: налог за год и аванс за 1 квартал 28 апреля — две строки, уведомление сверяется со своей суммой", async () => {
    const c = await calendar({
      [SET.accruals]: [
        accrual(USN, "2026-12-31", "2027-04-28", 900),
        accrual(USN, "2027-03-31", "2027-04-28", 100),
      ],
      [SET.notices]: [notice("2027-04-20", "2027-03-31", 100)],
    });
    expect(find(c, /^Налог по УСН за 2026/)).toMatchObject([{ status: "accrued", amount: 900 }]);
    expect(find(c, /^Аванс по УСН за 1 квартал 2027/)).toMatchObject([{ status: "accrued", amount: 100 }]);
    expect(c.warnings).toEqual([]);
  });

  it("без плана счетов начисление не принимает название уведомления или отчёта", async () => {
    const c = await calendar({
      [SET.chart]: [],
      [SET.accruals]: [accrual(USN, "2027-03-31", "2027-04-28", 100)],
    });
    expect(c.items.filter((i) => i.amount !== undefined)).toMatchObject([
      { kind: "payment", title: "Начислено в 1С: налог без названия счёта" },
    ]);
    expect(c.missing.join(" ")).toContain("Названия налогов");
  });

  it("срок в 1С не как в справочнике — обе даты и предупреждение", async () => {
    const c = await calendar({ [SET.accruals]: [accrual(USN, "2026-12-31", "2027-04-27", 5)] });
    expect(find(c, /^Налог по УСН за 2026/)).toMatchObject([{ due: "2027-04-27", lawDue: "2027-04-28" }]);
    expect(c.warnings.join(" ")).toContain("2027-04-28");
  });

  it("начисление без правила (патент) — своя строка с названием счёта", async () => {
    const c = await calendar({ [SET.accruals]: [accrual(PSN, "2027-01-31", "2027-04-01", 77, PATENT)] });
    expect(find(c, /Налог при ПСН/)).toMatchObject([{ status: "accrued", amount: 77 }]);
  });

  it("без начисления — срок из статьи и без суммы", async () => {
    const c = await calendar();
    for (const item of c.items) expect(item).not.toHaveProperty("amount");
    expect(find(c, /^Налог по УСН за 2026/)).toMatchObject([{ status: "not_accrued", dueSource: "law" }]);
  });

  it("отрицательный остаток — предупреждение, а не платёж", async () => {
    const c = await calendar({ [SET.accruals]: [accrual(USN, "2027-03-31", "2027-04-28", -50)] });
    expect(c.items.filter((i) => i.amount !== undefined)).toEqual([]);
    expect(c.warnings.join(" ")).toContain("отрицательный остаток");
  });
});

describe("режим решает, какие сроки из справочника показать", () => {
  const titles = async (args: Record<string, unknown>, rows: Rows = {}) =>
    (await calendar(rows, args)).items.map((i) => i.title);

  it("параметр regime меняет набор и помечается как слова пользователя", async () => {
    const usn = await titles({ regime: ["usn_income"] });
    const psn = await titles({ regime: ["psn"] });
    expect(usn.some((t) => t.startsWith("Декларация по УСН"))).toBe(true);
    expect(psn.some((t) => t.includes("УСН"))).toBe(false);
    expect((await calendar({}, { regime: ["psn"] })).regime).toMatchObject({ source: "user" });
  });

  it("режим берётся за период обязанности: после ухода с УСН декларация за прошлый год остаётся", async () => {
    const rows = {
      [SET.settings]: [
        setting({ Period: "2027-01-01T00:00:00", СистемаНалогообложения: "Общая" }),
        setting(),
      ],
    };
    const got = await titles({}, rows);
    expect(got).toContain("Декларация по УСН за 2026 год");
    expect(got.some((t) => /2027/.test(t) && t.startsWith("Аванс по УСН"))).toBe(false);
  });

  it("взносы ИП — при любом режиме, даже неизвестном; на НПД и АУСН их нет", async () => {
    const contributions = async (rows: Rows) =>
      (await calendar(rows, { from: "2027-06-01", to: "2027-07-31" })).items.filter((i) => /1%/.test(i.title))
        .length;
    await expect(
      contributions({ [SET.settings]: [setting({ СистемаНалогообложения: "Общая" })] }),
    ).resolves.toBe(1);
    await expect(contributions({ [SET.settings]: [] })).resolves.toBe(1);
    for (const extra of [
      { СистемаНалогообложения: "НалогНаПрофессиональныйДоход" },
      { ПрименяетсяАУСН: true },
    ])
      await expect(contributions({ [SET.settings]: [setting(extra)] })).resolves.toBe(0);
  });

  it("ОСНО известна из настроек: не «не определён», а правил нет", async () => {
    const c = await calendar(
      { [SET.settings]: [setting({ СистемаНалогообложения: "Общая" })] },
      {},
      { type: "ЮридическоеЛицо" },
    );
    expect(c.regime).toMatchObject({ source: "settings", system: "Общая", regimes: [] });
    expect(c.items).toEqual([]);
    expect(c.notes.join(" ")).toContain("«Общая»");
    expect(c.notes.join(" ")).not.toContain("не определён");
    expect(c.notes.join(" ")).not.toContain("taxRegime");
  });

  it("АУСН и НПД названы своими именами, а взносы ИП за себя в заметке не обещаны", async () => {
    const ausn = await calendar({ [SET.settings]: [setting({ ПрименяетсяАУСН: true })] });
    expect(ausn.regime).toMatchObject({ source: "settings", system: "Упрощенная", ausn: true, regimes: [] });
    const ausnNote = ausn.notes.join(" ");
    expect(ausnNote).toContain("АУСН");
    expect(ausnNote).not.toContain("по настройкам 1С — «Упрощенная»");
    expect(ausnNote).not.toContain("взносы ИП за себя");
    const npd = await calendar({
      [SET.settings]: [setting({ СистемаНалогообложения: "НалогНаПрофессиональныйДоход" })],
    });
    expect(npd.regime).not.toHaveProperty("ausn");
    expect(npd.notes.join(" ")).not.toContain("взносы ИП за себя");
    const osno = await calendar({ [SET.settings]: [setting({ СистемаНалогообложения: "Общая" })] });
    expect(osno.notes.join(" ")).toContain("своих сроков налогов для этого режима в справочнике нет");
  });

  it("режим не определён — об этом сказано и предложен параметр", async () => {
    const c = await calendar({ [SET.settings]: [] });
    expect(c.regime).toMatchObject({ source: "unknown", regimes: [] });
    expect(c.notes.join(" ")).toContain("параметром regime");
  });

  it("у организации свои сроки и нет взносов ИП", async () => {
    const c = await calendar({}, {}, { type: "ЮридическоеЛицо" });
    expect(c.taxpayer).toBe("organization");
    expect(find(c, /^Декларация/)).toMatchObject([{ due: "2027-03-25" }]);
    expect(c.items.filter((i) => /взнос/i.test(i.title))).toEqual([]);
  });

  it("обязанности периодов до регистрации не показываются", async () => {
    const c = await calendar({}, {}, { registered: "2027-01-10" });
    expect(find(c, /за 2026 год/)).toEqual([]);
  });
});

describe("отчёты", () => {
  const status = async (journal: Rows[string]) =>
    find(await calendar({ [SET.journal]: journal }), /^Декларация/)[0];

  it("есть документ — prepared, с датой отправки — sent, нет — not_found", async () => {
    await expect(status([report(2026)])).resolves.toMatchObject({
      status: "prepared",
      reports: [{ signed: "2027-04-01", corrective: false }],
    });
    await expect(status([report(2026, { ДатаОтправки: "2027-04-02T00:00:00" })])).resolves.toMatchObject({
      status: "sent",
      reports: [{ sent: "2027-04-02" }],
    });
    await expect(status([report(2025)])).resolves.toMatchObject({ status: "not_found" });
  });

  it("первичный и корректирующий — оба, первичный первым", async () => {
    await expect(
      status([report(2026, { Вид: 1, ДатаПодписи: "2027-09-01T00:00:00" }), report(2026)]),
    ).resolves.toMatchObject({
      reports: [
        { signed: "2027-04-01", corrective: false },
        { signed: "2027-09-01", corrective: true },
      ],
    });
  });

  it("журнал не прочитался — unknown и объяснение, остальной календарь на месте", async () => {
    const c = await calendar({ [SET.journal]: new Error("нет прав") });
    expect(find(c, /^Декларация/)).toMatchObject([{ status: "unknown" }]);
    expect(c.missing.join(" ")).toContain("Статус отчётов неизвестен");
    expect(find(c, /^Налог по УСН/)).toHaveLength(1);
  });
});

describe("уведомления", () => {
  const Q1 = { from: "2027-04-01", to: "2027-04-30" };
  const q1 = async (rows: Rows) => {
    const c = await calendar(rows, Q1);
    return { item: c.items.find((i) => i.kind === "notice")!, warnings: c.warnings };
  };
  const accrued = [accrual(USN, "2027-03-31", "2027-04-28", 300)];
  const calc = (toPay: number) => [{ ПериодРасчета: "2027-03-31T00:00:00", НалогКУплате: toPay }];

  it("квартал не рассчитан — unknown, а не «не найдено»", async () => {
    await expect(q1({})).resolves.toMatchObject({ item: { status: "unknown" } });
  });

  it("рассчитан, платить нечего — not_required; есть что платить — not_found", async () => {
    await expect(q1({ [SET.calc]: calc(0) })).resolves.toMatchObject({ item: { status: "not_required" } });
    await expect(q1({ [SET.calc]: calc(300) })).resolves.toMatchObject({ item: { status: "not_found" } });
    await expect(q1({ [SET.accruals]: accrued })).resolves.toMatchObject({ item: { status: "not_found" } });
  });

  it("расходится с начислением — обе суммы в предупреждении, уведомления не складываются молча", async () => {
    const got = await q1({
      [SET.accruals]: accrued,
      [SET.notices]: [notice("2027-04-20", "2027-03-31", 100), notice("2027-04-22", "2027-03-31", 50)],
    });
    expect(got.item).toMatchObject({ status: "prepared" });
    expect(got.item.notices).toHaveLength(2);
    expect(got.warnings.join(" ")).toMatch(/300 ₽.*100 ₽.*50 ₽/);
  });

  it("совпадает одно из уведомлений или их сумма — предупреждения нет", async () => {
    for (const amounts of [[300], [100, 300], [100, 200]]) {
      const notices = amounts.map((a, i) => notice(`2027-04-2${i}`, "2027-03-31", a));
      await expect(q1({ [SET.accruals]: accrued, [SET.notices]: notices })).resolves.toMatchObject({
        warnings: [],
      });
    }
  });
});

describe("запросы к 1С", () => {
  // Основной тест норм проходит короткую ветку: у синтетических настроек нет УСН. Здесь — все источники.
  it("полная ветка ИП — не больше пятнадцати (четыре — книги доходов за два года, два — признаки выплат сотрудникам), режим одним запросом на все периоды", async () => {
    await calendar({ [SET.accruals]: [accrual(USN, "2026-12-31", "2027-04-28", 1)] }, { from: "2026-01-01" });
    expect(requests).toBeLessThanOrEqual(15);
  });

  it("без регистра настроек — расчёт и патенты читаются по разу, а не на каждую дату", async () => {
    const { fake } = await callTool(TOOL, { from: "2026-01-01", to: "2027-04-30" }, (q) =>
      q.base === SET.settings ? [] : undefined,
    );
    expect(fake.requests.filter((r) => r.resource === SET.settings)).toHaveLength(1);
  });
});

describe("границы", () => {
  it("год вне справочника — сказано об этом, и ни одной чужой даты", async () => {
    const c = await calendar({}, { from: "2028-01-01", to: "2028-04-30" });
    expect(c.rulesCoverage).toMatchObject({ years: [], missing: [2028] });
    expect(c.items).toEqual([]);
    expect(c.warnings.join(" ")).toContain("2028");
    expect(c.notCovered.length).toBeGreaterThan(0);
  });

  it("неверное окно — отказ", async () => {
    for (const args of [
      { from: "2027-05-01", to: "2027-04-01" },
      { from: "2025-01-01", to: "2027-12-31" },
    ]) {
      const { result } = await callTool(TOOL, args);
      expect(result.isError).toBe(true);
    }
    const { result } = await callTool(TOOL, { from: "2027-02-30" });
    expect(result.isError).toBe(true);
    expect(result.content?.[0]?.text).toContain("Такой даты нет");
  });

  it("в Управлении торговлей с несколькими организациями отказ сразу, без просьбы выбрать", async () => {
    const orgs = [1, 2].map((i) => ({ Ref_Key: ref(i), Description: `Организация ${i}` }));
    const { result, queries } = await callTool(
      TOOL,
      {},
      (q) => (q.base === SET.org ? orgs : undefined),
      "ut11",
    );
    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.content)).toContain("налоговому учёту Бухгалтерии");
    expect(JSON.stringify(result.content)).not.toContain("несколько организаций");
    expect(queries).toEqual([]);
  });

  it("в Управлении торговлей — отказ без совета публиковать регистры бухучёта", async () => {
    const { result } = await callTool(TOOL, {}, undefined, "ut11");
    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.content)).toContain("налоговому учёту Бухгалтерии");
  });
});

describe("порог НДС на УСН", () => {
  const notPayer = setting({ ПлательщикНДСПрименяющийУСН: false });
  const vatWarnings = (c: Calendar) => c.warnings.filter((w) => w.startsWith("Порог НДС"));

  it("ИП: доход УСН и патента складывается, превышение за прошлый год — предупреждение", async () => {
    const c = await calendar(
      { [SET.settings]: [setting({ ПлательщикНДСПрименяющийУСН: false, ПрименяетсяУСНПатент: true })] },
      {},
      { books: { [SET.usnBook]: { 2026: 15_000_000, 2027: 100 }, [SET.patentBook]: { 2026: 6_000_000 } } },
    );
    expect(c.vatThreshold).toMatchObject([
      {
        year: 2026,
        through: "2026-12-31",
        incomeUsn: 15_000_000,
        incomePatent: 6_000_000,
        income: 21_000_000,
        limit: 20_000_000,
        exceeded: true,
        basis: "абз. 5 п. 1 ст. 145 НК РФ",
      },
      { year: 2027, through: "2027-01-15", income: 100, exceeded: false, basis: "абз. 3 п. 5 ст. 145 НК РФ" },
    ]);
    expect(vatWarnings(c)).toHaveLength(1);
    expect(vatWarnings(c)[0]).toContain("освобождения от НДС в 2027 году нет");
    expect(vatWarnings(c)[0]).toContain("не плательщик НДС — проверьте");
  });

  it("обороты — по своей организации, с начала года по сегодня, через функцию Turnovers", async () => {
    await calendar({ [SET.settings]: [notPayer] }, {}, { type: "ЮридическоеЛицо" });
    expect(turnovers).toMatchObject([
      { base: SET.usnBook, fn: "Turnovers" },
      { base: SET.usnBook, fn: "Turnovers" },
    ]);
    expect(turnovers[1]!.args).toMatchObject({
      StartPeriod: "datetime'2027-01-01T00:00:00'",
      EndPeriod: "datetime'2027-01-15T23:59:59'",
      Condition: `Организация_Key eq guid'${ORG}'`,
    });
  });

  it("превышение в этом году называет начало обязанности и не определяет месяц", async () => {
    const c = await calendar(
      { [SET.settings]: [notPayer] },
      {},
      { type: "ЮридическоеЛицо", books: { [SET.usnBook]: { 2027: 20_000_000.01 } } },
    );
    expect(vatWarnings(c)).toHaveLength(1);
    expect(vatWarnings(c)[0]).toContain("с 1-го числа месяца после месяца превышения");
  });

  it("ровно порог — не превышение; приближение предупреждением не бывает", async () => {
    const c = await calendar(
      { [SET.settings]: [notPayer] },
      {},
      { type: "ЮридическоеЛицо", books: { [SET.usnBook]: { 2026: 20_000_000, 2027: 19_999_999 } } },
    );
    expect(c.vatThreshold!.map((f) => f.exceeded)).toEqual([false, false]);
    expect(vatWarnings(c)).toEqual([]);
  });

  it("книга патента не читается — «не превышен» не говорится, причина названа один раз", async () => {
    const c = await calendar(
      { [SET.settings]: [notPayer], [SET.patentBook]: new Error("нет прав") },
      {},
      { books: { [SET.usnBook]: { 2026: 21_000_000, 2027: 5 } } },
    );
    expect(c.vatThreshold!.map((f) => f.exceeded)).toEqual([true, undefined]);
    expect(c.vatThreshold![1]).not.toHaveProperty("incomePatent");
    expect(c.missing.filter((m) => m.startsWith("Доход по патенту"))).toHaveLength(1);
  });

  it("в книгах нет записей — «не проверен», а не ноль", async () => {
    const c = await calendar({ [SET.settings]: [notPayer] });
    expect(c.vatThreshold).toBeUndefined();
    expect(c.notes.filter((n) => /Порог НДС за 202[67] год не проверен/.test(n))).toHaveLength(2);
  });

  it("год до регистрации не проверяется", async () => {
    const c = await calendar(
      { [SET.settings]: [notPayer] },
      {},
      { registered: "2027-01-10", books: { [SET.usnBook]: { 2027: 1 } } },
    );
    expect(c.vatThreshold!.map((f) => f.year)).toEqual([2027]);
    expect(c.notes.join(" ")).not.toContain("2026 год не проверен");
  });

  it("режим назван параметром — «плательщик НДС» всё равно берётся из настроек 1С", async () => {
    const named = { regime: ["usn_income"] };
    const books = { [SET.usnBook]: { 2026: 21_000_000 } };
    const payer = await calendar(
      { [SET.settings]: [setting({ ПлательщикНДСПрименяющийУСН: true })] },
      named,
      { books },
    );
    expect(payer.vatThreshold).toBeUndefined();
    expect(vatWarnings(payer)).toEqual([]);
    expect(turnovers).toEqual([]);
    const other = await calendar({ [SET.settings]: [notPayer] }, named, { books });
    expect(vatWarnings(other)[0]).toContain("не плательщик НДС — проверьте");
  });

  it("настройки при названном режиме не читаются — порог проверяется, причина названа", async () => {
    const c = await calendar(
      { [SET.settings]: new Error("нет прав") },
      { regime: ["usn_income"] },
      { books: { [SET.usnBook]: { 2026: 1 } } },
    );
    expect(c.vatThreshold).toHaveLength(1);
    expect(c.missing.join(" ")).toContain("плательщик ли НДС");
  });

  it("плательщику НДС и не на УСН порог не нужен: книги не читаются", async () => {
    for (const extra of [{ ПлательщикНДСПрименяющийУСН: true }, { СистемаНалогообложения: "Общая" }]) {
      const c = await calendar({ [SET.settings]: [setting(extra)] });
      expect(c.vatThreshold).toBeUndefined();
      expect(turnovers).toEqual([]);
    }
  });
});

/**
 * «Не прочитано» — не «пусто». Каждый необязательный источник: прочитан и пуст, не опубликован, не читается.
 * Утверждать «не начислено», «не рассчитан», «не требуется», «нет записей» можно только по прочитанному.
 */
describe("непрочитанный источник не выдаётся за факт", () => {
  const WINDOW = { from: "2027-04-01", to: "2027-04-30" };
  const advance = accrual(USN, "2027-03-31", "2027-04-28", 100);
  const zero = [{ ПериодРасчета: "2027-03-31T00:00:00", НалогКУплате: 0 }];
  const unread = ["не опубликован", "ошибка чтения"] as const;
  const broken = (set: string, how: (typeof unread)[number], rows: Rows = {}) =>
    how === "не опубликован"
      ? { rows, hidden: [set] }
      : { rows: { ...rows, [set]: new Error("нет прав") }, hidden: [] };
  const run = (
    { rows, hidden }: { rows: Rows; hidden: string[] },
    options: { type?: string; books?: Books } = {},
  ) => calendar(rows, WINDOW, { ...options, hidden });
  const q1 = (c: Calendar, kind: string) =>
    c.items.filter((i) => i.kind === kind && /за 1 квартал 2027/.test(i.title));
  const note = (i: Item | undefined) => (i as { note?: string } | undefined)?.note ?? "";

  const expectUnidentified = (c: Calendar) => {
    expect(q1(c, "payment")).toMatchObject([{ status: "unknown" }]);
    // Само начисление не теряется: оно показано без названия налога.
    expect(c.items.filter((i) => i.status === "accrued" && i.amount === 100)).toHaveLength(1);
    // Начисления другого периода неопознанным этот платёж не делают.
    expect(find(c, /^Налог по УСН за 2026/)).toMatchObject([{ status: "not_accrued" }]);
    expect(q1(c, "notice")).toMatchObject([{ status: "unknown" }]);
    expect(note(q1(c, "notice")[0])).toContain("счёт не прочитан");
    expect(c.missing.join(" ")).toMatch(/[Пп]лан счетов|Названия/);
  };

  for (const how of unread)
    it(`план счетов: ${how} — платёж этого периода неизвестен, а не «не начислено»`, async () => {
      const c = await run(broken(SET.chart, how, { [SET.accruals]: [advance], [SET.calc]: zero }));
      expectUnidentified(c);
    });

  it("план счетов вернул не все счета — то же и названо в missing", async () => {
    const other = accrual(PSN, "2025-12-31", "2027-04-28", 5);
    const c = await calendar(
      {
        [SET.chart]: ACCOUNTS.filter((a) => a.Ref_Key === PSN),
        [SET.accruals]: [advance, other],
        [SET.calc]: zero,
      },
      WINDOW,
    );
    expectUnidentified(c);
  });

  it("счета прочитаны, начисления нет — «не начислено», квартал с нулём — «не требуется»", async () => {
    const c = await calendar({ [SET.calc]: zero }, WINDOW);
    expect(q1(c, "payment")).toMatchObject([{ status: "not_accrued" }]);
    expect(q1(c, "notice")).toMatchObject([{ status: "not_required" }]);
  });

  it("расчёт УСН прочитан и пуст — «квартал не рассчитан»", async () => {
    const c = await calendar({}, WINDOW);
    expect(note(q1(c, "notice")[0])).toContain("не рассчитан");
  });

  for (const how of unread) {
    it(`расчёт УСН: ${how} — «не прочитан», а не «не рассчитан»`, async () => {
      const c = await run(broken(SET.calc, how));
      expect(q1(c, "notice")).toMatchObject([{ status: "unknown" }]);
      expect(note(q1(c, "notice")[0])).toContain("не прочитан");
      expect(note(q1(c, "notice")[0])).not.toContain("не рассчитан");
      expect(c.missing.join(" ")).toContain("Расчёт УСН");
    });

    it(`уведомления: ${how} — статус неизвестен`, async () => {
      const c = await run(broken(SET.notices, how, { [SET.calc]: zero }));
      expect(q1(c, "notice")).toMatchObject([{ status: "unknown" }]);
      expect(note(q1(c, "notice")[0])).toBe("");
      expect(c.missing.join(" ")).toContain("Уведомления");
    });

    it(`журнал отчётов: ${how} — статус неизвестен, а не «не найден»`, async () => {
      const c = await run(broken(SET.journal, how));
      const reports = c.items.filter((i) => i.kind === "report");
      expect(reports.length).toBeGreaterThan(0);
      expect(reports.every((i) => i.status === "unknown")).toBe(true);
      expect(c.missing.join(" ")).toContain("отчётов");
    });

    it(`книга доходов УСН: ${how} — порога нет, причина названа`, async () => {
      const c = await run(broken(SET.usnBook, how), { type: "ЮридическоеЛицо" });
      expect(c.vatThreshold).toBeUndefined();
      expect(c.notes.join(" ")).not.toContain("нет записей");
      expect(c.missing.join(" ")).toContain("Порог НДС не проверен");
    });

    it(`книга патента: ${how}, в книге УСН пусто — не «в книгах нет записей»`, async () => {
      const c = await run(broken(SET.patentBook, how));
      expect(c.vatThreshold).toBeUndefined();
      const about = c.notes.filter((n) => n.startsWith("Порог НДС за"));
      expect(about).toHaveLength(2);
      for (const n of about) expect(n).toContain("книга патента не прочитана");
      expect(c.missing.join(" ")).toContain("Доход по патенту");
    });
  }
});

/**
 * Сроки УСН берутся по режиму того периода, за который обязанность. Не знаем режим периода — не показываем сроки,
 * но называем их: молча пропавшая декларация — пропущенный срок.
 */
describe("режим за период обязанности неизвестен", () => {
  const WINDOW = { from: "2027-01-15", to: "2027-04-30" };
  const ORGANIZATION = { type: "ЮридическоеЛицо" };
  const hiddenWarnings = (c: Calendar) => c.warnings.filter((w) => w.includes("остаются сроки"));
  const lost = ["«Декларация по УСН за 2026 год»", "«Налог по УСН за 2026 год"];

  const expectNamed = (c: Calendar) => {
    expect(find(c, /за 2026 год/).filter((i) => i.status !== "accrued")).toEqual([]);
    expect(hiddenWarnings(c)).toHaveLength(1);
    for (const title of lost) expect(hiddenWarnings(c)[0]).toContain(title);
    // То, что режим позволяет показать, в предупреждение не попадает.
    expect(hiddenWarnings(c)[0]).not.toContain("за 1 квартал 2027");
    expect(find(c, /за 1 квартал 2027/).length).toBeGreaterThan(0);
    expect(hiddenWarnings(c)[0]).toContain("параметром regime");
  };

  it("записи настроек начинаются позже периода — декларация и налог названы", async () => {
    const c = await calendar(
      { [SET.settings]: [setting({ Period: "2027-01-01T00:00:00" })] },
      WINDOW,
      ORGANIZATION,
    );
    expectNamed(c);
    expect(hiddenWarnings(c)[0]).toMatch(/2027-03-\d\d/);
  });

  it("косвенно: на сегодня расчёт есть, за прошлый год нет — декларация названа", async () => {
    vi.setSystemTime(new Date("2027-04-10T12:00:00"));
    const c = await calendar(
      { [SET.calc]: [{ ПериодРасчета: "2027-03-31T00:00:00", ОбъектНалогообложения: "Доходы" }] },
      { from: "2027-03-01", to: "2027-04-30" },
      { ...ORGANIZATION, hidden: [SET.settings] },
    );
    expect(c.regime).toMatchObject({ regimes: ["usn_income"], source: "inferred" });
    expect(hiddenWarnings(c)).toHaveLength(1);
    for (const title of lost) expect(hiddenWarnings(c)[0]).toContain(title);
  });

  it("косвенно: на сегодня режим не определён целиком — об этом заметка, второго предупреждения нет", async () => {
    const c = await calendar(
      { [SET.calc]: [{ ПериодРасчета: "2027-03-31T00:00:00", ОбъектНалогообложения: "Доходы" }] },
      { from: "2027-01-15", to: "2027-04-30" },
      { ...ORGANIZATION, hidden: [SET.settings] },
    );
    // На сегодня (15.01) расчётов ещё нет: режим не определён целиком, об этом говорит отдельная заметка.
    expect(c.notes.join(" ")).toContain("Режим не определён");
    expect(hiddenWarnings(c)).toEqual([]);
  });

  it("косвенно виден только патент — отсутствие следов УСН не значит, что её не было", async () => {
    const c = await calendar(
      {
        [SET.patents]: [{ ДатаНачала: "2026-01-01T00:00:00", ДатаОкончания: "2027-12-31T00:00:00" }],
      },
      WINDOW,
      { hidden: [SET.settings] },
    );
    expect(c.regime.regimes).toEqual(["psn"]);
    expect(hiddenWarnings(c)).toHaveLength(1);
    expect(hiddenWarnings(c)[0]).toContain(lost[0]);
  });

  for (const [name, now] of [
    ["«Общая»", { СистемаНалогообложения: "Общая" }],
    ["АУСН", { ПрименяетсяАУСН: true }],
  ] as const)
    it(`сегодня ${name}, настройки начинаются в этом году — предупреждение о прошлом не спорит с заметкой`, async () => {
      const c = await calendar(
        { [SET.settings]: [setting({ Period: "2027-01-01T00:00:00", ...now })] },
        WINDOW,
        ORGANIZATION,
      );
      expect(hiddenWarnings(c)).toHaveLength(1);
      expect(hiddenWarnings(c)[0]).toContain("начинаются с 2027-01-01, режим до этой даты 1С не знает");
      expect(hiddenWarnings(c)[0]).toContain("Если в то время была УСН");
      expect(c.notes.join(" ")).toContain("Режим на сегодня по настройкам 1С");
      expect(find(c, /по УСН/)).toEqual([]);
    });

  it("в прошлом был другой известный режим — сроков УСН за него нет и предупреждать не о чем", async () => {
    const c = await calendar(
      {
        [SET.settings]: [
          setting({ Period: "2027-01-01T00:00:00" }),
          setting({ Period: "2020-01-01T00:00:00", СистемаНалогообложения: "Общая" }),
        ],
      },
      WINDOW,
      ORGANIZATION,
    );
    expect(find(c, /за 2026 год/)).toEqual([]);
    expect(hiddenWarnings(c)).toEqual([]);
  });

  it("срок вне окна не называется, начисленное в 1С не считается пропавшим", async () => {
    const late = { [SET.settings]: [setting({ Period: "2027-01-01T00:00:00" })] };
    const outside = await calendar(late, { from: "2027-05-01", to: "2027-06-30" }, ORGANIZATION);
    expect(hiddenWarnings(outside)).toEqual([]);
    const accrued = await calendar(
      { ...late, [SET.accruals]: [accrual(USN, "2026-12-31", "2027-03-29", 10)] },
      WINDOW,
      ORGANIZATION,
    );
    expect(find(accrued, /^Налог по УСН за 2026/)).toMatchObject([{ status: "accrued", amount: 10 }]);
    expect(hiddenWarnings(accrued)[0]).not.toContain("«Налог по УСН за 2026");
    expect(hiddenWarnings(accrued)[0]).toContain(lost[0]);
  });

  it("режим назван параметром — пропавшего нет", async () => {
    const c = await calendar(
      { [SET.settings]: [setting({ Period: "2027-01-01T00:00:00" })] },
      { ...WINDOW, regime: ["usn_income"] },
      ORGANIZATION,
    );
    expect(find(c, /^Декларация по УСН за 2026/)).toHaveLength(1);
    expect(hiddenWarnings(c)).toEqual([]);
  });
});

describe("«Упрощенная» без объекта налогообложения", () => {
  const WINDOW = { from: "2027-01-15", to: "2027-04-30" };
  const noObject = (extra: Record<string, unknown> = {}) =>
    setting({ ОбъектНалогообложенияУСН: "", ПлательщикНДСПрименяющийУСН: false, ...extra });
  const shown = [/^Декларация по УСН за 2026/, /^Налог по УСН за 2026/, /^Аванс по УСН за 1 квартал 2027/];

  for (const [name, extra] of [
    ["без патента", {}],
    ["с патентом", { ПрименяетсяУСНПатент: true }],
  ] as const)
    it(`${name}: сроки УСН в списке — они одинаковы для обоих объектов, объект не придуман`, async () => {
      const c = await calendar({ [SET.settings]: [noObject(extra)] }, WINDOW, { type: "ЮридическоеЛицо" });
      for (const title of shown) expect(find(c, title), String(title)).toHaveLength(1);
      expect(c.regime.regimes.filter((r) => r.startsWith("usn"))).toEqual([]);
      expect(c.warnings.filter((w) => w.includes("остаются сроки"))).toEqual([]);
      expect(c.notes.join(" ")).toContain("Объект налогообложения УСН в настройках не заполнен");
      expect(c.notes.join(" ")).not.toMatch(/в справочнике нет|сроки УСН не показаны/);
    });

  it("порог НДС проверяется так же, как при заполненном объекте", async () => {
    const c = await calendar({ [SET.settings]: [noObject()] }, WINDOW, {
      type: "ЮридическоеЛицо",
      books: { [SET.usnBook]: { 2026: 21_000_000 } },
    });
    expect(c.vatThreshold).toMatchObject([{ year: 2026, exceeded: true }]);
  });

  it("АУСН под тем же названием системы сроков УСН не получает", async () => {
    const c = await calendar({ [SET.settings]: [noObject({ ПрименяетсяАУСН: true })] }, WINDOW, {
      type: "ЮридическоеЛицо",
    });
    expect(c.items).toEqual([]);
    expect(c.vatThreshold).toBeUndefined();
    expect(turnovers).toEqual([]);
  });
});

describe("сверка уведомления с начислением", () => {
  const WINDOW = { from: "2027-04-01", to: "2027-04-30" };
  const advance = accrual(USN, "2027-03-31", "2027-04-28", 100);
  const filed = [notice("2027-04-20", "2027-03-31", 70)];
  const noticeItem = (c: Calendar) =>
    c.items.find((i) => i.kind === "notice" && /за 1 квартал 2027/.test(i.title)) as Item & { note?: string };
  const mismatch = (c: Calendar) => c.warnings.filter((w) => w.includes("в уведомлениях"));

  for (const [name, chart] of [
    ["план счетов пуст", []],
    ["вернулся не тот счёт", ACCOUNTS.filter((a) => a.Ref_Key === PSN)],
  ] as const)
    it(`${name}: уведомление подано, сверить нельзя — об этом сказано у строки`, async () => {
      const c = await calendar(
        { [SET.chart]: [...chart], [SET.accruals]: [advance], [SET.notices]: filed },
        WINDOW,
      );
      expect(noticeItem(c).status).toBe("prepared");
      expect(noticeItem(c).note).toContain("не сверена");
      expect(mismatch(c)).toEqual([]);
    });

  it("счёт прочитан — расхождение в warnings, пометки «не сверена» нет", async () => {
    const c = await calendar({ [SET.accruals]: [advance], [SET.notices]: filed }, WINDOW);
    expect(mismatch(c)).toHaveLength(1);
    expect(noticeItem(c).note).toBeUndefined();
  });

  it("начисление УСН опознано, неопознано чужое того же квартала — сверка идёт", async () => {
    const other = accrual(PSN, "2027-03-31", "2027-04-28", 5);
    const c = await calendar(
      {
        [SET.chart]: ACCOUNTS.filter((a) => a.Ref_Key === USN),
        [SET.accruals]: [advance, other],
        [SET.notices]: filed,
      },
      WINDOW,
    );
    expect(mismatch(c)).toHaveLength(1);
    expect(noticeItem(c).note).toBeUndefined();
  });
});

describe("отчёты за сотрудников", () => {
  const NDFL = ref(20);
  const UNKNOWN = ref(21);
  const chart = [...ACCOUNTS, { Ref_Key: NDFL, Code: "68.01", Description: "НДФЛ" }];
  const ndfl = accrual(NDFL, "2026-12-31", "2027-01-28", 1300);
  const employerItems = (c: Calendar) =>
    c.items.filter((i) => /6-НДФЛ|страховым взносам|Персонифицированные|ЕФС-1/.test(i.title));
  const quiet = (c: Calendar) => [...c.warnings, ...c.missing].filter((t) => /сотрудник/.test(t));

  it("начислен НДФЛ — сроки 6-НДФЛ, РСВ, персонифицированных и ЕФС-1 со статусом из журнала", async () => {
    const c = await calendar({
      [SET.chart]: chart,
      [SET.accruals]: [ndfl],
      [SET.journal]: [
        report(2026, {
          ИсточникОтчета: "РегламентированныйОтчетРасчетПоСтраховымВзносам",
          ДатаОтправки: "2027-01-20T00:00:00",
        }),
      ],
    });
    const got = employerItems(c).map((i) => [i.due, i.title, i.status]);
    expect(got).toEqual([
      ["2027-01-25", "ЕФС-1, взносы на травматизм (подраздел 2.1) за 2026 год", "not_found"],
      ["2027-01-25", "Расчёт по страховым взносам за 2026 год", "sent"],
      ["2027-02-25", "6-НДФЛ за 2026 год", "not_found"],
      ["2027-02-25", "Персонифицированные сведения о физлицах за январь 2027", "not_found"],
      ["2027-03-25", "Персонифицированные сведения о физлицах за февраль 2027", "not_found"],
      ["2027-04-26", "6-НДФЛ за 1 квартал 2027", "not_found"],
      ["2027-04-26", "ЕФС-1, взносы на травматизм (подраздел 2.1) за 1 квартал 2027", "not_found"],
      ["2027-04-26", "Расчёт по страховым взносам за 1 квартал 2027", "not_found"],
    ]);
    // За март — в разделе 3 РСВ.
    expect(find(c, /за март/)).toEqual([]);
    expect(quiet(c)).toEqual([]);
  });

  it("режим не важен: неизвестный, ОСНО, названный пользователем — сроки те же", async () => {
    const cases: Array<[Rows, Record<string, unknown>]> = [
      [{ [SET.settings]: [] }, {}],
      [{ [SET.settings]: [setting({ СистемаНалогообложения: "Общая" })] }, {}],
      [{}, { regime: ["psn"] }],
    ];
    for (const [rows, args] of cases) {
      const c = await calendar({ [SET.chart]: chart, [SET.accruals]: [ndfl], ...rows }, args, {
        type: "ЮридическоеЛицо",
      });
      expect(employerItems(c), JSON.stringify(args)).toHaveLength(8);
    }
    const osno = await calendar(
      {
        [SET.chart]: chart,
        [SET.accruals]: [ndfl],
        [SET.settings]: [setting({ СистемаНалогообложения: "Общая" })],
      },
      {},
      { type: "ЮридическоеЛицо" },
    );
    expect(osno.notes.join(" ")).toContain("своих сроков налогов для этого режима в справочнике нет");
  });

  it("АУСН — отчётов за сотрудников нет, и об этом сказано со статьями", async () => {
    const c = await calendar({
      [SET.chart]: chart,
      [SET.accruals]: [ndfl],
      [SET.settings]: [setting({ ПрименяетсяАУСН: true })],
    });
    expect(employerItems(c)).toEqual([]);
    expect(c.notes.join(" ")).toContain("за периоды на АУСН не показаны");
  });

  it("признаков нет и всё прочитано — ни сроков, ни предупреждений", async () => {
    const c = await calendar();
    expect(employerItems(c)).toEqual([]);
    expect(quiet(c)).toEqual([]);
    expect(c.notes.join(" ")).not.toContain("АУСН");
  });

  it("журнал и зарплата только добавляют признак: их нет в «Составе» — молча", async () => {
    const c = await calendar({}, {}, { hidden: [SET.journal, SET.payroll] });
    expect(employerItems(c)).toEqual([]);
    expect(quiet(c)).toEqual([]);
  });

  it("признак по журналу: отчёт за сотрудников за прошлый период", async () => {
    const c = await calendar({
      [SET.journal]: [
        report(2026, {
          ИсточникОтчета: "РегламентированныйОтчет6_НДФЛ",
          ДатаОкончания: "2026-09-30T00:00:00",
        }),
      ],
    });
    expect(employerItems(c)).toHaveLength(8);
  });

  it("взносы ИП за себя и помеченные на удаление документы — не признак", async () => {
    const own = await calendar({ [SET.accruals]: [accrual(IPFIX, "2026-12-31", "2027-01-28", 500)] });
    expect(employerItems(own)).toEqual([]);
    // Фейк не применяет $filter — проверяем сам отбор: организация, без помеченных, только отчёты за сотрудников.
    const { queries } = await callTool(TOOL, { from: "2027-01-01", to: "2027-04-30" }, (q) =>
      q.base === SET.org ? undefined : [],
    );
    const probes = queries.filter(
      (q) => q.base === SET.payroll || (q.base === SET.journal && q.params.get("$top") === "1"),
    );
    expect(probes.map((q) => q.base).sort()).toEqual([SET.journal, SET.payroll].sort());
    for (const q of probes) {
      expect(q.params.get("$filter")).toContain("DeletionMark eq false");
      expect(q.params.get("$filter")).toContain("Организация_Key eq guid'");
    }
    expect(probes.find((q) => q.base === SET.journal)!.params.get("$filter")).toContain(
      "ИсточникОтчета eq 'РегламентированныйОтчет6_НДФЛ'",
    );
  });

  it("признак по начислению зарплаты", async () => {
    const c = await calendar({ [SET.payroll]: [{ Ref_Key: ref(30), Date: "2026-11-30T00:00:00" }] });
    expect(employerItems(c)).toHaveLength(8);
  });

  it("не понять, есть ли выплаты — сроки не показаны, но названы с причиной", async () => {
    const unread = await calendar({ [SET.accruals]: [accrual(UNKNOWN, "2026-12-31", "2027-01-28", 5)] });
    expect(employerItems(unread)).toEqual([]);
    const [warning] = unread.warnings.filter((w) => /сотрудник/.test(w));
    expect(warning).toContain("Не прочитаны счета части начислений");
    expect(warning).toContain("«6-НДФЛ за 2026 год» — 2027-02-25");
    expect(warning).not.toContain("за март");

    const failed = await calendar({ [SET.journal]: new Error("сбой 1С") });
    expect(employerItems(failed)).toEqual([]);
    expect(failed.missing.join(" ")).toContain("Не проверено, есть ли выплаты сотрудникам");
    expect(failed.warnings.join(" ")).toContain("Не прочитаны журнал отчётов");
  });
});

describe("тексты об отчётах за сотрудников не спорят со строками", () => {
  const NDFL = ref(20);
  const IPNDFL = ref(22);
  const UNKNOWN = ref(21);
  const chart = [
    ...ACCOUNTS,
    { Ref_Key: NDFL, Code: "68.01", Description: "НДФЛ" },
    { Ref_Key: IPNDFL, Code: "68.21", Description: "НДФЛ ИП" },
  ];
  const EMP = /6-НДФЛ|страховым взносам|Персонифицированные|ЕФС-1/;
  const ndfl = accrual(NDFL, "2026-12-31", "2027-01-28", 1300);
  const AUSN = { Period: "2027-01-01T00:00:00", ПрименяетсяАУСН: true };
  const ORGANIZATION = { type: "ЮридическоеЛицо" };

  it("переход на АУСН с 1 января: отчёты за 2026 год показаны, и ни одна заметка их не отрицает", async () => {
    // Записи настроек — новыми первыми, как их отдаёт 1С по orderby: фейк не сортирует.
    const c = await calendar(
      { [SET.chart]: chart, [SET.accruals]: [ndfl], [SET.settings]: [setting(AUSN), setting()] },
      { from: "2027-01-01", to: "2027-02-28" },
      ORGANIZATION,
    );
    expect(find(c, /6-НДФЛ за 2026 год/)).toHaveLength(1);
    expect(find(c, /за январь 2027/)).toEqual([]);
    const notes = c.notes.join(" ");
    expect(notes).toContain("за периоды на АУСН не показаны");
    expect(notes).not.toContain("есть только");
    expect(notes).not.toContain("На АУСН отчётов за сотрудников нет");
  });

  it("скрытый на АУСН отчёт сразу за краем окна — заметки о нём нет, а за краем внутри — есть", async () => {
    // В окне только отчёты за 2026 год (тогда была УСН); январские персонифицированные (АУСН) — со сроком 25.02.
    const rows = { [SET.chart]: chart, [SET.accruals]: [ndfl], [SET.settings]: [setting(AUSN), setting()] };
    const before = await calendar(rows, { from: "2027-01-01", to: "2027-02-24" }, ORGANIZATION);
    expect(before.items.filter((i) => EMP.test(i.title)).length).toBeGreaterThan(0);
    expect(before.notes.join(" ")).not.toContain("за периоды на АУСН");
    const after = await calendar(rows, { from: "2027-01-01", to: "2027-02-25" }, ORGANIZATION);
    expect(after.notes.join(" ")).toContain("за периоды на АУСН");
  });

  it("узкое окно: заметка о режиме не обещает отчётов, которых в окне нет", async () => {
    const c = await calendar(
      {
        [SET.chart]: chart,
        [SET.accruals]: [ndfl],
        [SET.settings]: [setting({ СистемаНалогообложения: "Общая" })],
      },
      { from: "2027-01-01", to: "2027-01-20" },
      ORGANIZATION,
    );
    expect(c.items.filter((i) => EMP.test(i.title))).toEqual([]);
    expect(c.notes.join(" ")).not.toContain("отчёты за сотрудников");
    expect(c.notes.join(" ")).not.toContain("взносы ИП");
  });

  it("журнал не читается, а зарплата подтверждает выплаты — «не проверено» не говорится", async () => {
    const c = await calendar(
      {
        [SET.journal]: new Error("сбой 1С"),
        [SET.payroll]: [{ Ref_Key: ref(30), Date: "2026-11-30T00:00:00" }],
      },
      {},
      ORGANIZATION,
    );
    expect(c.items.filter((i) => EMP.test(i.title)).length).toBeGreaterThan(0);
    expect(c.missing.join(" ")).not.toContain("есть ли выплаты");
  });

  it("на АУСН сбой журнала не даёт «не проверено, есть ли выплаты»", async () => {
    const c = await calendar({
      [SET.journal]: new Error("сбой 1С"),
      [SET.settings]: [setting({ ПрименяетсяАУСН: true })],
    });
    expect(c.missing.join(" ")).not.toContain("есть ли выплаты");
  });

  it("НДФЛ самого ИП (68.21) — не признак выплат", async () => {
    const c = await calendar({
      [SET.chart]: chart,
      [SET.accruals]: [accrual(IPNDFL, "2026-12-31", "2027-01-28", 700)],
    });
    expect(c.items.filter((i) => EMP.test(i.title))).toEqual([]);
  });

  it("план счетов не прочитан совсем — не «части начислений»", async () => {
    const c = await calendar({ [SET.chart]: new Error("сбой 1С"), [SET.accruals]: [ndfl] });
    const [warning] = c.warnings.filter((w) => /сотрудник/.test(w));
    expect(warning).toContain("счета начислений");
    expect(warning).not.toContain("части начислений");
  });

  // Матрица: режим в периоде и сегодня, источник признака, окно. Ни один текст не спорит со строками.
  const regimes: Array<[string, Array<Record<string, unknown>>]> = [
    ["УСН", [setting()]],
    ["Общая", [setting({ СистемаНалогообложения: "Общая" })]],
    ["АУСН давно", [setting({ ПрименяетсяАУСН: true })]],
    ["АУСН с 1 января", [setting(AUSN), setting()]],
    ["с АУСН на УСН", [setting({ Period: "2027-01-01T00:00:00" }), setting({ ПрименяетсяАУСН: true })]],
    ["нет настроек", []],
  ];
  const signals: Array<[string, Rows]> = [
    ["начисление НДФЛ", { [SET.accruals]: [ndfl] }],
    ["зарплата", { [SET.payroll]: [{ Ref_Key: ref(30), Date: "2026-11-30T00:00:00" }] }],
    [
      "сбой журнала + зарплата",
      {
        [SET.journal]: new Error("сбой 1С"),
        [SET.payroll]: [{ Ref_Key: ref(30), Date: "2026-11-30T00:00:00" }],
      },
    ],
    ["сбой журнала", { [SET.journal]: new Error("сбой 1С") }],
    ["непрочитанный счёт", { [SET.accruals]: [accrual(UNKNOWN, "2026-12-31", "2027-01-28", 5)] }],
    ["признаков нет", {}],
  ];
  const windows: Array<[string, string]> = [
    ["2027-01-01", "2027-04-30"],
    ["2027-01-01", "2027-01-20"],
    ["2027-09-01", "2027-11-30"],
  ];
  it("матрица: режим × признак × окно", async () => {
    for (const [regimeName, rows] of regimes)
      for (const [signalName, signal] of signals)
        for (const [from, to] of windows) {
          const label = `${regimeName} / ${signalName} / ${from}..${to}`;
          const c = await calendar(
            { [SET.chart]: chart, [SET.settings]: rows, ...signal },
            { from, to },
            ORGANIZATION,
          );
          const shown = c.items.filter((i) => EMP.test(i.title));
          const notes = c.notes.join(" ");
          expect(notes, label).not.toContain("есть только");
          expect(notes, label).not.toContain("На АУСН отчётов за сотрудников нет");
          // Скрытые по неизвестности названы только те, которых нет в строках.
          for (const w of c.warnings.filter((w) => /выплаты сотрудникам/.test(w)))
            for (const i of shown) expect(w, label).not.toContain(`«${i.title}»`);
          // «Не проверено» — только когда отчётов нет, и рядом названы скрытые сроки.
          if (c.missing.some((m) => m.includes("есть ли выплаты"))) {
            expect(shown, label).toEqual([]);
            expect(c.warnings.join(" "), label).toContain("Если они есть, остаются сроки");
          }
        }
  }, 60_000);
});
