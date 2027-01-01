import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { CATALOGS, resolveEntity } from "../config/mapping.js";
import { describeObject } from "./publication.js";
import { readByRefs, resolveNames } from "./accounting.js";
import { AggregateOverflowError, fetchAllForAggregation } from "./aggregate.js";
import { cached } from "./cache.js";
import { callAbortError } from "./call-context.js";
import { tradeWithoutAccounting } from "./configuration.js";
import { namesOrGap } from "./gaps.js";
import { and, buildQuery, cmp } from "./query.js";
import { entitySetOfType, refOf } from "./settlements-aging.js";
import { underTimeLimit } from "./uncosted-sales.js";

/**
 * Готовность расчёта себестоимости (УТ 11): идёт ли расчёт, были ли ошибки, сколько документов ждут пересчёта. Источники
 * — те же, что у формы «Закрытие месяца»: ВыполнениеОперацийЗакрытияМесяца и ЗаданияКРасчетуСебестоимости. Регистр
 * СостоянияОперацийЗакрытияМесяца не годится: это запомненный результат последней проверки, у закрытого месяца там
 * «НеВыполнено». КА и ERP сюда не входят: их форма закрытия с этими регистрами не сверена.
 */
const RUNS = "InformationRegister_ВыполнениеОперацийЗакрытияМесяца";
const QUEUE = "InformationRegister_ЗаданияКРасчетуСебестоимости";
const OPERATIONS = "Catalog_ОперацииЗакрытияМесяца";
const CALC_OPERATION = "Распределение затрат и расчет себестоимости";
/** Даты документов последнего месяца читаются не больше чем у стольких: дальше запросов больше, чем пользы. */
const MAX_DATED = 200;

export interface CostReadiness {
  /** Расчёт выполняется прямо сейчас. */
  running?: boolean;
  /** Последний запуск за месяц закончился с ошибками. */
  failed?: Array<{ month: string; organization?: string; organizationRef?: string; finishedAt?: string }>;
  /** Документы, изменённые после расчёта или ещё не рассчитанные. */
  pendingDocuments?: number;
  /** Месяц самого раннего из них. */
  pendingFrom?: string;
  /** Месяцы, которые нужно пересчитать целиком: задание без документа. */
  pendingMonths?: string[];
}

const monthStart = (d: string) => `${d.slice(0, 7)}-01T00:00:00`;
const monthEnd = (d: string) => {
  const [y, m] = d.split("-").map(Number) as [number, number];
  return new Date(Date.UTC(y, m, 0)).toISOString().slice(0, 10);
};
const low = (v: unknown) => refOf(v)?.toLowerCase();

/**
 * Строки регистра сведений без $top: с ним 1С сортирует регистр по ключу с составной ссылкой — на живой УТ 11.5 77 заданий
 * не пришли и за минуту, без него — за 0,1 с. Потолок строк проверяется по ответу.
 */
async function registerRows(
  conn: Connection,
  register: string,
  filter: string,
  select: string[],
): Promise<ODataEntity[]> {
  const rows = (await conn.client.getCollection<ODataEntity>(`${register}${buildQuery({ filter, select })}`))
    .value;
  const cap = conn.behavior.analyticsMaxRows;
  if ((rows ?? []).length > cap) throw new AggregateOverflowError(register, cap);
  return rows ?? [];
}

/** Ref_Key операции расчёта: справочник задаёт 1С, меняется он только с релизом. */
const calcOperation = (conn: Connection): Promise<string> =>
  cached(conn, "month-close:cost-operation", async () => {
    const { rows } = await fetchAllForAggregation(
      conn,
      OPERATIONS,
      { filter: cmp("Description", "eq", `'${CALC_OPERATION}'`), select: ["Ref_Key"] },
      "операции закрытия месяца",
    );
    if (rows.length !== 1) throw new Error(`в справочнике операций нет «${CALC_OPERATION}»`);
    return String(rows[0]!["Ref_Key"]);
  });

/**
 * Запуски расчёта за месяцы отчёта. Ключ регистра — организация, месяц и «расчёт выполняется»: законченный запуск у
 * организации в месяце один, последний. Общий расчёт записан строкой на каждую организацию (живая УТ 11.5).
 */
async function lastRuns(conn: Connection, from: string, to: string, orgKey: string | undefined) {
  const operation = await calcOperation(conn);
  const rows = await registerRows(
    conn,
    RUNS,
    and(
      cmp("Операция_Key", "eq", `guid'${operation}'`),
      cmp("ПериодРасчета", "ge", `datetime'${monthStart(from)}'`),
      cmp("ПериодРасчета", "le", `datetime'${monthEnd(to)}T23:59:59'`),
    ),
    ["Организация_Key", "ПериодРасчета", "РасчетВыполняется", "ДатаОкончания", "БылиОшибки"],
  );
  const mine = rows.filter((r) => !orgKey || low(r["Организация_Key"]) === orgKey.toLowerCase());
  return {
    running: mine.some((r) => r["РасчетВыполняется"] === true),
    failed: mine
      .filter((r) => r["РасчетВыполняется"] !== true && r["БылиОшибки"] === true)
      .sort((a, b) => String(a["ПериодРасчета"]).localeCompare(String(b["ПериодРасчета"]))),
  };
}

/** Очередь пересчёта по месяц даты «по» включительно: незакрытый прошлый месяц меняет себестоимость и следующих. */
async function pending(conn: Connection, to: string, orgKey: string | undefined): Promise<CostReadiness> {
  const rows = await registerRows(
    conn,
    QUEUE,
    and(
      cmp("Месяц", "le", `datetime'${monthStart(to)}'`),
      orgKey ? cmp("Организация_Key", "eq", `guid'${orgKey}'`) : undefined,
    ),
    ["Месяц", "Организация_Key", "Документ", "Документ_Type"],
  );
  // Один документ бывает в нескольких заданиях: считается один раз, с самым ранним месяцем.
  const documents = new Map<string, { month: string; set: string | undefined }>();
  const whole = new Set<string>();
  for (const r of rows) {
    const month = String(r["Месяц"]).slice(0, 7);
    const ref = low(r["Документ"]);
    if (!ref) whole.add(month);
    else if (!documents.has(ref) || documents.get(ref)!.month > month)
      documents.set(ref, { month, set: entitySetOfType(r["Документ_Type"]) });
  }
  // Даты документа в задании нет, только месяц. Она нужна, если отчёт — не по конец месяца: документы после даты «по»
  // ему не мешают. Не прочиталась — документ остаётся в счёте: лишнее предупреждение дешевле пропущенного.
  const late = to < monthEnd(to) ? [...documents].filter(([, d]) => d.month === to.slice(0, 7)) : [];
  if (late.length <= MAX_DATED) {
    const bySet = new Map<string, string[]>();
    for (const [ref, d] of late) if (d.set) bySet.set(d.set, [...(bySet.get(d.set) ?? []), ref]);
    for (const [set, refs] of bySet)
      for (const [ref, doc] of await readByRefs(conn, set, refs, ["Ref_Key", "Date"]))
        if (String(doc["Date"] ?? "").slice(0, 10) > to) documents.delete(ref.toLowerCase());
  }
  const months = [...documents.values()].map((d) => d.month).sort();
  return {
    ...(documents.size ? { pendingDocuments: documents.size, pendingFrom: months[0]! } : {}),
    ...(whole.size ? { pendingMonths: [...whole].sort() } : {}),
  };
}

/** Поле costReadiness и фраза для note; всё готово — ни того, ни другого. Не УТ — проверки нет. */
export async function costReadiness(
  conn: Connection,
  o: { from: string; to: string; orgKey?: string | undefined; budgetMs: number },
): Promise<{ field?: CostReadiness; note?: string }> {
  if (!(await tradeWithoutAccounting(conn))) return {};
  const available = await conn.available();
  const closed = [RUNS, QUEUE, OPERATIONS].filter((s) => !available.has(s));
  if (closed.length)
    return {
      note: `Закончен ли расчёт себестоимости, проверить нельзя: опубликуйте в OData ${closed.map(describeObject).join(", ")}.`,
    };
  let field: CostReadiness | undefined;
  try {
    const timedOut = await underTimeLimit(o.budgetMs, async () => {
      const runs = await lastRuns(conn, o.from, o.to, o.orgKey);
      const queue = await pending(conn, o.to, o.orgKey);
      const refs = runs.failed.flatMap((r) => refOf(r["Организация_Key"]) ?? []);
      const orgSet = resolveEntity(CATALOGS.organizations, available);
      const names =
        orgSet && refs.length
          ? await namesOrGap("организации", resolveNames(conn, orgSet, refs))
          : new Map<string, string>();
      field = {
        ...(runs.running ? { running: true } : {}),
        ...(runs.failed.length
          ? {
              failed: runs.failed.map((r) => {
                const ref = refOf(r["Организация_Key"]);
                const end = String(r["ДатаОкончания"] ?? "");
                return {
                  month: String(r["ПериодРасчета"]).slice(0, 7),
                  ...(ref ? { organizationRef: ref, organization: names.get(ref) ?? ref } : {}),
                  ...(end && !end.startsWith("0001") ? { finishedAt: end } : {}),
                };
              }),
            }
          : {}),
        ...queue,
      };
    });
    if (timedOut)
      return { note: "Закончен ли расчёт себестоимости, проверить не успели: 1С отвечает долго." };
  } catch (e) {
    if (callAbortError()) throw e;
    return {
      note: `Не удалось проверить, закончен ли расчёт себестоимости (${e instanceof Error ? e.message : String(e)}).`,
    };
  }
  const f = field!;
  const facts = [
    ...(f.running ? ["расчёт идёт прямо сейчас"] : []),
    ...(f.failed ?? []).map(
      (r) =>
        `последний расчёт за ${r.month} прошёл с ошибками${r.organization ? ` (${r.organization})` : ""}`,
    ),
    ...(f.pendingDocuments
      ? [`документов ждут пересчёта: ${f.pendingDocuments}, начиная с ${f.pendingFrom}`]
      : []),
    ...(f.pendingMonths ? [`целиком ждут пересчёта: ${f.pendingMonths.join(", ")}`] : []),
  ];
  return facts.length
    ? { field: f, note: `Себестоимость и маржа могут измениться: ${facts.join("; ")}.` }
    : {};
}
