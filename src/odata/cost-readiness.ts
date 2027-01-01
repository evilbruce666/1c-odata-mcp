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
import { entitySetOfType, localToday, refOf } from "./settlements-aging.js";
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
/** Сколько запусков с ошибками перечислить: год по десяткам организаций вытеснил бы из ответа сами строки отчёта. */
const MAX_FAILED = 5;
const DATE_BATCH = 20;

export interface CostReadiness {
  /** Расчёт выполняется прямо сейчас. */
  running?: boolean;
  /** Последний запуск за месяц закончился с ошибками. */
  failed?: Array<{ month: string; organization?: string; organizationRef?: string; finishedAt?: string }>;
  /** Сколько таких запусков всего, если перечислены не все (сначала последние месяцы). */
  failedCount?: number;
  /** Документы, изменённые после расчёта или ещё не рассчитанные. */
  pendingDocuments?: number;
  /** В их числе могут быть документы после даты «по»: даты прочитаны не у всех. */
  pendingMayIncludeLater?: boolean;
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
  if ((rows ?? []).length > cap)
    throw new AggregateOverflowError(
      register,
      cap,
      undefined,
      "Это очередь закрытия месяца в 1С, отборы отчёта её не сокращают",
    );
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
      .sort((a, b) => String(b["ПериодРасчета"]).localeCompare(String(a["ПериодРасчета"]))),
  };
}

interface Queue {
  /** Ссылка документа → самый ранний месяц его заданий и вид. */
  documents: Map<string, { month: string; set: string | undefined }>;
  /** Месяцы, которые ждут пересчёта целиком. */
  whole: Set<string>;
  /** Документы месяца «по», о дате которых ничего не известно. */
  undated: Set<string>;
}

/** Очередь пересчёта по месяц даты «по» включительно: незакрытый прошлый месяц меняет себестоимость и следующих. */
async function readQueue(conn: Connection, to: string, orgKey: string | undefined): Promise<Queue> {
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
  const documents: Queue["documents"] = new Map();
  const whole = new Set<string>();
  for (const r of rows) {
    const month = String(r["Месяц"]).slice(0, 7);
    const ref = low(r["Документ"]);
    if (!ref) whole.add(month);
    else if (!documents.has(ref) || documents.get(ref)!.month > month)
      documents.set(ref, { month, set: entitySetOfType(r["Документ_Type"]) });
  }
  // Документы после даты «по» отчёту не мешают. Они возможны, только если «по» — не конец месяца и уже прошло.
  const later = to < monthEnd(to) && to < localToday();
  const undated = new Set(
    later ? [...documents].filter(([, d]) => d.month === to.slice(0, 7)).map(([ref]) => ref) : [],
  );
  return { documents, whole, undated };
}

/**
 * Убрать из очереди документы после даты «по». В задании даты нет, только месяц, поэтому она читается у самих документов.
 * Это уточнение: чего прочитать не удалось, остаётся в счёте и в undated.
 */
async function dropLater(conn: Connection, to: string, queue: Queue): Promise<void> {
  const bySet = new Map<string, string[]>();
  for (const ref of queue.undated) {
    const set = queue.documents.get(ref)?.set;
    if (set) bySet.set(set, [...(bySet.get(set) ?? []), ref]);
  }
  for (const [set, refs] of bySet)
    for (let i = 0; i < refs.length; i += DATE_BATCH) {
      let found: Map<string, ODataEntity>;
      try {
        found = await readByRefs(conn, set, refs.slice(i, i + DATE_BATCH), ["Ref_Key", "Date"]);
      } catch (e) {
        if (callAbortError()) throw e;
        break; // этот вид документов прочитать нельзя
      }
      for (const [key, doc] of found) {
        const ref = key.toLowerCase();
        queue.undated.delete(ref);
        if (String(doc["Date"] ?? "").slice(0, 10) > to) queue.documents.delete(ref);
      }
    }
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
  // Прочитанное запоминается сразу: нехватка времени или сбой на следующем шаге его не отменяют.
  const seen: { runs?: Awaited<ReturnType<typeof lastRuns>>; queue?: Queue; names: Map<string, string> } = {
    names: new Map(),
  };
  let gap: string | undefined;
  try {
    const timedOut = await underTimeLimit(o.budgetMs, async () => {
      seen.runs = await lastRuns(conn, o.from, o.to, o.orgKey);
      seen.queue = await readQueue(conn, o.to, o.orgKey);
      const refs = seen.runs.failed.slice(0, MAX_FAILED).flatMap((r) => refOf(r["Организация_Key"]) ?? []);
      const orgSet = resolveEntity(CATALOGS.organizations, available);
      if (orgSet && refs.length)
        seen.names = await namesOrGap("организации", resolveNames(conn, orgSet, refs));
      await dropLater(conn, o.to, seen.queue);
    });
    if (timedOut) gap = "проверить не успели: 1С отвечает долго";
  } catch (e) {
    if (callAbortError()) throw e;
    gap = `проверить не удалось (${e instanceof Error ? e.message : String(e)})`;
  }
  const { runs, queue } = seen;
  const failed = (runs?.failed ?? []).slice(0, MAX_FAILED).map((r) => {
    const ref = refOf(r["Организация_Key"]);
    const end = String(r["ДатаОкончания"] ?? "");
    return {
      month: String(r["ПериодРасчета"]).slice(0, 7),
      ...(ref ? { organizationRef: ref, organization: seen.names.get(ref) ?? ref } : {}),
      ...(end && !end.startsWith("0001") ? { finishedAt: end } : {}),
    };
  });
  const more = (runs?.failed.length ?? 0) - failed.length;
  const documents = queue?.documents.size ?? 0;
  const pendingFrom = documents ? [...queue!.documents.values()].map((d) => d.month).sort()[0]! : undefined;
  const wholeMonths = [...(queue?.whole ?? [])].sort();
  const field: CostReadiness = {
    ...(runs?.running ? { running: true } : {}),
    ...(failed.length ? { failed } : {}),
    ...(more > 0 ? { failedCount: runs!.failed.length } : {}),
    ...(pendingFrom ? { pendingDocuments: documents, pendingFrom } : {}),
    ...(queue?.undated.size ? { pendingMayIncludeLater: true } : {}),
    ...(wholeMonths.length ? { pendingMonths: wholeMonths } : {}),
  };
  const facts = [
    ...(field.running ? ["расчёт идёт прямо сейчас"] : []),
    ...failed.map(
      (r) =>
        `последний расчёт за ${r.month} прошёл с ошибками${r.organization ? ` (${r.organization})` : ""}`,
    ),
    ...(more > 0 ? [`и ещё ${more} расчётов с ошибками`] : []),
    ...(pendingFrom
      ? [
          `документов ждут пересчёта: ${documents}, начиная с ${pendingFrom}${queue?.undated.size ? ` (у ${queue.undated.size} дата не прочитана: они могут быть и позже ${o.to})` : ""}`,
        ]
      : []),
    ...(wholeMonths.length ? [`целиком ждут пересчёта: ${wholeMonths.join(", ")}`] : []),
  ];
  const notes = [
    ...(facts.length ? [`Себестоимость и маржа могут измениться: ${facts.join("; ")}.`] : []),
    // Очередь прочитана — не хватило только уточнений, о них сказано выше.
    ...(gap && !queue
      ? [`${runs ? "Есть ли документы, ждущие пересчёта" : "Закончен ли расчёт себестоимости"}, ${gap}.`]
      : []),
  ];
  return {
    ...(facts.length ? { field } : {}),
    ...(notes.length ? { note: notes.join(" ") } : {}),
  };
}
