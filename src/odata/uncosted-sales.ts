import type { Connection } from "../context.js";
import { fetchAllForAggregation } from "./aggregate.js";
import { callAbortError, callResponseLimit, callSignal, withToolCall } from "./call-context.js";
import { nomenclatureSet } from "./inventory.js";
import { and, cmp, or } from "./query.js";
import { readTradeReport, type TradeFilter } from "./sales-report.js";
import { localToday } from "./settlements-aging.js";

/**
 * Продажи без себестоимости в конце периода (УТ, КА, ERP). Себестоимость появляется после расчёта, а до него вся выручка
 * выглядит маржой. Дата документа расчёта этого не показывает: при закрытии месяца он датирован последним днём, хотя
 * продажи продолжаются. Поэтому проверяются сами продажи: с конца периода по дню, пока не встретится рассчитанный день.
 */
export interface UncostedSales {
  /** Первый день непрерывного хвоста без себестоимости. */
  from: string;
  to: string;
  /** Выручка товаров без себестоимости за эти дни. */
  revenueCents: number;
  /** Вся выручка товаров за те же дни. */
  goodsCents: number;
  /** false — до рассчитанного дня не дошли: хвост может начинаться раньше. */
  complete: boolean;
}

/**
 * С какой доли выручки товаров день считается нерассчитанным. Одиночные товары без себестоимости бывают и в рассчитанных
 * днях: на копии УТ 11.5 — до 1,1 %. Порог только включает предупреждение, доля всегда названа в ответе.
 */
const UNCOSTED_SHARE = 0.05;
/** Глубина проверки: месяц и день — обычный срок между расчётами. На каждый день — один запрос. */
export const UNCOSTED_MAX_DAYS = 32;
/** Проверка — дополнение к отчёту: дольше она его не задерживает. */
const UNCOSTED_MAX_MS = 10_000;
/** К этому времени от начала вызова проверка обязана закончиться: клиенты обычно ждут ответ минуту. */
const CALL_MAX_MS = 45_000;

/**
 * Сколько времени есть у проверки: остаток до предела вызова, а при ODATA_TOOL_DEADLINE_MS — до 70 % лимита. Готовый
 * отчёт не должен пропасть из-за проверки (ревью 31.12.2026: на облачной 1С с секундой на запрос отчёт обрывался).
 */
export const uncostedBudget = (spentMs: number, toolDeadlineMs: number): number =>
  Math.min(
    UNCOSTED_MAX_MS,
    CALL_MAX_MS - spentMs,
    toolDeadlineMs > 0 ? toolDeadlineMs * 0.7 - spentMs : Infinity,
  );
/** У услуг и работ нулевая себестоимость нормальна. */
const SERVICE_TYPES = ["Услуга", "Работа"];
const TYPE_FIELD = "ТипНоменклатуры";

const dayBefore = (d: string): string =>
  new Date(Date.parse(`${d}T00:00:00Z`) - 86_400_000).toISOString().slice(0, 10);

/** Услуги и работы справочника — одним запросом: позиций с этим типом намного меньше, чем товаров. */
async function serviceRefs(conn: Connection): Promise<Set<string>> {
  const set = await nomenclatureSet(conn);
  const fields = set ? (await conn.getMetadata()).entities.get(set)?.properties : undefined;
  if (!set || !fields?.some((p) => p.name === TYPE_FIELD))
    throw new Error("не опубликован справочник «Номенклатура» с полем «Тип номенклатуры»");
  const { rows } = await fetchAllForAggregation(
    conn,
    set,
    {
      filter: and(
        cmp("IsFolder", "eq", "false"),
        or(...SERVICE_TYPES.map((t) => cmp(TYPE_FIELD, "eq", `'${t}'`))),
      ),
      select: ["Ref_Key"],
    },
    "услуги",
    5000,
  );
  return new Set(rows.map((r) => String(r["Ref_Key"]).toLowerCase()));
}

/** found — хвост без себестоимости; stopped — почему проверка не дошла до рассчитанного дня или начала периода. */
export interface UncostedCheck {
  found?: UncostedSales | undefined;
  stopped?: "time" | "days";
}

/**
 * Проверка с пределом времени: по его истечении прерывается и идущий запрос, а найденное к этому моменту остаётся. Отмена
 * клиента и лимит вызова прерывают её, как любое чтение.
 */
export async function findUncostedSales(
  conn: Connection,
  period: { from: string; to: string },
  filter: TradeFilter,
  production: boolean,
  budgetMs: number,
): Promise<UncostedCheck> {
  const state: UncostedCheck = {};
  if (budgetMs < 1) return { stopped: "time" };
  await withToolCall(
    { signal: callSignal(), deadlineMs: Math.ceil(budgetMs), maxResponseChars: callResponseLimit() },
    async () => {
      try {
        await walkBack(conn, period, filter, production, state);
      } catch (e) {
        if (!callAbortError()) throw e;
        state.stopped = "time";
      }
    },
  );
  // Прервана не проверка, а сам вызов.
  const aborted = callAbortError();
  if (aborted) throw aborted;
  if (state.found && state.stopped) state.found.complete = false;
  return state;
}

/** По дню с конца периода, пока последний прочитанный день не окажется рассчитанным. Отборы — как у отчёта. */
async function walkBack(
  conn: Connection,
  { from, to }: { from: string; to: string },
  filter: TradeFilter,
  production: boolean,
  state: UncostedCheck,
): Promise<void> {
  const today = localToday();
  const last = to < today ? to : today;
  let services: Set<string> | undefined;
  for (let n = 0, day = last; day >= from; n++, day = dayBefore(day)) {
    if (n >= UNCOSTED_MAX_DAYS) {
      state.stopped = "days";
      return;
    }
    const { rows } = await readTradeReport(
      conn,
      ["item"],
      [{ label: day, from: day, to: day }],
      filter,
      undefined,
      production,
    );
    // Решает товар за день целиком: отборы добавляют в строки склад, менеджера и клиента.
    const items = new Map<string, { revenue: number; cost: number }>();
    for (const r of rows) {
      if (!r.dims.item) continue;
      const t = items.get(r.dims.item) ?? { revenue: 0, cost: 0 };
      t.revenue += r.revenueCents;
      t.cost += r.costCents ?? 0;
      items.set(r.dims.item, t);
    }
    const sold = [...items].filter(([, t]) => t.revenue > 0);
    if (!sold.length) continue;
    services ??= await serviceRefs(conn);
    let goods = 0;
    let missing = 0;
    for (const [ref, t] of sold) {
      if (services.has(ref.toLowerCase())) continue;
      goods += t.revenue;
      if (t.cost === 0) missing += t.revenue;
    }
    if (!goods) continue;
    if (missing < goods * UNCOSTED_SHARE) return;
    state.found = {
      from: day,
      to: last,
      revenueCents: missing + (state.found?.revenueCents ?? 0),
      goodsCents: goods + (state.found?.goodsCents ?? 0),
      complete: true,
    };
  }
}
