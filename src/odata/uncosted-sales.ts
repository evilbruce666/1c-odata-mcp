import type { Connection } from "../context.js";
import { fetchAllForAggregation } from "./aggregate.js";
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
/** Дольше проверка отчёт не задерживает. */
const UNCOSTED_MAX_MS = 20_000;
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

/** Хвост периода без себестоимости; undefined — последний день с продажами товаров рассчитан. Отборы — как у отчёта. */
export async function findUncostedSales(
  conn: Connection,
  from: string,
  to: string,
  filter: TradeFilter,
  production: boolean,
): Promise<UncostedSales | undefined> {
  const started = Date.now();
  const today = localToday();
  let found: UncostedSales | undefined;
  let services: Set<string> | undefined;
  let day = to < today ? to : today;
  for (let n = 0; day >= from; n++, day = dayBefore(day)) {
    if (n >= UNCOSTED_MAX_DAYS || Date.now() - started > UNCOSTED_MAX_MS)
      return found && { ...found, complete: false };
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
    if (missing < goods * UNCOSTED_SHARE) return found;
    found = {
      from: day,
      to,
      revenueCents: missing + (found?.revenueCents ?? 0),
      goodsCents: goods + (found?.goodsCents ?? 0),
      complete: true,
    };
  }
  return found;
}
