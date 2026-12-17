import type { Connection } from "../context.js";
import { InputError } from "../errors.js";
import type { ODataEntity } from "../types/odata.js";
import { nextDay, num } from "./accounting.js";
import { fetchAllForAggregation } from "./aggregate.js";
import { tradeWithoutAccounting } from "./configuration.js";
import { NotPublishedError, refuseOnUnfPending, requireEntity } from "./publication.js";
import { and, cmp, odataGuid, or } from "./query.js";
import { KEY_ITEM, PURCHASES_REGISTER, PURCHASES_SPEC } from "./sales-report.js";
import { refOf } from "./settlements-aging.js";
import { qty, WAREHOUSE_BATCH } from "./stock.js";
import { normRef } from "./supplier-orders.js";

/**
 * Последняя цена закупки по позициям (УТ 11; схема проверена на копии рабочей УТ 11.5): записи регистра «Закупки»
 * (таблица «…_RecordType»), номенклатура — через ключ аналитики ($expand). Берётся самая поздняя запись, у которой
 * количество и сумма положительны и нет сторно: записи с нулевой суммой (приём на комиссию, безвозмездно) — не цена.
 */

export const PURCHASE_RECORDS = `${PURCHASES_REGISTER}_RecordType`;
/** Позиций в одном запросе к регистру: условие «или» по ключу аналитики, как WAREHOUSE_BATCH у складов. */
export const LAST_PRICE_BATCH = WAREHOUSE_BATCH;
/** Глубина по умолчанию: без нижней границы пришлось бы читать всю историю закупок. */
export const DEFAULT_LOOKBACK_DAYS = 365;

const SELECT = [
  "Period",
  "Recorder",
  "Recorder_Type",
  "LineNumber",
  "ХозяйственнаяОперация",
  `${KEY_ITEM}_Key`,
  `${KEY_ITEM}/Номенклатура_Key`,
  `${KEY_ITEM}/Характеристика_Key`,
  "Партнер_Key",
  "Количество",
  "Сумма",
  "СуммаБезНДС",
  "Сторно",
];

export interface LastPurchase {
  itemRef: string;
  characteristicRef?: string;
  price: number;
  priceExVat: number;
  quantity: number;
  date: string;
  partnerRef?: string;
  documentRef: string;
  documentType: string;
  operation: string;
}

export interface LastPurchasePrices {
  /** По нормализованному Ref_Key позиции (normRef). */
  found: Map<string, LastPurchase>;
  /** Записей, не ставших ценой: сумма или количество не положительны либо сторно. */
  skipped: number;
  rowsScanned: number;
}

const money = (n: number): number => Math.round(n * 100) / 100;

/** Сегодня минус days по локальному календарю. */
export function daysAgo(today: string, days: number): string {
  const [y, m, d] = today.split("-").map(Number) as [number, number, number];
  const date = new Date(y, m - 1, d - days);
  const p = (n: number) => String(n).padStart(2, "0");
  return `${date.getFullYear()}-${p(date.getMonth() + 1)}-${p(date.getDate())}`;
}

/** Период отбора: from по умолчанию — за год до сегодня; to необязателен, before — день после него. */
export function resolvePeriod(
  today: string,
  from: string | undefined,
  to: string | undefined,
): { from: string; to?: string; before?: string } {
  const start = from ?? daysAgo(today, DEFAULT_LOOKBACK_DAYS);
  nextDay(start);
  if (!to) return { from: start };
  const before = nextDay(to);
  if (to < start)
    throw new InputError(
      from
        ? `Начало периода ${start} позже конца ${to}.`
        : `Конец периода ${to} раньше начала по умолчанию ${start} (год назад): задайте from.`,
    );
  return { from: start, to, before };
}

/** Регистр «Закупки» — только Управление торговлей: в Бухгалтерии отказ с адресом замены, иначе — «не опубликован». */
async function requirePurchaseRecords(conn: Connection): Promise<string> {
  await refuseOnUnfPending(conn, PURCHASES_SPEC.label);
  try {
    return await requireEntity(conn, [PURCHASE_RECORDS], PURCHASES_SPEC.label);
  } catch (e) {
    if (e instanceof NotPublishedError && !(await tradeWithoutAccounting(conn)))
      throw new InputError(
        "Последняя цена закупки — по регистру «Закупки» Управления торговлей; в этой базе его нет. В " +
          "Бухгалтерии закупки по документам — read.analytics.get_purchases_breakdown.",
      );
    throw e;
  }
}

/** Подходит ли запись под «цену закупки». */
const isPrice = (r: ODataEntity): boolean =>
  num(r["Количество"]) > 0 && num(r["Сумма"]) > 0 && r["Сторно"] !== true;

const cmpStr = (a: string, b: string): number => (a < b ? -1 : a > b ? 1 : 0);

/**
 * Главнее ли запись a записи b (обе подходящие, одной позиции): позже Period, при равном — больше количество, затем
 * по Recorder и номеру строки (числом: 1С отдаёт Int64 строкой). Порядок полный: результат не зависит от порядка
 * строк в ответе 1С.
 */
function better(a: ODataEntity, b: ODataEntity): boolean {
  const order =
    cmpStr(String(b["Period"] ?? ""), String(a["Period"] ?? "")) ||
    num(b["Количество"]) - num(a["Количество"]) ||
    cmpStr(String(a["Recorder"] ?? "").toLowerCase(), String(b["Recorder"] ?? "").toLowerCase()) ||
    num(a["LineNumber"]) - num(b["LineNumber"]);
  return order < 0;
}

/**
 * Последние закупки по позициям. Позиции — пачками по LAST_PRICE_BATCH, отбор по номенклатуре и периоду на стороне
 * 1С; таблица записей регистра ключа не имеет и читается одним запросом на пачку (fetchAll). Последнюю запись
 * выбирает код: «последняя подходящая» в запросе не выразить.
 */
export async function readLastPurchases(
  conn: Connection,
  items: readonly string[],
  period: { from: string; before?: string | undefined },
): Promise<LastPurchasePrices> {
  const set = await requirePurchaseRecords(conn);
  const wanted = new Set(items.map(normRef));
  const best = new Map<string, ODataEntity>();
  let skipped = 0;
  let rowsScanned = 0;
  for (let i = 0; i < items.length; i += LAST_PRICE_BATCH) {
    const batch = items.slice(i, i + LAST_PRICE_BATCH);
    const filter = and(
      or(...batch.map((ref) => cmp(`${KEY_ITEM}/Номенклатура_Key`, "eq", odataGuid(ref)))),
      cmp("Period", "ge", `datetime'${period.from}T00:00:00'`),
      period.before ? cmp("Period", "lt", `datetime'${period.before}T00:00:00'`) : undefined,
    );
    const { rows } = await fetchAllForAggregation(
      conn,
      set,
      { filter, select: SELECT, expand: [KEY_ITEM], orderby: "Period desc" },
      `${period.from}…${period.before ?? "сегодня"}`,
    );
    rowsScanned += rows.length;
    for (const r of rows) {
      const nav = (r[KEY_ITEM] ?? {}) as ODataEntity;
      const ref = refOf(nav["Номенклатура_Key"]);
      // Отбор уже сделала 1С; чужая позиция в ответе — не наша запись и не «пропущенная».
      if (!ref || !wanted.has(normRef(ref))) continue;
      if (!isPrice(r)) {
        skipped += 1;
        continue;
      }
      const key = normRef(ref);
      const cur = best.get(key);
      if (!cur || better(r, cur)) best.set(key, r);
    }
  }
  const found = new Map<string, LastPurchase>();
  for (const [key, r] of best) {
    const nav = (r[KEY_ITEM] ?? {}) as ODataEntity;
    const quantity = num(r["Количество"]);
    const characteristicRef = refOf(nav["Характеристика_Key"]);
    const partnerRef = refOf(r["Партнер_Key"]);
    found.set(key, {
      itemRef: String(nav["Номенклатура_Key"]),
      ...(characteristicRef ? { characteristicRef } : {}),
      price: money(num(r["Сумма"]) / quantity),
      priceExVat: money(num(r["СуммаБезНДС"]) / quantity),
      quantity: qty(quantity),
      date: String(r["Period"] ?? "").slice(0, 10),
      ...(partnerRef ? { partnerRef } : {}),
      documentRef: String(r["Recorder"] ?? ""),
      documentType: String(r["Recorder_Type"] ?? "").replace(/^StandardODATA\./, ""),
      operation: String(r["ХозяйственнаяОперация"] ?? ""),
    });
  }
  return { found, skipped, rowsScanned };
}
