import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { AggregateOverflowError, fetchAllForAggregation } from "./aggregate.js";
import { nextDay, num, readByRefs, resolveAccounts, turnoversByAccounts } from "./accounting.js";
import { tradeAccounting } from "./configuration.js";
import { requireEntity } from "./publication.js";
import { entitySetOfType, refOf } from "./settlements-aging.js";
import { SALES_REGISTER, turnoversPath, unfEmployeeUsers } from "./item-sales.js";
import { baseCostFields, costCentsOf, hasProductionCost } from "./trade-cost.js";

/**
 * Разрезы продаж (1.1) — одна модель для Управления торговлей и Бухгалтерии.
 *
 * УТ: регистр «Выручка и себестоимость продаж», обороты со свёрткой на стороне 1С (параметр Dimensions — только
 * нужные измерения): на копии УТ 11.5 за месяц 40–180 строк за 0,3 с вместо 6 тыс. строк за 2,4 с, итог тот же.
 * Бухгалтерия: обороты счетов 90 Хозрасчётного — выручка Кт 90.01, НДС Дт 90.03, себестоимость Дт 90.02; разрезы —
 * субконто (номенклатурная группа, номенклатура) и измерения регистра (подразделение, организация). Покупателя у
 * счёта 90 нет — разрез по контрагенту в Бухгалтерии ведёт get_sales_breakdown (по документам).
 * Период — отдельным запросом на каждую часть: поле периода в оборотах OData 1С выбрать не даёт (проверено).
 */

export type Dim =
  | "item"
  | "itemGroup"
  | "warehouse"
  | "department"
  | "manager"
  | "partner"
  | "organization"
  | "operation"
  | "period";
export const TRADE_DIMS: readonly Dim[] = [
  "item",
  "itemGroup",
  "warehouse",
  "department",
  "manager",
  "partner",
  "organization",
  "operation",
  "period",
];
export const ACCOUNTING_DIMS: readonly Dim[] = ["item", "itemGroup", "department", "organization", "period"];
export type Granularity = "day" | "week" | "month" | "quarter";

/** Строка до свёртки: значения разрезов (ссылки или текст) и суммы в копейках. */
export interface ReportRow {
  dims: Partial<Record<Dim, string>>;
  quantity: number;
  revenueCents: number;
  /** undefined — нельзя посчитать в этом разрезе (Бухгалтерия: НДС или себестоимость ведутся без нужного субконто). */
  revenueExVatCents?: number | undefined;
  costCents?: number | undefined;
  costExVatCents?: number | undefined;
  /** Скидки (УТ): ручная и автоматическая; undefined — не ведутся в регистре. */
  discountCents?: number | undefined;
}

export interface Bucket {
  label: string;
  from: string;
  to: string;
}

const MAX_BUCKETS = 62;
const pad = (n: number) => String(n).padStart(2, "0");
const ymd = (d: Date) => `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
const parse = (s: string) => new Date(`${s}T00:00:00Z`);

/** Части периода: день, неделя (с понедельника), месяц, квартал; первая и последняя обрезаны по from/to. */
export function buckets(
  from: string,
  to: string,
  g: Granularity | undefined,
  tooMany = "возьмите шаг крупнее (неделя, месяц или квартал) или сократите интервал",
): Bucket[] {
  nextDay(from);
  nextDay(to);
  if (from > to) throw new InputError(`Начало периода ${from} позже конца ${to}.`);
  if (!g) return [{ label: `${from}..${to}`, from, to }];
  const out: Bucket[] = [];
  let cur = parse(from);
  const end = parse(to);
  while (cur <= end) {
    const start = new Date(cur);
    let next: Date;
    let label: string;
    if (g === "day") {
      next = new Date(start);
      next.setUTCDate(next.getUTCDate() + 1);
      label = ymd(start);
    } else if (g === "week") {
      const monday = new Date(start);
      monday.setUTCDate(monday.getUTCDate() - ((monday.getUTCDay() + 6) % 7));
      next = new Date(monday);
      next.setUTCDate(next.getUTCDate() + 7);
      label = `${ymd(monday)} (неделя)`;
    } else if (g === "month") {
      next = new Date(Date.UTC(start.getUTCFullYear(), start.getUTCMonth() + 1, 1));
      label = `${start.getUTCFullYear()}-${pad(start.getUTCMonth() + 1)}`;
    } else {
      const q = Math.floor(start.getUTCMonth() / 3);
      next = new Date(Date.UTC(start.getUTCFullYear(), q * 3 + 3, 1));
      label = `${start.getUTCFullYear()}-Q${q + 1}`;
    }
    const last = new Date(next);
    last.setUTCDate(last.getUTCDate() - 1);
    out.push({ label, from: ymd(start), to: ymd(last > end ? end : last) });
    if (out.length > MAX_BUCKETS)
      throw new InputError(`Слишком много частей периода (больше ${MAX_BUCKETS}): ${tooMany}.`);
    cur = next;
  }
  return out;
}

/** Даты, сдвинутые на год назад (29 февраля → 28). */
export function minusYear(d: string, end = false): string {
  const [y, m, day] = d.split("-").map(Number) as [number, number, number];
  const leap = (x: number) => (x % 4 === 0 && x % 100 !== 0) || x % 400 === 0;
  // Конец периода 28.02 в году после високосного — конец февраля и год назад (29.02), иначе 29.02 выпадал (ревью 1.1).
  const dd =
    m === 2 && day === 29 && !leap(y - 1) ? 28 : end && m === 2 && day === 28 && leap(y - 1) ? 29 : day;
  return `${y - 1}-${pad(m)}-${pad(dd)}`;
}

/**
 * Прошлый период для сравнения. Целые месяцы (с 1-го по последнее число) — столько же месяцев назад: октябрь →
 * сентябрь, IV квартал → III (живая проверка: «31 день назад» давал 31 августа — 30 сентября и сравнивал октябрь с
 * одним днём августа). Иначе — столько же дней прямо перед периодом.
 */
/** Часть короче своей единицы (неделя не с понедельника по воскресенье, месяц не целиком) — обрезана краем периода. */
export function partialBucket(b: Bucket, g: Granularity): boolean {
  if (g === "day") return false;
  const f = parse(b.from);
  const t = parse(b.to);
  let start: Date;
  let next: Date;
  if (g === "week") {
    start = new Date(f);
    start.setUTCDate(start.getUTCDate() - ((start.getUTCDay() + 6) % 7));
    next = new Date(start);
    next.setUTCDate(next.getUTCDate() + 7);
  } else if (g === "month") {
    start = new Date(Date.UTC(f.getUTCFullYear(), f.getUTCMonth(), 1));
    next = new Date(Date.UTC(f.getUTCFullYear(), f.getUTCMonth() + 1, 1));
  } else {
    const q = Math.floor(f.getUTCMonth() / 3);
    start = new Date(Date.UTC(f.getUTCFullYear(), q * 3, 1));
    next = new Date(Date.UTC(f.getUTCFullYear(), q * 3 + 3, 1));
  }
  return f.getTime() !== start.getTime() || t.getTime() !== next.getTime() - 86_400_000;
}

/** Дней в части. */
export const bucketDays = (b: Bucket) =>
  Math.round((parse(b.to).getTime() - parse(b.from).getTime()) / 86_400_000) + 1;

export function previousPeriod(from: string, to: string): { from: string; to: string } {
  const f = parse(from);
  const t = parse(to);
  const endOfMonth = (d: Date) =>
    new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0)).getUTCDate() === d.getUTCDate();
  if (f.getUTCDate() === 1 && endOfMonth(t)) {
    const months = (t.getUTCFullYear() - f.getUTCFullYear()) * 12 + t.getUTCMonth() - f.getUTCMonth() + 1;
    const pf = new Date(Date.UTC(f.getUTCFullYear(), f.getUTCMonth() - months, 1));
    const pt = new Date(Date.UTC(f.getUTCFullYear(), f.getUTCMonth(), 0));
    return { from: ymd(pf), to: ymd(pt) };
  }
  // Начало месяца по число того же месяца (текущий месяц «по сегодня») — те же числа прошлого месяца: 1–22 ноября
  // против 1–22 октября, а не 22 последних дня октября (ревью 1.1). Число за концом прошлого месяца — его конец.
  if (
    f.getUTCDate() === 1 &&
    f.getUTCFullYear() === t.getUTCFullYear() &&
    f.getUTCMonth() === t.getUTCMonth()
  ) {
    const pf = new Date(Date.UTC(f.getUTCFullYear(), f.getUTCMonth() - 1, 1));
    const last = new Date(Date.UTC(f.getUTCFullYear(), f.getUTCMonth(), 0)).getUTCDate();
    const pt = new Date(Date.UTC(f.getUTCFullYear(), f.getUTCMonth() - 1, Math.min(t.getUTCDate(), last)));
    return { from: ymd(pf), to: ymd(pt) };
  }
  const days = Math.round((t.getTime() - f.getTime()) / 86_400_000) + 1;
  const pt = new Date(f);
  pt.setUTCDate(pt.getUTCDate() - 1);
  const pf = new Date(pt);
  pf.setUTCDate(pf.getUTCDate() - days + 1);
  return { from: ymd(pf), to: ymd(pt) };
}

export async function isPurchasesReport(conn: Connection): Promise<boolean> {
  return (await tradeAccounting(conn)) && (await conn.available()).has("AccumulationRegister_Закупки");
}

export async function isTradeReport(conn: Connection): Promise<boolean> {
  return (await tradeAccounting(conn)) && (await conn.available()).has(SALES_REGISTER);
}

// ─── Управление торговлей ───

export const KEY_ITEM = "АналитикаУчетаНоменклатуры";
const KEY_PARTNER = "АналитикаУчетаПоПартнерам";

/** Регистр оборотов УТ для разрезов: продажи или закупки (1.1). */
export interface TradeRegisterSpec {
  set: string;
  label: string;
  /** Партнёр и организация: через ключ аналитики по партнёрам (продажи) или прямыми измерениями (закупки). */
  partner: "key" | "direct";
  quantity: string;
  amount: string;
  amountExVat: string;
  /** Себестоимость — из регистра продаж (все части — trade-cost.ts); у закупок её нет. */
  cost?: true;
  discount?: readonly string[];
  /** Возвраты, которые регистр хранит с плюсом: amount — вычитать ли и суммы, а не только количество. */
  returns?: ReadonlyMap<string, { amount: boolean }>;
}

export const SALES_SPEC: TradeRegisterSpec = {
  set: SALES_REGISTER,
  label: "Регистр накопления «Выручка и себестоимость продаж»",
  partner: "key",
  quantity: "КоличествоTurnover",
  amount: "СуммаВыручкиTurnover",
  amountExVat: "СуммаВыручкиБезНДСTurnover",
  cost: true,
  // Скидки (ручная и автоматическая) — в той же валюте, что выручка: на копии УТ за октябрь ручная 1,17 млн.
  discount: ["СуммаРучнойСкидкиTurnover", "СуммаАвтоматическойСкидкиTurnover"],
};

export const PURCHASES_REGISTER = "AccumulationRegister_Закупки";
/**
 * Возвраты в «Закупках» записаны положительными (живые УТ 11.5 и КА 2.6): без вычитания отчёт их прибавлял. У приёма на
 * комиссию суммы в регистре нет, а у возврата комитенту есть — вычитать её не из чего, меняется только количество.
 */
export const PURCHASE_RETURNS: ReadonlyMap<string, { amount: boolean }> = new Map([
  ["ВозвратТоваровПоставщику", { amount: true }],
  ["ВозвратТоваровКомитенту", { amount: false }],
]);
export const PURCHASES_SPEC: TradeRegisterSpec = {
  returns: PURCHASE_RETURNS,
  set: PURCHASES_REGISTER,
  label: "Регистр накопления «Закупки»",
  partner: "direct",
  quantity: "КоличествоTurnover",
  amount: "СуммаTurnover",
  amountExVat: "СуммаБезНДСTurnover",
  discount: ["СуммаСкидкиTurnover"],
};

export interface TradeFilter {
  warehouses?: readonly string[] | undefined;
  departments?: readonly string[] | undefined;
  managers?: readonly string[] | undefined;
  partners?: readonly string[] | undefined;
  excludeWarehouses?: readonly string[] | undefined;
  excludeDepartments?: readonly string[] | undefined;
  excludeManagers?: readonly string[] | undefined;
  excludePartners?: readonly string[] | undefined;
  orgKey?: string | undefined;
  /** Товары выбранных папок (Ref_Key, как в справочнике); строка без товара под отбор не подходит. */
  items?: ReadonlySet<string> | undefined;
}

type RowDims = Partial<Record<Dim, string>>;

/**
 * Отборы строк: общие для УТ, Розницы и Бухгалтерии. dims — какие разрезы нужны отборам сверх заказанных. Строка без
 * значения (продажа без клиента) под включающий отбор не подходит, а при исключении остаётся: исключают названное.
 */
function rowFilter(filter: TradeFilter): { dims: Dim[]; pick: (v: RowDims) => "keep" | "excluded" | "drop" } {
  const lower = (xs?: readonly string[]) =>
    xs?.length ? new Set(xs.map((x) => x.replace(/[{}]/g, "").toLowerCase())) : undefined;
  const rules = (
    [
      ["warehouse", filter.warehouses, filter.excludeWarehouses],
      ["department", filter.departments, filter.excludeDepartments],
      ["manager", filter.managers, filter.excludeManagers],
      ["partner", filter.partners, filter.excludePartners],
      ["organization", filter.orgKey ? [filter.orgKey] : undefined, undefined],
    ] as const
  )
    .map(([dim, only, except]) => ({ dim, only: lower(only), except: lower(except) }))
    .filter((r) => r.only || r.except);
  const { items } = filter;
  return {
    dims: [...rules.map((r) => r.dim), ...(items ? (["item"] as const) : [])],
    pick: (v) => {
      if (items && !(v.item && items.has(v.item))) return "drop";
      const value = (d: Dim) => v[d]?.toLowerCase();
      if (rules.some(({ dim, only }) => only && !only.has(value(dim) ?? ""))) return "drop";
      return rules.some(({ dim, except }) => except?.has(value(dim) ?? "")) ? "excluded" : "keep";
    },
  };
}

export async function readTradeReport(
  conn: Connection,
  dims: readonly Dim[],
  parts: readonly Bucket[],
  filter: TradeFilter,
  spec: TradeRegisterSpec = SALES_SPEC,
  /** Есть ли в базе труд и накладные, если это уже выяснено прошлым чтением: без повторного вопроса к 1С. */
  production?: boolean,
): Promise<{ rows: ReportRow[]; excluded: ReportRow[]; scanned: number; production: boolean }> {
  const register = await requireEntity(conn, [spec.set], spec.label);
  const need = new Set(dims);
  const where = rowFilter(filter);
  // Разрезы, которых в отчёте нет: их добавляют отборы, и строк из 1С становится больше.
  const added = where.dims.filter((d) => !need.has(d) && !(d === "item" && need.has("itemGroup")));
  for (const d of added) need.add(d);
  const registerDims = new Set<string>();
  const select: string[] = [];
  const expand = new Set<string>();
  if (need.has("item") || need.has("itemGroup")) {
    registerDims.add(KEY_ITEM);
    select.push(`${KEY_ITEM}_Key`, `${KEY_ITEM}/Номенклатура_Key`);
    expand.add(KEY_ITEM);
  }
  if (spec.partner === "key" && (need.has("partner") || need.has("organization"))) {
    registerDims.add(KEY_PARTNER);
    select.push(`${KEY_PARTNER}_Key`, `${KEY_PARTNER}/Партнер_Key`, `${KEY_PARTNER}/Организация_Key`);
    expand.add(KEY_PARTNER);
  }
  if (spec.partner === "direct" && need.has("partner")) {
    registerDims.add("Партнер");
    select.push("Партнер_Key");
  }
  if (spec.partner === "direct" && need.has("organization")) {
    registerDims.add("Организация");
    select.push("Организация_Key");
  }
  if (need.has("warehouse")) {
    registerDims.add("Склад");
    select.push("Склад", "Склад_Type");
  }
  if (need.has("department")) {
    registerDims.add("Подразделение");
    select.push("Подразделение_Key");
  }
  if (need.has("manager")) {
    registerDims.add("Менеджер");
    select.push("Менеджер_Key");
  }
  if (need.has("operation") || spec.returns) {
    registerDims.add("ХозяйственнаяОперация");
    select.push("ХозяйственнаяОперация");
  }
  const resources = [
    spec.quantity,
    spec.amount,
    spec.amountExVat,
    ...(spec.cost ? [...baseCostFields("withVat", "Turnover"), ...baseCostFields("exVat", "Turnover")] : []),
    ...(spec.discount ?? []),
  ];
  const days = parts.flatMap((b) => [b.from, b.to]).sort();
  const whole =
    production ??
    (!!spec.cost &&
      !!days.length &&
      (await hasProductionCost(
        conn,
        register,
        turnoversPath(register, days[0]!, days.at(-1)!, undefined, ["ХозяйственнаяОперация"]),
        ["withVat", "exVat"],
        "Turnover",
      )));
  const sum = (r: ODataEntity, fs: readonly string[] | undefined) =>
    fs ? Math.round(fs.reduce((t, f) => t + num(r[f]), 0) * 100) : undefined;
  const rows: ReportRow[] = [];
  const excluded: ReportRow[] = [];
  let scanned = 0;
  for (const b of parts) {
    const params = [
      `StartPeriod=datetime'${b.from}T00:00:00'`,
      `EndPeriod=datetime'${b.to}T23:59:59'`,
      // Свёртка на стороне 1С — только по нужным измерениям.
      `Dimensions='${[...registerDims].join(",")}'`,
    ];
    // Переполнение: строк — сочетаний значений разрезов за часть — больше потолка. Отборы отчёта (склады, менеджеры…)
    // применяются после чтения и не помогают — подсказка своя, а не общая «добавьте фильтр» (ревью 1.1).
    const { rows: raw } = await fetchAllForAggregation(
      conn,
      `${register}/Turnovers(${params.join(",")})`,
      {
        ...(whole ? {} : { select: [...select, ...resources] }),
        ...(expand.size ? { expand: [...expand] } : {}),
      },
      `${b.from}…${b.to}`,
    ).catch((e: unknown) => {
      if (e instanceof AggregateOverflowError)
        throw new AggregateOverflowError(
          e.entitySet,
          e.cap,
          e.period,
          "Строк — сочетаний значений разрезов за часть периода: возьмите шаг period мельче или период короче, уберите самый дробный разрез (товар, клиент) или замените его группой (itemGroup); отборы отчёта число строк из 1С не уменьшают" +
            (added.length
              ? `, а отборы и исключения по ${added.join(", ")} добавили эти разрезы и число строк увеличили`
              : ""),
        );
      throw e;
    });
    scanned += raw.length;
    for (const r of raw) {
      const item = (r[KEY_ITEM] ?? {}) as ODataEntity;
      const key = (r[KEY_PARTNER] ?? {}) as ODataEntity;
      const partnerRef = spec.partner === "key" ? refOf(key["Партнер_Key"]) : refOf(r["Партнер_Key"]);
      const orgRef = spec.partner === "key" ? refOf(key["Организация_Key"]) : refOf(r["Организация_Key"]);
      const warehouse = r["Склад_Type"] === "StandardODATA.Catalog_Склады" ? refOf(r["Склад"]) : undefined;
      const v: Partial<Record<Dim, string>> = {
        ...(need.has("item") || need.has("itemGroup") ? { item: refOf(item["Номенклатура_Key"]) } : {}),
        ...(need.has("warehouse") ? { warehouse } : {}),
        ...(need.has("department") ? { department: refOf(r["Подразделение_Key"]) } : {}),
        ...(need.has("manager") ? { manager: refOf(r["Менеджер_Key"]) } : {}),
        ...(need.has("partner") ? { partner: partnerRef } : {}),
        ...(need.has("organization") ? { organization: orgRef } : {}),
        ...(need.has("operation")
          ? { operation: String(r["ХозяйственнаяОперация"] ?? "") || undefined }
          : {}),
        ...(need.has("period") ? { period: b.label } : {}),
      };
      const picked = where.pick(v);
      if (picked === "drop") continue;
      const back = spec.returns?.get(String(r["ХозяйственнаяОперация"] ?? ""));
      const amountSign = !back ? 1 : back.amount ? -1 : 0;
      // «+ 0» убирает минус ноль из ответа.
      const signed = (cents: number | undefined) =>
        cents === undefined ? undefined : cents * amountSign + 0;
      (picked === "excluded" ? excluded : rows).push({
        dims: v,
        quantity: num(r[spec.quantity]) * (back ? -1 : 1) + 0,
        revenueCents: signed(Math.round(num(r[spec.amount]) * 100))!,
        revenueExVatCents: signed(Math.round(num(r[spec.amountExVat]) * 100))!,
        costCents: spec.cost && signed(costCentsOf(r, "withVat", "Turnover")),
        costExVatCents: spec.cost && signed(costCentsOf(r, "exVat", "Turnover")),
        discountCents: signed(sum(r, spec.discount)),
      });
    }
  }
  return { rows, excluded, scanned, production: whole };
}

// ─── Бухгалтерия ───

const TYPE_ITEM_GROUP = "StandardODATA.Catalog_НоменклатурныеГруппы";
const TYPE_ITEM = "StandardODATA.Catalog_Номенклатура";

/** Субконто строки оборотов заданного типа. */
function subconto(r: ODataEntity, type: string): string | undefined {
  for (const i of [1, 2, 3]) if (r[`ExtDimension${i}_Type`] === type) return refOf(r[`ExtDimension${i}`]);
  return undefined;
}

export interface AccountingFilter {
  orgKey?: string | undefined;
  departments?: readonly string[] | undefined;
  excludeDepartments?: readonly string[] | undefined;
}

/**
 * Выручка, НДС и себестоимость по счетам 90 в разрезе. Если у счёта НДС (90.03) или себестоимости (90.02) нет
 * нужного субконто (номенклатура обычно только у 90.01.1), его сумма не делится по разрезу — тогда метрика
 * не считается (undefined), а не кладётся целиком в «без разреза».
 */
export async function readAccountingReport(
  conn: Connection,
  dims: readonly Dim[],
  parts: readonly Bucket[],
  filter: AccountingFilter,
): Promise<{
  rows: ReportRow[];
  excluded: ReportRow[];
  scanned: number;
  missing: Array<"vat" | "cost">;
  /** Части с выручкой без единого оборота Дт 90.02 — обычно месяц ещё не закрыт: маржа там равна выручке. */
  uncosted: Bucket[];
}> {
  const [revenue, vat, cost] = await Promise.all([
    resolveAccounts(conn, ["90.01"]),
    resolveAccounts(conn, ["90.03"]),
    resolveAccounts(conn, ["90.02"]),
  ]);
  if (!revenue.length)
    throw new InputError("Счёт 90.01 не найден в плане счетов: продажи по нему не посчитать.");
  const kind = new Map<string, "revenue" | "vat" | "cost">([
    ...revenue.map((a) => [a.key, "revenue"] as const),
    ...vat.map((a) => [a.key, "vat"] as const),
    ...cost.map((a) => [a.key, "cost"] as const),
  ]);
  // Организацию отбирает сам запрос.
  const where = rowFilter({ departments: filter.departments, excludeDepartments: filter.excludeDepartments });
  const missing = new Set<"vat" | "cost">();
  const rows: ReportRow[] = [];
  const excluded: ReportRow[] = [];
  const uncosted: Bucket[] = [];
  let scanned = 0;
  for (const b of parts) {
    const { rows: raw } = await turnoversByAccounts(conn, [...kind.keys()], b.from, b.to, filter.orgKey);
    scanned += raw.length;
    const before = rows.length;
    for (const r of raw) {
      const k = kind.get(String(r["Account_Key"]));
      if (!k) continue;
      const department = refOf(r["Подразделение_Key"]);
      const picked = where.pick({ department });
      if (picked === "drop") continue;
      const target = picked === "excluded" ? excluded : rows;
      const item = subconto(r, TYPE_ITEM);
      const group = subconto(r, TYPE_ITEM_GROUP);
      // Метрика без нужного субконто не делится по разрезу. Исключённые строки идут одним итогом: их это не касается.
      const split = k !== "revenue" && picked === "keep";
      if (split && dims.includes("item") && !item && num(r["СуммаTurnoverDr"]) !== 0)
        missing.add(k as "vat" | "cost");
      if (split && dims.includes("itemGroup") && !group && num(r["СуммаTurnoverDr"]) !== 0)
        missing.add(k as "vat" | "cost");
      const v: Partial<Record<Dim, string>> = {
        ...(dims.includes("item") ? { item } : {}),
        ...(dims.includes("itemGroup") ? { itemGroup: group } : {}),
        ...(dims.includes("department") ? { department } : {}),
        ...(dims.includes("organization") ? { organization: refOf(r["Организация_Key"]) } : {}),
        ...(dims.includes("period") ? { period: b.label } : {}),
      };
      const cents = (f: string) => Math.round(num(r[f]) * 100);
      if (k === "revenue")
        target.push({
          dims: v,
          // Только Кт 90.01: возвраты текущего года 1С проводит сторно (отрицательным Кт), а Дт 90.01 — это и
          // реформация баланса в конце года (Дт 90.01 Кт 90.09): вычитание обнулило бы выручку декабря.
          quantity: num(r["КоличествоTurnoverCr"]),
          revenueCents: cents("СуммаTurnoverCr"),
          revenueExVatCents: cents("СуммаTurnoverCr"),
          costCents: 0,
          costExVatCents: 0,
        });
      else if (k === "vat")
        // НДС — Дт 90.03 (Кт — реформация).
        target.push({
          dims: v,
          quantity: 0,
          revenueCents: 0,
          revenueExVatCents: -cents("СуммаTurnoverDr"),
          costCents: 0,
          costExVatCents: 0,
        });
      else {
        // Себестоимость — Дт 90.02 (Кт — реформация).
        const c = cents("СуммаTurnoverDr");
        target.push({
          dims: v,
          quantity: 0,
          revenueCents: 0,
          revenueExVatCents: 0,
          costCents: c,
          costExVatCents: c,
        });
      }
    }
    // Ревью 1.1: в незакрытом месяце 90.02 пуст, и маржа выходила равной выручке (100 %) без слова об этом.
    // Только сигнал в note — цифры не прячем: нулевая себестоимость бывает и законной.
    const part = rows.slice(before);
    if (part.some((r) => r.revenueCents > 0) && !part.some((r) => (r.costCents ?? 0) !== 0)) uncosted.push(b);
  }
  if (missing.has("vat") || missing.has("cost"))
    for (const r of rows) {
      if (missing.has("vat")) r.revenueExVatCents = undefined;
      if (missing.has("cost")) {
        r.costCents = undefined;
        r.costExVatCents = undefined;
      }
    }
  return { rows, excluded, scanned, missing: [...missing], uncosted };
}

// ─── Свёртка ───

export interface Aggregated {
  key: string;
  dims: Partial<Record<Dim, string>>;
  quantity: number;
  revenueCents: number;
  revenueExVatCents?: number | undefined;
  costCents?: number | undefined;
  costExVatCents?: number | undefined;
  discountCents?: number | undefined;
}

/** Свёртка по выбранным разрезам; itemOf — отображение товара в разрез «группа» (для itemGroup). */
export function aggregate(
  rows: readonly ReportRow[],
  dims: readonly Dim[],
  itemGroupOf?: (item: string | undefined) => string | undefined,
): Aggregated[] {
  const out = new Map<string, Aggregated>();
  const add = (a: number | undefined, b: number | undefined) =>
    a === undefined || b === undefined ? undefined : a + b;
  for (const r of rows) {
    const v: Partial<Record<Dim, string>> = {};
    for (const d of dims) {
      const val =
        d === "itemGroup" && itemGroupOf ? (r.dims.itemGroup ?? itemGroupOf(r.dims.item)) : r.dims[d];
      if (val !== undefined) v[d] = val;
    }
    const key = dims.map((d) => v[d] ?? "").join("|");
    const cur = out.get(key);
    if (!cur)
      out.set(key, {
        key,
        dims: v,
        quantity: r.quantity,
        revenueCents: r.revenueCents,
        revenueExVatCents: r.revenueExVatCents,
        costCents: r.costCents,
        costExVatCents: r.costExVatCents,
        discountCents: r.discountCents,
      });
    else {
      cur.quantity += r.quantity;
      cur.revenueCents += r.revenueCents;
      cur.revenueExVatCents = add(cur.revenueExVatCents, r.revenueExVatCents);
      cur.costCents = add(cur.costCents, r.costCents);
      cur.costExVatCents = add(cur.costExVatCents, r.costExVatCents);
      cur.discountCents = add(cur.discountCents, r.discountCents);
    }
  }
  return [...out.values()].filter(
    (a) => Math.abs(a.quantity) > 0.0001 || a.revenueCents !== 0 || (a.costCents ?? 0) !== 0,
  );
}

// ─── Розница 3.0 и УНФ ───

/**
 * Разрезы продаж и закупок в Рознице и УНФ: регистры «Продажи» и «Закупки», свёртка на стороне 1С (Dimensions).
 * Продажи: склад, подразделение — структурные единицы; менеджер — ответственный сотрудник (переводится в пользователя
 * 1С по физлицу, как в get_sales_register); покупатель — контрагент; выручка без НДС — Сумма − СуммаНДС; скидка —
 * СуммаБезСкидки − Сумма. Вида операции в оборотах нет — разрез operation одной строкой. Закупки: поставщика и склада в
 * регистре нет — поставщик берётся из шапки документа (измерение «Документ»), склада нет.
 */
export const UNF_SALES_DIMS: readonly Dim[] = TRADE_DIMS;
export const UNF_PURCHASE_DIMS: readonly Dim[] = ["item", "itemGroup", "partner", "organization", "period"];

export async function readUnfReport(
  conn: Connection,
  dims: readonly Dim[],
  parts: readonly Bucket[],
  filter: TradeFilter,
  kind: "sales" | "purchases",
): Promise<{ rows: ReportRow[]; excluded: ReportRow[]; scanned: number }> {
  const sales = kind === "sales";
  const register = await requireEntity(
    conn,
    [sales ? "AccumulationRegister_Продажи" : PURCHASES_REGISTER],
    sales ? "Регистр накопления «Продажи»" : "Регистр накопления «Закупки»",
  );
  const need = new Set(dims);
  const where = rowFilter(filter);
  for (const d of where.dims) need.add(d);
  const map: Array<[Dim, string, string]> = [
    ["item", "Номенклатура", "Номенклатура_Key"],
    ["itemGroup", "Номенклатура", "Номенклатура_Key"],
    ["organization", "Организация", "Организация_Key"],
    ...(sales
      ? ([
          ["warehouse", "Склад", "Склад_Key"],
          ["department", "Подразделение", "Подразделение_Key"],
          ["manager", "Ответственный", "Ответственный_Key"],
          ["partner", "Контрагент", "Контрагент_Key"],
        ] as Array<[Dim, string, string]>)
      : ([["partner", "Документ", "Документ"]] as Array<[Dim, string, string]>)),
  ];
  const registerDims = new Set<string>();
  const select = new Set<string>();
  for (const [d, dim, field] of map)
    if (need.has(d)) {
      registerDims.add(dim);
      select.add(field);
      if (field === "Документ") select.add("Документ_Type");
    }
  const resources = sales
    ? [
        "КоличествоTurnover",
        "СуммаTurnover",
        "СуммаНДСTurnover",
        "СебестоимостьTurnover",
        "СуммаБезСкидкиTurnover",
      ]
    : ["КоличествоTurnover", "СуммаTurnover", "СуммаНДСTurnover"];
  const raw: Array<{ r: ODataEntity; b: Bucket }> = [];
  for (const b of parts) {
    const params = [
      `StartPeriod=datetime'${b.from}T00:00:00'`,
      `EndPeriod=datetime'${b.to}T23:59:59'`,
      // Без разрезов — свёртка до организации: без Dimensions обороты приходят по всем измерениям.
      `Dimensions='${[...(registerDims.size ? registerDims : ["Организация"])].join(",")}'`,
    ];
    const { rows } = await fetchAllForAggregation(
      conn,
      `${register}/Turnovers(${params.join(",")})`,
      { select: [...select, ...resources] },
      `${b.from}…${b.to}`,
    );
    for (const r of rows) raw.push({ r, b });
  }
  // Менеджер: сотрудник → пользователь 1С; поставщик закупки — контрагент из шапки документа.
  const staff =
    sales && need.has("manager")
      ? await unfEmployeeUsers(
          conn,
          raw.flatMap(({ r }) => refOf(r["Ответственный_Key"]) ?? []),
        )
      : undefined;
  const supplierOf = new Map<string, string>();
  if (!sales && need.has("partner")) {
    const byType = new Map<string, Set<string>>();
    for (const { r } of raw) {
      const ref = refOf(r["Документ"]);
      const set = entitySetOfType(r["Документ_Type"]);
      if (ref && set) byType.set(set, (byType.get(set) ?? new Set()).add(ref));
    }
    const available = await conn.available();
    for (const [set, refs] of byType) {
      if (!available.has(set)) continue;
      for (const [ref, doc] of await readByRefs(conn, set, refs, ["Ref_Key", "Контрагент_Key"]))
        if (refOf(doc["Контрагент_Key"])) supplierOf.set(ref.toLowerCase(), refOf(doc["Контрагент_Key"])!);
    }
  }
  const rows: ReportRow[] = [];
  const excluded: ReportRow[] = [];
  for (const { r, b } of raw) {
    const employee = refOf(r["Ответственный_Key"]);
    const manager = employee ? (staff?.users.get(employee.toLowerCase()) ?? employee) : undefined;
    const partner = sales
      ? refOf(r["Контрагент_Key"])
      : supplierOf.get(String(refOf(r["Документ"]) ?? "").toLowerCase());
    const v: Partial<Record<Dim, string>> = {
      ...(need.has("item") || need.has("itemGroup") ? { item: refOf(r["Номенклатура_Key"]) } : {}),
      ...(need.has("warehouse") ? { warehouse: refOf(r["Склад_Key"]) } : {}),
      ...(need.has("department") ? { department: refOf(r["Подразделение_Key"]) } : {}),
      ...(need.has("manager") ? { manager } : {}),
      ...(need.has("partner") ? { partner } : {}),
      ...(need.has("organization") ? { organization: refOf(r["Организация_Key"]) } : {}),
      ...(need.has("operation") ? { operation: sales ? "Продажи" : "Закупки" } : {}),
      ...(need.has("period") ? { period: b.label } : {}),
    };
    const picked = where.pick(v);
    if (picked === "drop") continue;
    const amount = num(r["СуммаTurnover"]);
    (picked === "excluded" ? excluded : rows).push({
      dims: v,
      quantity: num(r["КоличествоTurnover"]),
      revenueCents: Math.round(amount * 100),
      revenueExVatCents: Math.round((amount - num(r["СуммаНДСTurnover"])) * 100),
      ...(sales
        ? {
            costCents: Math.round(num(r["СебестоимостьTurnover"]) * 100),
            // Ревью Розницы 1.1: СебестоимостьБезНДС заполнена не во всех строках — метрики без НДС нет.
            costExVatCents: undefined,
            discountCents: Math.round((num(r["СуммаБезСкидкиTurnover"]) - amount) * 100),
          }
        : {}),
    });
  }
  return { rows, excluded, scanned: raw.length };
}
