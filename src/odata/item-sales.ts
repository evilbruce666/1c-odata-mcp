import { unfRetail } from "./configuration.js";
import type { Connection } from "../context.js";
import { CATALOGS, resolveEntity } from "../config/mapping.js";
import { InputError } from "../errors.js";
import type { ODataEntity } from "../types/odata.js";
import { AggregateOverflowError, fetchAllForAggregation } from "./aggregate.js";
import { pageCached } from "./cache.js";
import { callPageStart } from "./call-context.js";
import { nextDay, num, readByRefs } from "./accounting.js";
import { requireEntity } from "./publication.js";
import { and, buildQuery, cmp, odataGuid, odataString, or } from "./query.js";
import { entitySetOfType, localToday, refOf } from "./settlements-aging.js";
import { allCostFields, baseCostFields, costCentsOf, hasProductionCost, pickFields } from "./trade-cost.js";
import { WAREHOUSE_BATCH, qty } from "./stock.js";

/**
 * Продажи по номенклатуре по регистру «Выручка и себестоимость продаж» (УТ 11, КА 2, ERP 2; проверено на УТ 11.5). Номенклатура в нём — через
 * ключ аналитики, и $expand даёт её тем же запросом: выгружать справочник ключей (сотни тысяч строк) не нужно.
 * Возвраты и сторно приходят отрицательным количеством, поэтому нетто — простая сумма.
 */

export const SALES_REGISTER = "AccumulationRegister_ВыручкаИСебестоимостьПродаж";
const SALES_LABEL = "Регистр накопления «Выручка и себестоимость продаж»";
const KEY_NAV = "АналитикаУчетаНоменклатуры";
/** Ключ аналитики по партнёрам: покупатель строки (контрагент). Раскрывается тем же запросом, когда он нужен. */
const PARTNER_NAV = "АналитикаУчетаПоПартнерам";
const PARTNER_SELECT = [`${PARTNER_NAV}_Key`, `${PARTNER_NAV}/Контрагент`, `${PARTNER_NAV}/Контрагент_Type`];
export const RETAIL_REPORTS = ["Document_ОтчетОРозничныхПродажах"] as const;

/**
 * Обороты за [from, to] включительно. EndPeriod в 1С включает границу (проверено: документ ровно в 00:00:00 попадает в
 * период, который этим моментом кончается), поэтому конец — to 23:59:59, а не начало следующего дня: иначе документ
 * в полночь попал бы в оба соседних периода. Секунда — шаг времени 1С, конец дня не теряется.
 */
export function turnoversPath(
  register: string,
  from: string,
  to: string,
  condition?: string,
  dimensions?: readonly string[],
): string {
  const params = [
    `StartPeriod=datetime'${from}T00:00:00'`,
    `EndPeriod=datetime'${to}T23:59:59'`,
    ...(condition ? [`Condition='${condition.replace(/'/g, "''")}'`] : []),
    ...(dimensions?.length ? [`Dimensions='${dimensions.join(",")}'`] : []),
  ];
  return `${register}/Turnovers(${params.join(",")})`;
}

/** Проверка периода: даты существуют, начало не позже конца. */
export function checkPeriod(from: string, to: string): void {
  nextDay(from);
  nextDay(to);
  if (from > to) throw new InputError(`Начало периода ${from} позже конца ${to}.`);
}

const SELECT = [
  `${KEY_NAV}_Key`,
  `${KEY_NAV}/Номенклатура_Key`,
  `${KEY_NAV}/Характеристика_Key`,
  "Склад",
  "Склад_Type",
  "ХозяйственнаяОперация",
  "КоличествоTurnover",
  "СуммаВыручкиTurnover",
  "СуммаВыручкиБезНДСTurnover",
];

/** Строки оборотов; при складах — пачками, отбор на стороне 1С. Пачки не пересекаются, строки не задваиваются. */
export function readItemSales(conn: Connection, args: ItemSalesRead): Promise<ODataEntity[]> {
  const warehouses = [...new Set((args.warehouses ?? []).map((w) => w.toLowerCase()))].sort();
  const key = [
    args.from,
    args.to,
    args.warehouseSet ?? "",
    args.withBuyer ? "buyer" : "",
    args.withManager ? "manager" : "",
    args.withDepartment ? "department" : "",
    warehouses.join(","),
  ];
  // Следующие страницы списка берут строки первой, а не читают регистр заново.
  return pageCached(conn, `item-sales:${key.join(":")}`, callPageStart() === 0, () =>
    readItemSalesFresh(conn, args),
  );
}

interface ItemSalesRead {
  from: string;
  to: string;
  warehouses?: readonly string[] | undefined;
  warehouseSet?: string | undefined;
  /** Покупатель строки: ещё одно измерение — без нужды строк больше (на УТ 11.5 за 45 дней +0,4 с, итоги те же). */
  withBuyer?: boolean;
  /** Менеджер строки (измерение регистра): только когда нужен отбор или итоги по менеджерам. */
  withManager?: boolean;
  /** Подразделение строки (измерение регистра) — так же. */
  withDepartment?: boolean;
  /** Есть ли в базе труд и накладные, если это уже видно по прошлому чтению (productionIn): без вопроса к 1С. */
  production?: boolean;
}

/** Строки прочитаны с трудом и накладными — значит, они в базе есть. */
export const productionIn = (rows: readonly ODataEntity[]): boolean =>
  rows.some((r) => allCostFields(["withVat", "exVat"], "Turnover").some((f) => f in r && !BASE_COST.has(f)));
const BASE_COST = new Set([...baseCostFields("withVat", "Turnover"), ...baseCostFields("exVat", "Turnover")]);

/**
 * Розница 3.0 и УНФ: продажи — регистр «Продажи» (отчёты о розничных продажах после закрытия смены, расходные
 * накладные, возвраты приходной накладной, корректировки закрытия месяца; сами чеки движений не дают — живая rtl,
 * 17.12.2026). Сумма — с НДС, без НДС — минус СуммаНДС; себестоимость с НДС и без. Строки приводятся к виду строк
 * регистра УТ: ключ аналитики — номенклатура и характеристика, склад — структурная единица, менеджер — ответственный
 * сотрудник, покупатель — контрагент. Вида операции в оборотах нет (реквизит, не измерение), а измерение «Документ»
 * умножает строки (на rtl в 9 раз) — операция у всех строк одна, розница узнаётся по типу склада.
 */
export const UNF_SALES_REGISTER = "AccumulationRegister_Продажи";
export const UNF_SALES_OPERATION = "Продажи";
const UNF_WAREHOUSES = "Catalog_СтруктурныеЕдиницы";

async function readUnfSales(
  conn: Connection,
  { from, to, warehouses, withBuyer = false, withManager = false, withDepartment = false }: ItemSalesRead,
): Promise<ODataEntity[]> {
  const register = await requireEntity(conn, [UNF_SALES_REGISTER], "Регистр накопления «Продажи»");
  const read = async (condition?: string) =>
    (
      await fetchAllForAggregation(
        conn,
        // Свёртка в 1С (ревью Розницы 1.2): без Dimensions обороты идут по всем измерениям, на rtl за полгода 3960
        // строк против 484 при том же итоге, и на сети магазинов упёрлись бы в предел строк.
        turnoversPath(register, from, to, condition, [
          "Номенклатура",
          "Характеристика",
          "Склад",
          ...(withBuyer ? ["Контрагент"] : []),
          ...(withManager ? ["Ответственный"] : []),
          ...(withDepartment ? ["Подразделение"] : []),
        ]),
        {
          select: [
            "Номенклатура_Key",
            "Характеристика_Key",
            "Склад_Key",
            "КоличествоTurnover",
            "СуммаTurnover",
            "СуммаНДСTurnover",
            "СебестоимостьTurnover",
            ...(withBuyer ? ["Контрагент_Key"] : []),
            ...(withManager ? ["Ответственный_Key"] : []),
            ...(withDepartment ? ["Подразделение_Key"] : []),
          ],
        },
        `${from}…${to}`,
      )
    ).rows;
  const unique = [...new Set((warehouses ?? []).map((w) => w.toLowerCase()))];
  const rows: ODataEntity[] = [];
  if (!unique.length) rows.push(...(await read()));
  for (let i = 0; i < unique.length; i += WAREHOUSE_BATCH) {
    const batch = unique.slice(i, i + WAREHOUSE_BATCH);
    rows.push(...(await read(or(...batch.map((w) => cmp("Склад_Key", "eq", odataGuid(w)))))));
  }
  return rows.map((r) => ({
    [KEY_NAV]: { Номенклатура_Key: r["Номенклатура_Key"], Характеристика_Key: r["Характеристика_Key"] },
    Склад: r["Склад_Key"],
    Склад_Type: `StandardODATA.${UNF_WAREHOUSES}`,
    ХозяйственнаяОперация: UNF_SALES_OPERATION,
    КоличествоTurnover: r["КоличествоTurnover"],
    СуммаВыручкиTurnover: r["СуммаTurnover"],
    СуммаВыручкиБезНДСTurnover: num(r["СуммаTurnover"]) - num(r["СуммаНДСTurnover"]),
    СтоимостьTurnover: r["СебестоимостьTurnover"],
    ...(withManager ? { Менеджер_Key: r["Ответственный_Key"] } : {}),
    ...(withDepartment ? { Подразделение_Key: r["Подразделение_Key"] } : {}),
    ...(withBuyer
      ? {
          [PARTNER_NAV]: {
            Контрагент: r["Контрагент_Key"],
            Контрагент_Type: "StandardODATA.Catalog_Контрагенты",
          },
        }
      : {}),
  }));
}

/** Чтение мимо кэша страниц: он держит всего несколько выборок, и дни проверки вытеснили бы из него сам отчёт. */
export async function readItemSalesFresh(
  conn: Connection,
  {
    from,
    to,
    warehouses,
    warehouseSet,
    withBuyer = false,
    withManager = false,
    withDepartment = false,
    production,
  }: ItemSalesRead,
): Promise<ODataEntity[]> {
  if (await unfRetail(conn))
    return readUnfSales(conn, { from, to, warehouses, withBuyer, withManager, withDepartment });
  const register = await requireEntity(conn, [SALES_REGISTER], SALES_LABEL);
  const whole =
    production ??
    (await hasProductionCost(
      conn,
      register,
      turnoversPath(register, from, to, undefined, ["ХозяйственнаяОперация"]),
      ["withVat", "exVat"],
      "Turnover",
    ));
  const extra = [
    ...(withBuyer ? PARTNER_SELECT : []),
    ...(withManager ? ["Менеджер_Key"] : []),
    ...(withDepartment ? ["Подразделение_Key"] : []),
  ];
  // Поля связанных объектов приходят внутри них: «Ключ/Поле» → «Ключ».
  const kept = [
    ...new Set(
      [...SELECT, ...extra, ...allCostFields(["withVat", "exVat"], "Turnover")].map((f) => f.split("/")[0]!),
    ),
  ];
  const read = async (condition?: string) => {
    const { rows } = await fetchAllForAggregation(
      conn,
      turnoversPath(register, from, to, condition),
      {
        ...(whole
          ? {}
          : {
              select: [
                ...SELECT,
                // Себестоимость (1.1) — ресурсы: строк не прибавляют. Валюта та же, что у выручки (управленческая).
                ...baseCostFields("withVat", "Turnover"),
                ...baseCostFields("exVat", "Turnover"),
                ...extra,
              ],
            }),
        expand: withBuyer ? [KEY_NAV, PARTNER_NAV] : [KEY_NAV],
      },
      `${from}…${to}`,
    );
    return whole ? pickFields(rows, kept) : rows;
  };
  if (!warehouses?.length) return read();
  // Склад в регистре составной: сравнение только через cast, иначе 1С отвечает «несовместимые типы».
  const type = (warehouseSet ?? "Catalog_Склады").replace(/'/g, "");
  const unique = [...new Set(warehouses.map((w) => w.toLowerCase()))];
  const rows: ODataEntity[] = [];
  for (let i = 0; i < unique.length; i += WAREHOUSE_BATCH) {
    const batch = unique.slice(i, i + WAREHOUSE_BATCH);
    rows.push(
      ...(await read(or(...batch.map((w) => cmp("Склад", "eq", `cast(${odataGuid(w)}, '${type}')`))))),
    );
  }
  return rows;
}

/** Строка продаж до свёртки: одна операция, один склад. */
export interface SalesRow {
  itemRef?: string;
  characteristicRef?: string;
  warehouseRef?: string;
  operation: string;
  /** Покупатель (контрагент или организация) и его справочник; есть, только если читали с withBuyer. */
  buyerRef?: string;
  buyerSet?: string;
  /** Менеджер (пользователь 1С); есть, только если читали с withManager. */
  managerRef?: string;
  /** Подразделение; есть, только если читали с withDepartment. */
  departmentRef?: string;
  quantity: number;
  /**
   * Выручка с НДС и без НДС в копейках, в валюте управленческого учёта. Сверено на УТ 11.5: розница за месяц вместе с
   * комиссионным товаром совпала с суммой отчётов о розничных продажах до рубля.
   */
  revenueCents: number;
  revenueExVatCents: number;
  /** Себестоимость с НДС и без НДС в копейках (материалы, доп. расходы, труд, накладные), нетто: возвраты уменьшают. */
  costCents: number;
  costExVatCents: number;
}

/** Склад строки — только если это склад из справочника складов; «Неопределено» и прочие типы — без склада. */
export function toSalesRows(rows: readonly ODataEntity[], warehouseSets: readonly string[]): SalesRow[] {
  return rows.map((r) => {
    const key = (r[KEY_NAV] ?? {}) as ODataEntity;
    const itemRef = refOf(key["Номенклатура_Key"]);
    const characteristicRef = refOf(key["Характеристика_Key"]);
    const set = entitySetOfType(r["Склад_Type"]);
    const warehouseRef = set && warehouseSets.includes(set) ? refOf(r["Склад"]) : undefined;
    const partner = r[PARTNER_NAV] as ODataEntity | undefined;
    const buyerRef = partner ? refOf(partner["Контрагент"]) : undefined;
    const buyerSet = partner ? entitySetOfType(partner["Контрагент_Type"]) : undefined;
    const managerRef = refOf(r["Менеджер_Key"]);
    const departmentRef = refOf(r["Подразделение_Key"]);
    return {
      ...(managerRef ? { managerRef } : {}),
      ...(departmentRef ? { departmentRef } : {}),
      ...(buyerRef ? { buyerRef } : {}),
      ...(buyerRef && buyerSet ? { buyerSet } : {}),
      ...(itemRef ? { itemRef } : {}),
      ...(characteristicRef ? { characteristicRef } : {}),
      ...(warehouseRef ? { warehouseRef } : {}),
      operation: String(r["ХозяйственнаяОперация"] ?? ""),
      quantity: num(r["КоличествоTurnover"]),
      revenueCents: Math.round(num(r["СуммаВыручкиTurnover"]) * 100),
      revenueExVatCents: Math.round(num(r["СуммаВыручкиБезНДСTurnover"]) * 100),
      costCents: costCentsOf(r, "withVat", "Turnover"),
      costExVatCents: costCentsOf(r, "exVat", "Turnover"),
    };
  });
}

export interface SalesLine {
  itemRef?: string;
  characteristicRef?: string;
  warehouseRef?: string;
  /** Нетто: продано минус возвращено. */
  quantity: number;
  sold: number;
  returns: number;
  /** Выручка с НДС и без НДС, нетто (возвраты и сторно уменьшают). */
  revenue: number;
  revenueExVat: number;
  cost: number;
  costExVat: number;
}

/** Свёртка по номенклатуре, характеристике и, при byWarehouse, складу. Нулевое нетто без движений не показывается. */
export function aggregateSales(rows: readonly SalesRow[], byWarehouse: boolean): SalesLine[] {
  const lines = new Map<string, SalesLine>();
  for (const r of rows) {
    const warehouseRef = byWarehouse ? r.warehouseRef : undefined;
    const key = `${r.itemRef ?? ""}|${r.characteristicRef ?? ""}|${warehouseRef ?? ""}`;
    const line = lines.get(key) ?? {
      ...(r.itemRef ? { itemRef: r.itemRef } : {}),
      ...(r.characteristicRef ? { characteristicRef: r.characteristicRef } : {}),
      ...(warehouseRef ? { warehouseRef } : {}),
      quantity: 0,
      sold: 0,
      returns: 0,
      revenue: 0,
      revenueExVat: 0,
      cost: 0,
      costExVat: 0,
    };
    if (r.quantity >= 0) line.sold += r.quantity;
    else line.returns -= r.quantity;
    // Копейки — целые: float-сумма тысяч строк дала бы дрейф.
    line.revenue += r.revenueCents;
    line.revenueExVat += r.revenueExVatCents;
    line.cost += r.costCents;
    line.costExVat += r.costExVatCents;
    lines.set(key, line);
  }
  return [...lines.values()]
    .map((l) => ({
      ...l,
      sold: qty(l.sold),
      returns: qty(l.returns),
      quantity: qty(l.sold - l.returns),
      revenue: l.revenue / 100,
      revenueExVat: l.revenueExVat / 100,
      cost: l.cost / 100,
      costExVat: l.costExVat / 100,
    }))
    .filter((l) => l.sold !== 0 || l.returns !== 0 || l.revenue !== 0);
}

/** Окно поиска последних отчётов назад от конца периода: за неделю отчётов немного даже у большой сети. */
const REPORTS_WINDOW_DAYS = 7;
/** Страница чтения окна: две колонки, 5000 строк — около 0,5 МБ. */
const REPORTS_PAGE = 5000;
/** Не больше стольких отдельных запросов для складов, у которых в последней неделе отчёта нет. */
export const LAGGING_LOOKUPS = 20;

/** YYYY-MM-DD минус n дней, без часовых поясов. */
function minusDays(ymd: string, n: number): string {
  const d = new Date(`${ymd}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() - n);
  return d.toISOString().slice(0, 10);
}

export interface RetailReports {
  /** Последний проведённый отчёт в периоде по складу. */
  last: Map<string, string>;
  /** Склады, по которым дату узнать не успели (превышен LAGGING_LOOKUPS или лимит строк). */
  unknown: string[];
}

/**
 * Дата последнего проведённого отчёта о розничных продажах в периоде по складам из scope. Розница попадает в регистр
 * продаж только отчётом после закрытия смены: продажи позже этой даты по складу ещё не видны. Сначала читается
 * последняя неделя периода всеми складами сразу, затем по одному запросу на отставший склад (не больше
 * LAGGING_LOOKUPS): весь период за год у большой сети — сотни тысяч отчётов, и чтение целиком упиралось в лимит
 * строк, роняя весь вызов. undefined — отчёты не опубликованы или в них нет склада и даты.
 */
export async function lastRetailReports(
  conn: Connection,
  from: string,
  to: string,
  scope: ReadonlySet<string>,
): Promise<RetailReports | undefined> {
  const set = resolveEntity(RETAIL_REPORTS, await conn.available());
  if (!set) return undefined;
  const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
  // Склад отчёта: УТ — Склад_Key, Розница и УНФ — СтруктурнаяЕдиница_Key.
  const whField = ["Склад_Key", "СтруктурнаяЕдиница_Key"].find((f) => props.has(f));
  if (!whField || !props.has("Date") || !props.has("Posted")) return undefined;
  const last = new Map<string, string>();
  const note = (r: ODataEntity) => {
    const wh = refOf(r[whField]);
    const date = typeof r["Date"] === "string" ? r["Date"].slice(0, 10) : undefined;
    if (wh && date && scope.has(wh) && (last.get(wh) ?? "") < date) last.set(wh, date);
  };
  // Окно кончается не позже сегодня: у периода в будущем последняя неделя пуста, и все склады уходили в поиск по одному.
  const end = [to, localToday()].sort()[0]!;
  if (end < from) return { last, unknown: [] };
  const windowStart = [from, minusDays(end, REPORTS_WINDOW_DAYS - 1)].sort()[1]!;
  // Сводка не должна ронять сами продажи: переполнение — даты неизвестны, а не отказ всего вызова.
  const window = await fetchAllForAggregation(
    conn,
    set,
    {
      filter: and(
        cmp("Posted", "eq", "true"),
        cmp("Date", "ge", `datetime'${windowStart}T00:00:00'`),
        cmp("Date", "le", `datetime'${end}T23:59:59'`),
      ),
      select: ["Ref_Key", whField, "Date"],
    },
    `${windowStart}…${end}`,
    REPORTS_PAGE,
  ).catch((e: unknown) => {
    if (e instanceof AggregateOverflowError) return undefined;
    throw e;
  });
  if (!window) return { last, unknown: [...scope].sort() };
  window.rows.forEach(note);
  const lagging = [...scope].filter((w) => !last.has(w)).sort();
  if (windowStart > from) {
    for (const wh of lagging.slice(0, LAGGING_LOOKUPS)) {
      const page = await conn.client.getCollection(
        `${set}${buildQuery({
          filter: and(
            cmp("Posted", "eq", "true"),
            cmp(whField, "eq", odataGuid(wh)),
            cmp("Date", "ge", `datetime'${from}T00:00:00'`),
            cmp("Date", "le", `datetime'${to}T23:59:59'`),
          ),
          select: ["Ref_Key", whField, "Date"],
          orderby: "Date desc",
          top: 1,
        })}`,
      );
      (page.value ?? []).forEach(note);
    }
  }
  const unknown = windowStart > from ? lagging.slice(LAGGING_LOOKUPS) : [];
  return { last, unknown };
}

export interface OwnBuyers {
  /** Ref_Key контрагентов, совпавших по ИНН с организациями базы. */
  refs: Set<string>;
  counterparties: { ref: string; name: string; inn: string }[];
  organizations: number;
  organizationsWithoutInn: number;
}

/**
 * Свои организации как покупатели: в УТ продажа своей организации — обычная РеализацияКлиенту контрагенту, отдельной
 * операции и предопределённого партнёра нет (проверено на УТ 11.5: 11 таких контрагентов, 2314 реализаций с 2025 года).
 * Узнаются по ИНН контрагента, совпавшему с ИНН организации. Организация без ИНН так не узнаётся — её число в ответе.
 */
export async function ownBuyers(conn: Connection): Promise<OwnBuyers> {
  // Без справочников своих не узнать: отказ, а не «флаг включён, итог прежний» (ревью).
  const orgSet = await requireEntity(conn, CATALOGS.organizations, "Справочник «Организации»");
  const cpSet = await requireEntity(conn, CATALOGS.counterparties, "Справочник «Контрагенты»");
  const { rows: orgs } = await fetchAllForAggregation(
    conn,
    orgSet,
    { select: ["Ref_Key", "ИНН"] },
    "организации",
  );
  const inns = [...new Set(orgs.map((o) => String(o["ИНН"] ?? "").trim()).filter(Boolean))];
  const counterparties: OwnBuyers["counterparties"] = [];
  for (let i = 0; i < inns.length; i += INN_BATCH) {
    const { rows } = await fetchAllForAggregation(
      conn,
      cpSet,
      {
        filter: or(...inns.slice(i, i + INN_BATCH).map((inn) => cmp("ИНН", "eq", odataString(inn)))),
        select: ["Ref_Key", "Description", "ИНН"],
      },
      "контрагенты — свои организации",
    );
    for (const r of rows)
      counterparties.push({
        ref: String(r["Ref_Key"]),
        name: String(r["Description"] ?? ""),
        inn: String(r["ИНН"] ?? ""),
      });
  }
  return {
    refs: new Set(counterparties.map((c) => c.ref.toLowerCase())),
    counterparties: counterparties.sort((a, b) => a.name.localeCompare(b.name) || a.ref.localeCompare(b.ref)),
    organizations: orgs.length,
    organizationsWithoutInn: orgs.filter((o) => !String(o["ИНН"] ?? "").trim()).length,
  };
}

/** ИНН в одном $filter: длинное «или» упирается в лимит вложенности условий 1С. */
const INN_BATCH = 10;

/** Строка продаж своей организации: покупатель — контрагент из ownBuyers или сама организация. */
export const isOwnBuyer = (row: SalesRow, own: OwnBuyers, orgSet: string | undefined): boolean =>
  !!row.buyerRef && (own.refs.has(row.buyerRef.toLowerCase()) || (!!orgSet && row.buyerSet === orgSet));

/** Маржа по копейкам: себестоимость и валовая прибыль с НДС и без (выручка минус себестоимость), рубли. */
export function marginOf(c: {
  revenueCents: number;
  revenueExVatCents: number;
  costCents: number;
  costExVatCents: number;
}): { cost: number; costExVat: number; margin: number; marginExVat: number } {
  return {
    cost: c.costCents / 100,
    costExVat: c.costExVatCents / 100,
    margin: (c.revenueCents - c.costCents) / 100,
    marginExVat: (c.revenueExVatCents - c.costExVatCents) / 100,
  };
}

/**
 * Розница и УНФ: менеджер продажи — сотрудник (Ответственный_Key), а инструменты принимают и показывают пользователей
 * 1С (list_users). Сотрудник → пользователь через физическое лицо (у сотрудника Физлицо_Key, у пользователя
 * ФизическоеЛицо_Key). Без пары — сотрудник остаётся, с названием из справочника сотрудников.
 */
export async function unfEmployeeUsers(
  conn: Connection,
  employees: Iterable<string>,
): Promise<{ users: Map<string, string>; names: Map<string, string> }> {
  const refs = [...new Set([...employees].filter(Boolean).map((e) => e.toLowerCase()))];
  const available = await conn.available();
  if (!refs.length || !available.has("Catalog_Сотрудники")) return { users: new Map(), names: new Map() };
  const staff = await readByRefs(conn, "Catalog_Сотрудники", refs, ["Ref_Key", "Description", "Физлицо_Key"]);
  const names = new Map([...staff].map(([ref, r]) => [ref.toLowerCase(), String(r["Description"] ?? ref)]));
  const persons = new Map<string, string>();
  for (const [ref, r] of staff) {
    const person = refOf(r["Физлицо_Key"]);
    if (person) persons.set(person.toLowerCase(), ref.toLowerCase());
  }
  const users = new Map<string, string>();
  if (persons.size && available.has("Catalog_Пользователи")) {
    const { rows } = await fetchAllForAggregation(
      conn,
      "Catalog_Пользователи",
      { select: ["Ref_Key", "ФизическоеЛицо_Key"] },
      "пользователи",
    );
    for (const u of rows) {
      const employee = persons.get(String(u["ФизическоеЛицо_Key"] ?? "").toLowerCase());
      if (employee && !users.has(employee)) users.set(employee, String(u["Ref_Key"]).toLowerCase());
    }
  }
  return { users, names };
}

/**
 * Розница и УНФ: пользователь 1С (list_users) → сотрудники того же физлица — для отборов по ответственному документа,
 * где стоит сотрудник. Ссылка, которая сама сотрудник, остаётся. Пусто — у пользователя нет сотрудника.
 */
export async function unfUserEmployees(conn: Connection, ref: string): Promise<string[]> {
  const available = await conn.available();
  if (!available.has("Catalog_Сотрудники")) return [];
  if ((await readByRefs(conn, "Catalog_Сотрудники", [ref], ["Ref_Key"])).size) return [ref];
  if (!available.has("Catalog_Пользователи")) return [];
  const user = [
    ...(await readByRefs(conn, "Catalog_Пользователи", [ref], ["Ref_Key", "ФизическоеЛицо_Key"])).values(),
  ][0];
  const person = user ? refOf(user["ФизическоеЛицо_Key"]) : undefined;
  if (!person) return [];
  const { rows } = await fetchAllForAggregation(
    conn,
    "Catalog_Сотрудники",
    { select: ["Ref_Key"], filter: cmp("Физлицо_Key", "eq", odataGuid(person)) },
    "сотрудники пользователя",
  );
  return rows.map((r) => String(r["Ref_Key"]));
}
