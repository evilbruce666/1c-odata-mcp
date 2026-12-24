import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { fetchAllForAggregation } from "./aggregate.js";
import { pageCached } from "./cache.js";
import { callPageStart } from "./call-context.js";
import { num } from "./accounting.js";
import { tradeAccounting } from "./configuration.js";
import type { StockLine } from "./inventory.js";
import { localToday } from "./settlements-aging.js";
import { balancePath } from "./stock.js";

/**
 * Остатки с суммами в Управлении торговлей (1.1): регистр накопления «Себестоимость товаров». В УТ нет Хозрасчётного,
 * а «Товары на складах» хранит только количество; стоимость запаса — здесь, по ключу аналитики учёта номенклатуры
 * (товар, место хранения). Сумма — в валюте регламентированного учёта, со всеми частями себестоимости (costParts). Проверено на копии УТ 11.5
 * (21.11.2026): $expand ключа аналитики отдаёт товар и склад за один проход; количество сходится с «Товарами на
 * складах» с точностью до товаров вне складов (в пути, у комиссионера).
 */
export const COST_REGISTER = "AccumulationRegister_СебестоимостьТоваров";
/**
 * Из чего складывается себестоимость в УТ, КА и ERP: материалы, доп. расходы, труд и накладные — отдельные ресурсы
 * регистров. Живая КА 2.6 (24.12.2026): у изделия 1 200 материалов, 3 250 труда и 1 500 аренды цеха в «Стоимости»
 * только материалы. У торговых баз труд и накладные нулевые.
 */
const COST_PARTS = {
  withVat: [
    "Стоимость",
    "ДопРасходы",
    "Трудозатраты",
    "ПостатейныеПостоянныеСНДС",
    "ПостатейныеПеременныеСНДС",
  ],
  exVat: [
    "СтоимостьБезНДС",
    "ДопРасходыБезНДС",
    "Трудозатраты",
    "ПостатейныеПостоянныеБезНДС",
    "ПостатейныеПеременныеБезНДС",
  ],
  regulated: [
    "СтоимостьРегл",
    "ДопРасходыРегл",
    "ТрудозатратыРегл",
    "ПостатейныеПостоянныеРегл",
    "ПостатейныеПеременныеРегл",
  ],
} as const;

/** Себестоимость строки оборотов в копейках: все части; которых в строке нет, те нулевые. */
export const costCentsOf = (r: ODataEntity, kind: keyof typeof COST_PARTS, suffix: string): number =>
  Math.round(COST_PARTS[kind].reduce((t, f) => t + num(r[f + suffix]), 0) * 100);

/** Все части себестоимости: поля регистра с суффиксом виртуальной таблицы. */
export const allCostFields = (kinds: readonly (keyof typeof COST_PARTS)[], suffix: string): string[] => [
  ...new Set(kinds.flatMap((k) => COST_PARTS[k].map((f) => f + suffix))),
];

/** Из строк, прочитанных без $select, — только нужные поля: строки живут в кэше страниц. */
export const pickFields = (rows: readonly ODataEntity[], fields: readonly string[]): ODataEntity[] =>
  rows.map((r) => Object.fromEntries(fields.filter((f) => f in r).map((f) => [f, r[f]])) as ODataEntity);

/** Материалы и доп. расходы — есть у любой базы, остальное — только у производства. */
export const baseCostFields = (kind: keyof typeof COST_PARTS, suffix: string): string[] =>
  COST_PARTS[kind].slice(0, 2).map((f) => f + suffix);

/**
 * Есть ли в этих данных труд и накладные: один свёрнутый запрос probe. Нет — отчёт читает прежние поля. Есть — читает
 * строки целиком, без $select: перечень всех полей удлинил бы адрес за 2048 знаков, предел IIS по умолчанию (ревью
 * 24.12). Не ответил или ответил пусто — считаем, что есть: лишние поля дешевле заниженной себестоимости.
 */
export async function hasProductionCost(
  conn: Connection,
  register: string,
  probe: string,
  kinds: readonly (keyof typeof COST_PARTS)[],
  suffix: string,
): Promise<boolean> {
  const known = (await conn.getMetadata()).entities.get(`${register}_RecordType`)?.properties;
  // В старых релизах каких-то полей в регистре может не быть.
  const extra = [...new Set(kinds.flatMap((k) => COST_PARTS[k].slice(2)))]
    .filter((f) => !known?.length || known.some((p) => p.name === f))
    .map((f) => f + suffix);
  if (!extra.length) return false;
  const rows = await conn.client
    .getCollection<ODataEntity>(`${probe}?$format=json&$select=${encodeURIComponent(extra.join(","))}`)
    .then((r) => r.value ?? [])
    .catch(() => []);
  return !rows.length || rows.some((r) => extra.some((f) => num(r[f]) !== 0));
}

const KEY = "АналитикаУчетаНоменклатуры";
const KEYS_CATALOG = "Catalog_КлючиАналитикиУчетаНоменклатуры";
const COST_CALC = "Document_РасчетСебестоимостиТоваров";
const WAREHOUSE_TYPE = "StandardODATA.Catalog_Склады";
const EMPTY = "00000000-0000-0000-0000-000000000000";

/** УТ без Хозрасчётного, где опубликованы регистр себестоимости и ключи аналитики. */
export async function tradeCostAvailable(conn: Connection): Promise<boolean> {
  if (!(await tradeAccounting(conn))) return false;
  const available = await conn.available();
  return available.has(COST_REGISTER) && available.has(KEYS_CATALOG);
}

const refOrUndefined = (v: unknown): string | undefined =>
  typeof v === "string" && v && v !== EMPTY ? v : undefined;

/**
 * Остатки себестоимости, свёрнутые по товару (и складу при byWarehouse). Место хранения не склад (партнёр, подразделение)
 * при разбивке по складам — строка без склада.
 */
export async function readTradeCost(
  conn: Connection,
  args: { orgKey?: string | undefined; asOf?: string | undefined; byWarehouse: boolean },
): Promise<{ rows: number; lines: StockLine[]; lastCalc?: string }> {
  const rows = await pageCached(
    conn,
    `cost-balance:${args.asOf ?? ""}:${args.orgKey ?? ""}`,
    callPageStart() === 0,
    async () => {
      const condition = args.orgKey ? `Организация_Key eq guid'${args.orgKey}'` : undefined;
      // «ДопРасходыРегл» коннектор раньше не читал: в релизе без него остаток считается по материалам, а не отказом 1С.
      const known = (await conn.getMetadata()).entities.get(`${COST_REGISTER}_RecordType`)?.properties;
      const base = baseCostFields("regulated", "Balance").filter(
        (f) => !known?.length || known.some((p) => `${p.name}Balance` === f),
      );
      const whole = await hasProductionCost(
        conn,
        COST_REGISTER,
        balancePath(COST_REGISTER, args.asOf, condition, ["РазделУчета"]),
        ["regulated"],
        "Balance",
      );
      const { rows: read } = await fetchAllForAggregation(
        conn,
        balancePath(COST_REGISTER, args.asOf, condition),
        {
          ...(whole
            ? {}
            : {
                select: [
                  "КоличествоBalance",
                  ...base,
                  `${KEY}/Номенклатура_Key`,
                  `${KEY}/МестоХранения`,
                  `${KEY}/МестоХранения_Type`,
                ],
              }),
          expand: [KEY],
        },
        `себестоимость на ${args.asOf ?? "сейчас"}`,
      );
      return whole
        ? pickFields(read, ["КоличествоBalance", KEY, ...allCostFields(["regulated"], "Balance")])
        : read;
    },
  );
  const lines = new Map<string, StockLine>();
  for (const r of rows) {
    const key = (r[KEY] ?? {}) as ODataEntity;
    const itemRef = refOrUndefined(key["Номенклатура_Key"]);
    const warehouseRef =
      args.byWarehouse && key["МестоХранения_Type"] === WAREHOUSE_TYPE
        ? refOrUndefined(key["МестоХранения"])
        : undefined;
    const k = `${itemRef ?? ""}|${warehouseRef ?? ""}`;
    const line = lines.get(k) ?? {
      ...(itemRef ? { itemRef } : {}),
      ...(warehouseRef ? { warehouseRef, warehouseSet: "Catalog_Склады" } : {}),
      quantity: 0,
      cents: 0,
    };
    line.quantity += num(r["КоличествоBalance"]);
    line.cents += costCentsOf(r, "regulated", "Balance");
    lines.set(k, line);
  }
  const lastCalc = await lastCostCalculation(conn, args.asOf);
  return {
    rows: rows.length,
    lines: [...lines.values()].filter((l) => Math.abs(l.quantity) > 0.0001 || l.cents !== 0),
    ...(lastCalc ? { lastCalc } : {}),
  };
}

/** Дата последнего проведённого расчёта себестоимости не позже даты остатков — для заметки о точности сумм. */
export async function lastCostCalculation(
  conn: Connection,
  asOf: string | undefined,
): Promise<string | undefined> {
  if (!(await conn.available()).has(COST_CALC)) return undefined;
  // Без asOf — не позже сегодняшнего дня: документ расчёта датируется концом месяца и может стоять впереди.
  const day = asOf ?? new Date().toISOString().slice(0, 10);
  const until = ` and Date le datetime'${day}T23:59:59'`;
  const r = await conn.client
    .getCollection<ODataEntity>(
      `${COST_CALC}?$format=json&$top=1&$orderby=Date desc&$select=Date&$filter=${encodeURIComponent(`Posted eq true${until}`)}`,
    )
    .catch(() => undefined);
  const d = r?.value[0]?.["Date"];
  return typeof d === "string" ? d.slice(0, 10) : undefined;
}

const PRELIMINARY = "ПредварительноеЗакрытие";
const MODE = "РежимЗакрытияМесяца";

/**
 * Предупреждение о месяцах периода, закрытых только предварительно. Живая КА 2.6 (24.12.2026): такое закрытие ставит
 * зелёную отметку, но затраты производства на изделия не переносит — себестоимость продукции 0, а прибыль равна выручке;
 * окончательное закрытие тех же документов даёт верные суммы. Документ расчёта — один на организацию и месяц, поэтому
 * режим в нём — последний.
 */
export async function preliminaryCloseNote(
  conn: Connection,
  from: string | undefined,
  to: string | undefined,
  orgKey?: string | undefined,
): Promise<string | undefined> {
  if (!(await conn.available()).has(COST_CALC)) return undefined;
  const meta = await conn.getMetadata();
  if (!meta.entities.get(COST_CALC)?.properties.some((p) => p.name === MODE)) return undefined;
  const [y, m] = (to ?? localToday()).split("-").map(Number) as [number, number];
  // Документ расчёта датирован концом месяца: берётся весь месяц даты «по».
  const end = new Date(Date.UTC(y, m, 0)).toISOString().slice(0, 10);
  const filter =
    `Posted eq true and ${MODE} eq '${PRELIMINARY}' and Date le datetime'${end}T23:59:59'` +
    (from ? ` and Date ge datetime'${from}T00:00:00'` : "");
  const r = await conn.client
    .getCollection<ODataEntity>(
      `${COST_CALC}?$format=json&$top=100&$orderby=Date desc&$select=Date,Организация_Key,Организации&$filter=${encodeURIComponent(filter)}`,
    )
    .catch(() => undefined);
  // Расчёт бывает на несколько организаций сразу: они — в таблице «Организации».
  const own = (d: ODataEntity) =>
    !orgKey ||
    [d, ...((d["Организации"] as ODataEntity[] | undefined) ?? [])].some(
      (o) => String(o["Организация_Key"] ?? "").toLowerCase() === orgKey.toLowerCase(),
    );
  const months = [...new Set((r?.value ?? []).filter(own).map((d) => String(d["Date"]).slice(0, 7)))].sort();
  if (!months.length) return undefined;
  const shown = months.slice(-6).join(", ");
  return (
    `ВНИМАНИЕ: за ${months.length > 6 ? `${months.length} мес., последние — ${shown}` : shown} выполнено только предварительное закрытие месяца: себестоимость неполная. Затраты производства на ` +
    "изделия не перенесены: у своей продукции она может быть нулевой, а прибыль — завышенной. Нужно «Окончательное закрытие» в 1С."
  );
}

/**
 * Остатки с суммами в Рознице 3.0 и УНФ: регистр «Запасы и затраты» (Запасы) — количество и сумма по товару и
 * структурной единице (составное поле: склад, магазин или подразделение). Магазины с суммовым учётом количества не
 * ведут: их остаток — «Суммовой учёт в рознице», строкой без номенклатуры. Сумма — в валюте управленческого учёта, до
 * закрытия месяца предварительная. Живая rtl, 17.12.2026: количество «Запасов» по структурным единицам равно «Запасам на
 * складах».
 */
export const UNF_COST_REGISTER = "AccumulationRegister_Запасы";
const UNF_RETAIL_SUM = "AccumulationRegister_СуммовойУчетВРознице";
const UNF_CLOSING = "Document_ЗакрытиеМесяца";
const UNITS = "Catalog_СтруктурныеЕдиницы";

export async function readUnfCost(
  conn: Connection,
  args: { orgKey?: string | undefined; asOf?: string | undefined; byWarehouse: boolean },
): Promise<{ rows: number; lines: StockLine[]; lastCalc?: string }> {
  const available = await conn.available();
  const condition = args.orgKey ? `Организация_Key eq guid'${args.orgKey}'` : undefined;
  const rows = await pageCached(
    conn,
    `unf-cost-balance:${args.asOf ?? ""}:${args.orgKey ?? ""}`,
    callPageStart() === 0,
    async () => {
      const read = async (set: string, select: string[]) =>
        (
          await fetchAllForAggregation(
            conn,
            balancePath(set, args.asOf, condition),
            { select },
            `запасы на ${args.asOf ?? "сейчас"}`,
          )
        ).rows;
      const stock = await read(UNF_COST_REGISTER, [
        "КоличествоBalance",
        "СуммаBalance",
        "Номенклатура_Key",
        "СтруктурнаяЕдиница",
        "СтруктурнаяЕдиница_Type",
      ]);
      const retail = available.has(UNF_RETAIL_SUM)
        ? await read(UNF_RETAIL_SUM, ["СуммаBalance", "СтруктурнаяЕдиница", "СтруктурнаяЕдиница_Type"])
        : [];
      return [...stock, ...retail];
    },
  );
  const lines = new Map<string, StockLine>();
  for (const r of rows) {
    const itemRef = refOrUndefined(r["Номенклатура_Key"]);
    const unitType = String(r["СтруктурнаяЕдиница_Type"] ?? "").replace(/^StandardODATA\./, "");
    const warehouseRef =
      args.byWarehouse && unitType === UNITS ? refOrUndefined(r["СтруктурнаяЕдиница"]) : undefined;
    const k = `${itemRef ?? ""}|${warehouseRef ?? ""}`;
    const line = lines.get(k) ?? {
      ...(itemRef ? { itemRef } : {}),
      ...(warehouseRef ? { warehouseRef, warehouseSet: UNITS } : {}),
      quantity: 0,
      cents: 0,
    };
    line.quantity += num(r["КоличествоBalance"]);
    line.cents += Math.round(num(r["СуммаBalance"]) * 100);
    lines.set(k, line);
  }
  const lastCalc = available.has(UNF_CLOSING) ? await lastPosted(conn, UNF_CLOSING, args.asOf) : undefined;
  return {
    rows: rows.length,
    lines: [...lines.values()].filter((l) => Math.abs(l.quantity) > 0.0001 || l.cents !== 0),
    ...(lastCalc ? { lastCalc } : {}),
  };
}

/** Розница и УНФ: дата последнего проведённого закрытия месяца не позже даты — когда себестоимость окончательная. */
export async function lastMonthClose(
  conn: Connection,
  asOf: string | undefined,
): Promise<string | undefined> {
  return (await conn.available()).has(UNF_CLOSING) ? lastPosted(conn, UNF_CLOSING, asOf) : undefined;
}

/** Дата последнего проведённого документа вида не позже даты (без неё — сегодня). */
async function lastPosted(
  conn: Connection,
  set: string,
  asOf: string | undefined,
): Promise<string | undefined> {
  const day = asOf ?? new Date().toISOString().slice(0, 10);
  const r = await conn.client
    .getCollection<ODataEntity>(
      `${set}?$format=json&$top=1&$orderby=Date desc&$select=Date&$filter=${encodeURIComponent(`Posted eq true and Date le datetime'${day}T23:59:59'`)}`,
    )
    .catch(() => undefined);
  const d = r?.value[0]?.["Date"];
  return typeof d === "string" ? d.slice(0, 10) : undefined;
}
