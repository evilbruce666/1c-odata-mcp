import type { Connection } from "../context.js";
import { accountingRegister } from "../config/accounting.js";
import { CATALOGS, resolveEntity } from "../config/mapping.js";
import { InputError } from "../errors.js";
import type { ODataEntity } from "../types/odata.js";
import { fetchAllForAggregation } from "./aggregate.js";
import { pageCached } from "./cache.js";
import { callPageStart } from "./call-context.js";
import { nextDay, num, readByRefs } from "./accounting.js";
import { NotPublishedError, requireEntity } from "./publication.js";
import { tradeRefusal, tradeWithoutAccounting } from "./configuration.js";
import { cmp, odataGuid, or } from "./query.js";
import { refOf } from "./settlements-aging.js";

/**
 * Остатки по складам по регистру накопления «Товары на складах» (УТ 11, КА 2, ERP 2; проверено на УТ 11.5). В регистре
 * только количество: сумм нет, и инструмент их не выводит. В УТ нет Хозрасчётного, в КА и ERP он есть.
 */

export const STOCK_REGISTER = "AccumulationRegister_ТоварыНаСкладах";
const STOCK_LABEL = "Регистр накопления «Товары на складах»";

/**
 * «Поступит» — колонка «Ожидается» отчёта УТ «Остатки и доступность товаров»: товар, который придёт на склад, — по
 * перемещениям в пути и по заказам поставщикам. В «Товарах на складах» его нет, он в регистре «Запасы и потребности».
 */
export const EXPECTED_REGISTER = "AccumulationRegister_ЗапасыИПотребности";
const EXPECTED_LABEL = "Регистр накопления «Запасы и потребности»";
export const CHARACTERISTICS = ["Catalog_ХарактеристикиНоменклатуры"] as const;

/** Складов в одном Condition: длинное «или» упирается в лимит вложенности условий 1С. */
export const WAREHOUSE_BATCH = 10;

/**
 * Отказ остатков по счетам, если в базе нет Хозрасчётного, но есть регистр склада: совет опубликовать Хозрасчётный
 * в УТ неверен, его нет в самой конфигурации.
 */
export async function stockInsteadOfAccounts(conn: Connection): Promise<void> {
  if (!(await tradeWithoutAccounting(conn))) return;
  throw new NotPublishedError(
    [{ label: "Регистр бухгалтерии «Хозрасчётный»", candidates: accountingRegister(conn.cfg) }],
    tradeRefusal(
      "Остатки по счетам 41/10/43 недоступны: используйте остатки на складах (количество, без сумм).",
    ),
  );
}

/** Значение для параметра виртуальной таблицы в кавычках: кавычка внутри удваивается, как в 1С. */
const quoted = (text: string) => `'${text.replace(/'/g, "''")}'`;

/**
 * Путь к остаткам. Period — начало следующего дня, как у Хозрасчётного: остаток на конец asOf без потери движений
 * последней секунды. Condition — отбор на стороне 1С, без него она отдала бы остатки всех складов.
 */
export function balancePath(register: string, asOf?: string, condition?: string): string {
  const params = [
    ...(asOf ? [`Period=datetime'${nextDay(asOf)}T00:00:00'`] : []),
    ...(condition ? [`Condition=${quoted(condition)}`] : []),
  ];
  return params.length ? `${register}/Balance(${params.join(",")})` : `${register}/Balance`;
}

const SELECT = ["Номенклатура_Key", "Характеристика_Key", "Склад_Key", "ВНаличииBalance", "КОтгрузкеBalance"];

/**
 * Строки остатков; при складах — пачками по WAREHOUSE_BATCH. Пачки не пересекаются, строки не задваиваются. Следующие
 * страницы списка берут строки первой (pageCached), а не читают регистр заново.
 */
export function readStockBalance(
  conn: Connection,
  args: { asOf?: string | undefined; warehouses?: readonly string[] | undefined },
): Promise<ODataEntity[]> {
  const warehouses = [...new Set((args.warehouses ?? []).map((w) => w.toLowerCase()))].sort();
  return pageCached(
    conn,
    `stock-balance:${args.asOf ?? ""}:${warehouses.join(",")}`,
    callPageStart() === 0,
    () => readStockBalanceFresh(conn, args),
  );
}

/** Склад в «Запасах и потребностях» составной: строки подразделений (заказ поставщику на подразделение) — не остаток склада. */
const WAREHOUSE_TYPE = "Catalog_Склады";

/**
 * Остаток «Поступит» по номенклатуре, характеристике, складу и документу-основанию — строки в виде строк остатков
 * (Склад_Key, ПоступитBalance, Заказ_Type, ДатаСобытия). Склад в регистре составной (склад или подразделение): отбор
 * по складам и отсев подразделений — в коде, одним запросом без Condition (Condition с cast по составному полю на копии
 * рабочей УТ дал 500); отбор «Поступит или резерв со склада ≠ 0» 1С выполняет сама (на копии УТ без резервов — 112 строк,
 * 0,7 с; с резервами — плюс строка на каждый заказ клиента с резервом). «Заказ» и «ДатаСобытия» — измерения регистра:
 * разбивка на «в пути» и «заказано» лишних запросов не требует.
 */
export function readExpectedBalance(
  conn: Connection,
  args: { asOf?: string | undefined; warehouses?: readonly string[] | undefined },
): Promise<ODataEntity[]> {
  const warehouses = [...new Set((args.warehouses ?? []).map((w) => w.toLowerCase()))].sort();
  return pageCached(
    conn,
    `stock-expected:${args.asOf ?? ""}:${warehouses.join(",")}`,
    callPageStart() === 0,
    async () => {
      const register = await requireEntity(conn, [EXPECTED_REGISTER], EXPECTED_LABEL);
      const { rows } = await fetchAllForAggregation(
        conn,
        balancePath(register, args.asOf),
        {
          select: [
            "Номенклатура_Key",
            "Характеристика_Key",
            "Склад",
            "Склад_Type",
            "Заказ_Type",
            "ДатаСобытия",
            "ПоступитBalance",
            "РезервироватьНаСкладеBalance",
          ],
          filter: "ПоступитBalance ne 0 or РезервироватьНаСкладеBalance ne 0",
        },
        `поступит на ${args.asOf ?? "сейчас"}`,
      );
      const allowed = warehouses.length ? new Set(warehouses) : undefined;
      return rows
        .filter((r) => {
          const type = String(r["Склад_Type"] ?? "");
          return !type || type.endsWith(`.${WAREHOUSE_TYPE}`) || type === WAREHOUSE_TYPE;
        })
        .map((r) => ({ ...r, Склад_Key: r["Склад"] }))
        .filter((r) => !allowed || allowed.has(String(r["Склад_Key"] ?? "").toLowerCase()));
    },
  );
}

/** Вид документа «Поступит»: перемещение — товар уже в пути, заказ поставщику — ещё не куплен. */
export function expectedKind(orderType: unknown): "inTransit" | "onOrder" | "other" {
  const type = String(orderType ?? "").replace(/^StandardODATA\./, "");
  if (type === "Document_ПеремещениеТоваров") return "inTransit";
  if (type === "Document_ЗаказПоставщику") return "onOrder";
  return "other";
}

/** Дата события «Поступит» (YYYY-MM-DD); пустая дата 1С (0001-01-01) — нет даты. */
function eventDate(value: unknown): string | undefined {
  const day = String(value ?? "").slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(day) && !day.startsWith("0001") ? day : undefined;
}

async function readStockBalanceFresh(
  conn: Connection,
  { asOf, warehouses }: { asOf?: string | undefined; warehouses?: readonly string[] | undefined },
): Promise<ODataEntity[]> {
  const register = await requireEntity(conn, [STOCK_REGISTER], STOCK_LABEL);
  const read = async (condition?: string) =>
    (
      await fetchAllForAggregation(
        conn,
        balancePath(register, asOf, condition),
        { select: SELECT },
        `остатки на ${asOf ?? "сейчас"}`,
      )
    ).rows;
  if (!warehouses?.length) return read();
  const unique = [...new Set(warehouses.map((w) => w.toLowerCase()))];
  const rows: ODataEntity[] = [];
  for (let i = 0; i < unique.length; i += WAREHOUSE_BATCH) {
    const batch = unique.slice(i, i + WAREHOUSE_BATCH);
    rows.push(...(await read(or(...batch.map((w) => cmp("Склад_Key", "eq", odataGuid(w)))))));
  }
  return rows;
}

export interface WarehouseStockLine {
  itemRef?: string;
  characteristicRef?: string;
  warehouseRef?: string;
  inStock: number;
  toShip: number;
  /** Поступит — только когда его запросили (expectedRows): всего, в пути (перемещения), заказано у поставщиков. */
  expected?: number;
  inTransit?: number;
  onOrder?: number;
  /** Часть onOrder с датой поступления раньше даты остатков: заказ не закрыт, а товар так и не пришёл. */
  onOrderOverdue?: number;
  /**
   * Резерв со склада под заказы клиентов («Резервировать на складе» того же регистра) и доступно = в наличии − резерв.
   * toShip не вычитается: на копии УТ резерв заказа «К отгрузке» остаётся в резерве, а toShip — 0. Остаётся ли резерв,
   * когда toShip уже не ноль (ордерный склад после реализации до расходного ордера), не проверено.
   */
  reserved?: number;
  available?: number;
  /** Самая ранняя дата поступления по строкам «Поступит» (может быть в прошлом). */
  expectedDate?: string;
}

/** Количество с точностью до тысячных: float-сумма тысяч строк иначе даёт 2.9999999. */
export const qty = (n: number): number => Math.round(n * 1000) / 1000;

/**
 * Сводит строки по номенклатуре, характеристике и, при byWarehouse, складу. Назначение, помещение, серия и
 * контролируемая партия сворачиваются: это разрез внутри склада, а не другой товар.
 */
export function aggregateWarehouseStock(
  rows: readonly ODataEntity[],
  byWarehouse: boolean,
  expectedRows?: readonly ODataEntity[],
  /** Дата остатков (YYYY-MM-DD): заказ поставщику с датой поступления раньше неё — просрочен. */
  onDate = "",
): WarehouseStockLine[] {
  const lines = new Map<string, WarehouseStockLine>();
  const withExpected = expectedRows !== undefined;
  const all = withExpected ? [...rows, ...expectedRows] : rows;
  for (const r of all) {
    const itemRef = refOf(r["Номенклатура_Key"]);
    const characteristicRef = refOf(r["Характеристика_Key"]);
    const warehouseRef = byWarehouse ? refOf(r["Склад_Key"]) : undefined;
    const key = `${itemRef ?? ""}|${characteristicRef ?? ""}|${warehouseRef ?? ""}`;
    const line = lines.get(key) ?? {
      ...(itemRef ? { itemRef } : {}),
      ...(characteristicRef ? { characteristicRef } : {}),
      ...(warehouseRef ? { warehouseRef } : {}),
      inStock: 0,
      toShip: 0,
      ...(withExpected ? { expected: 0, inTransit: 0, onOrder: 0, onOrderOverdue: 0, reserved: 0 } : {}),
    };
    line.inStock += num(r["ВНаличииBalance"]);
    line.toShip += num(r["КОтгрузкеBalance"]);
    if (withExpected && "ПоступитBalance" in r) {
      const n = num(r["ПоступитBalance"]);
      const kind = expectedKind(r["Заказ_Type"]);
      const date = eventDate(r["ДатаСобытия"]);
      line.expected = (line.expected ?? 0) + n;
      line.reserved = (line.reserved ?? 0) + num(r["РезервироватьНаСкладеBalance"]);
      if (kind === "inTransit") line.inTransit = (line.inTransit ?? 0) + n;
      if (kind === "onOrder") {
        line.onOrder = (line.onOrder ?? 0) + n;
        if (date && onDate && date < onDate) line.onOrderOverdue = (line.onOrderOverdue ?? 0) + n;
      }
      if (date && n > 0 && (!line.expectedDate || date < line.expectedDate)) line.expectedDate = date;
    }
    lines.set(key, line);
  }
  return [...lines.values()]
    .map((l) => ({
      ...l,
      inStock: qty(l.inStock),
      toShip: qty(l.toShip),
      ...(withExpected
        ? {
            expected: qty(l.expected ?? 0),
            inTransit: qty(l.inTransit ?? 0),
            onOrder: qty(l.onOrder ?? 0),
            onOrderOverdue: qty(l.onOrderOverdue ?? 0),
            reserved: qty(l.reserved ?? 0),
            available: qty(l.inStock - (l.reserved ?? 0)),
          }
        : {}),
    }))
    .filter((l) => l.inStock !== 0 || l.toShip !== 0 || !!l.expected || !!l.reserved);
}

export interface Warehouse {
  ref: string;
  name: string;
  type?: string;
}

/** Не больше складов за вызов: отбор идёт пачками по WAREHOUSE_BATCH, каждая — запрос к 1С. */
export const MAX_WAREHOUSES = 100;

/**
 * Склады отбора: каждый должен существовать и не быть группой. Иначе отбор дал бы тихий ноль, а ответ не отличался
 * бы от «товара нет».
 */
export async function readWarehouses(conn: Connection, given: readonly string[]): Promise<Warehouse[]> {
  // Ref_Key в фигурных скобках и разным регистром — тот же склад: без нормализации «{…}» не находился, а повтор
  // попадал в ответ дважды.
  const refs = [...new Set(given.map((r) => r.trim().replace(/[{}]/g, "").toLowerCase()))];
  const set = await requireEntity(conn, CATALOGS.warehouses, "Справочник «Склады»");
  const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
  const select = ["Ref_Key", "Description", ...["ТипСклада", "IsFolder"].filter((f) => props.has(f))];
  const found = await readByRefs(conn, set, refs, select);
  const byLower = new Map([...found].map(([ref, row]) => [ref.toLowerCase(), row]));
  const missing = refs.filter((r) => !byLower.has(r.toLowerCase()));
  if (missing.length) {
    throw new InputError(
      `Склады не найдены: ${missing.join(", ")}. Ref_Key складов есть в ответе с groupBy=warehouse (byWarehouse).`,
    );
  }
  const folders = refs.filter((r) => byLower.get(r.toLowerCase())?.["IsFolder"] === true);
  if (folders.length) {
    throw new InputError(
      `Это группы складов, а не склады: ${folders.join(", ")}. Перечислите сами склады: остатки ведутся по ним.`,
    );
  }
  return refs.map((ref) => {
    const row = byLower.get(ref.toLowerCase())!;
    const type = typeof row["ТипСклада"] === "string" && row["ТипСклада"] ? row["ТипСклада"] : undefined;
    return {
      ref: String(row["Ref_Key"]),
      name: String(row["Description"] ?? ref),
      ...(type ? { type } : {}),
    };
  });
}

/** Склады по Ref_Key для подписей строк: название и тип. Неопубликованный справочник — пустой ответ, а не отказ. */
export async function describeWarehouses(
  conn: Connection,
  refs: Iterable<string>,
): Promise<Map<string, Omit<Warehouse, "ref">>> {
  const set = resolveEntity(CATALOGS.warehouses, await conn.available());
  if (!set) return new Map();
  const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
  const select = ["Ref_Key", "Description", ...(props.has("ТипСклада") ? ["ТипСклада"] : [])];
  const rows = await readByRefs(conn, set, refs, select);
  return new Map(
    [...rows].map(([ref, r]) => [
      ref,
      {
        name: String(r["Description"] ?? ref),
        ...(typeof r["ТипСклада"] === "string" && r["ТипСклада"] ? { type: r["ТипСклада"] } : {}),
      },
    ]),
  );
}
