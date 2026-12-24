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
import { tradeRefusal, tradeWithoutAccounting, unfRetail } from "./configuration.js";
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
export function balancePath(
  register: string,
  asOf?: string,
  condition?: string,
  dimensions?: readonly string[],
): string {
  const params = [
    ...(asOf ? [`Period=datetime'${nextDay(asOf)}T00:00:00'`] : []),
    ...(condition ? [`Condition=${quoted(condition)}`] : []),
    ...(dimensions?.length ? [`Dimensions='${dimensions.join(",")}'`] : []),
  ];
  return params.length ? `${register}/Balance(${params.join(",")})` : `${register}/Balance`;
}

const SELECT = ["Номенклатура_Key", "Характеристика_Key", "Склад_Key", "ВНаличииBalance", "КОтгрузкеBalance"];

/**
 * Розница и УНФ: остатки — регистр «Запасы на складах», одно количество по структурной единице (склад, магазин); «к
 * отгрузке» — «Запасы к расходу со складов». Строки приводятся к виду строк УТ (Склад_Key, ВНаличииBalance, КОтгрузкеBalance).
 */
export const UNF_STOCK_REGISTER = "AccumulationRegister_ЗапасыНаСкладах";
const UNF_STOCK_LABEL = "Регистр накопления «Запасы на складах»";
const UNF_SELECT = ["Номенклатура_Key", "Характеристика_Key", "СтруктурнаяЕдиница_Key", "КоличествоBalance"];
export const UNF_WAREHOUSES = "Catalog_СтруктурныеЕдиницы";
const UNF_TO_SHIP = "AccumulationRegister_ЗапасыКРасходуСоСкладов";
const UNF_TO_SHIP_LABEL = "Регистр накопления «Запасы к расходу со складов»";
/** Справочник складов с полем типа: УТ — Склады (ТипСклада), Розница и УНФ — Структурные единицы. */
const WAREHOUSE_CATALOGS = [...CATALOGS.warehouses, UNF_WAREHOUSES] as const;
const TYPE_FIELDS = ["ТипСклада", "ТипСтруктурнойЕдиницы"] as const;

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
      if (await unfRetail(conn)) return readUnfExpected(conn, args.asOf, warehouses);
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

/**
 * «Поступит» и резерв в Рознице и УНФ — в виде строк «Запасов и потребностей» УТ (Склад_Key, Заказ_Type, ПоступитBalance,
 * РезервироватьНаСкладеBalance). Поступит — «Запасы к поступлению на склады» (ордерная схема: перемещение в пути,
 * накладная до приходного ордера; основание — Заказ_Type) и незакрытые заказы поставщикам («Заказы поставщикам», дата
 * поступления в регистре не хранится); резерв — «Запасы и затраты» с заказом покупателя, структурная единица составная:
 * строки не складов (подразделения) отсеиваются.
 */
const UNF_TO_RECEIVE = "AccumulationRegister_ЗапасыКПоступлениюНаСклады";
const UNF_SUPPLIER_ORDERS = "AccumulationRegister_ЗаказыПоставщикам";
/**
 * Резерв в УНФ — строки «Запасов и затрат» с заказом покупателя («Запасы в резерве» в Рознице 3.0 — технический объект,
 * не используется). Живая rtl, 17.12.2026: на всех 20 парах склад/товар резерв не больше остатка, количество «Запасов» по
 * структурным единицам равно «Запасам на складах».
 */
const UNF_RESERVE = "AccumulationRegister_Запасы";
const EMPTY_REF = "guid'00000000-0000-0000-0000-000000000000'";
async function readUnfExpected(
  conn: Connection,
  asOf: string | undefined,
  warehouses: readonly string[],
): Promise<ODataEntity[]> {
  const read = async (set: string, label: string, select: string[], filter?: string) =>
    (
      await fetchAllForAggregation(
        conn,
        balancePath(await requireEntity(conn, [set], label), asOf),
        { select, ...(filter ? { filter } : {}) },
        `поступит на ${asOf ?? "сейчас"}`,
      )
    ).rows;
  const line = (
    r: ODataEntity,
    warehouse: unknown,
    orderType: unknown,
    expected: unknown,
    reserved: unknown,
  ) => ({
    Номенклатура_Key: r["Номенклатура_Key"],
    Характеристика_Key: r["Характеристика_Key"],
    Склад_Key: warehouse,
    Заказ_Type: orderType,
    ДатаСобытия: undefined,
    ПоступитBalance: num(expected),
    РезервироватьНаСкладеBalance: num(reserved),
  });
  const toReceive = (
    await read(UNF_TO_RECEIVE, "Регистр накопления «Запасы к поступлению на склады»", [
      "Номенклатура_Key",
      "Характеристика_Key",
      "СтруктурнаяЕдиница_Key",
      "ДокументОснование_Type",
      "КоличествоBalance",
    ])
  ).map((r) => line(r, r["СтруктурнаяЕдиница_Key"], r["ДокументОснование_Type"], r["КоличествоBalance"], 0));
  const ordered = (
    await read(UNF_SUPPLIER_ORDERS, "Регистр накопления «Заказы поставщикам»", [
      "Номенклатура_Key",
      "Характеристика_Key",
      "Склад_Key",
      "КоличествоBalance",
    ])
  ).map((r) => line(r, r["Склад_Key"], "Document_ЗаказПоставщику", r["КоличествоBalance"], 0));
  const reserve = (
    await read(
      UNF_RESERVE,
      "Регистр накопления «Запасы и затраты»",
      [
        "Номенклатура_Key",
        "Характеристика_Key",
        "СтруктурнаяЕдиница",
        "СтруктурнаяЕдиница_Type",
        "КоличествоBalance",
      ],
      `ЗаказПокупателя_Key ne ${EMPTY_REF}`,
    )
  )
    .filter((r) => String(r["СтруктурнаяЕдиница_Type"] ?? "").endsWith(UNF_WAREHOUSES))
    .map((r) => line(r, r["СтруктурнаяЕдиница"], undefined, 0, r["КоличествоBalance"]));
  const allowed = warehouses.length ? new Set(warehouses) : undefined;
  return [...toReceive, ...ordered, ...reserve].filter(
    (r) =>
      (r.ПоступитBalance !== 0 || r.РезервироватьНаСкладеBalance !== 0) &&
      (!allowed || allowed.has(String(r.Склад_Key ?? "").toLowerCase())),
  );
}

/** Вид документа «Поступит»: перемещение — товар уже в пути, заказ поставщику — ещё не куплен. */
export function expectedKind(orderType: unknown): "inTransit" | "onOrder" | "other" {
  const type = String(orderType ?? "").replace(/^StandardODATA\./, "");
  if (type === "Document_ПеремещениеТоваров" || type === "Document_ПеремещениеЗапасов") return "inTransit";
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
  const unf = await unfRetail(conn);
  const register = unf
    ? await requireEntity(conn, [UNF_STOCK_REGISTER], UNF_STOCK_LABEL)
    : await requireEntity(conn, [STOCK_REGISTER], STOCK_LABEL);
  const warehouseField = unf ? "СтруктурнаяЕдиница_Key" : "Склад_Key";
  const read = async (condition?: string) =>
    (
      await fetchAllForAggregation(
        conn,
        balancePath(register, asOf, condition),
        { select: unf ? UNF_SELECT : SELECT },
        `остатки на ${asOf ?? "сейчас"}`,
      )
    ).rows;
  const unique = [...new Set((warehouses ?? []).map((w) => w.toLowerCase()))];
  const rows: ODataEntity[] = [];
  if (!unique.length) rows.push(...(await read()));
  for (let i = 0; i < unique.length; i += WAREHOUSE_BATCH) {
    const batch = unique.slice(i, i + WAREHOUSE_BATCH);
    rows.push(...(await read(or(...batch.map((w) => cmp(warehouseField, "eq", odataGuid(w)))))));
  }
  if (!unf) return rows;
  // «К отгрузке» — «Запасы к расходу со складов» (ордерная схема: отгрузка оформлена, товар ещё на складе), как
  // КОтгрузке «Товаров на складах» УТ. Отбор по складам — в коде: строк обычно немного.
  const allowed = unique.length ? new Set(unique) : undefined;
  const toShip = (
    await fetchAllForAggregation(
      conn,
      balancePath(await requireEntity(conn, [UNF_TO_SHIP], UNF_TO_SHIP_LABEL), asOf),
      { select: UNF_SELECT },
      `к отгрузке на ${asOf ?? "сейчас"}`,
    )
  ).rows.filter((r) => !allowed || allowed.has(String(r["СтруктурнаяЕдиница_Key"] ?? "").toLowerCase()));
  const shape = (r: ODataEntity, inStock: unknown, ship: unknown) => ({
    Номенклатура_Key: r["Номенклатура_Key"],
    Характеристика_Key: r["Характеристика_Key"],
    Склад_Key: r["СтруктурнаяЕдиница_Key"],
    ВНаличииBalance: num(inStock),
    КОтгрузкеBalance: num(ship),
  });
  return [
    ...rows.map((r) => shape(r, r["КоличествоBalance"], 0)),
    ...toShip.map((r) => shape(r, 0, r["КоличествоBalance"])),
  ];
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
  const set = await requireEntity(conn, WAREHOUSE_CATALOGS, "Справочник «Склады»");
  const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
  const typeField = TYPE_FIELDS.find((f) => props.has(f));
  const select = [
    "Ref_Key",
    "Description",
    ...[typeField, "IsFolder"].filter((f): f is string => !!f && props.has(f)),
  ];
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
    const raw = typeField ? row[typeField] : undefined;
    const type = typeof raw === "string" && raw ? raw : undefined;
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
  const set = resolveEntity(WAREHOUSE_CATALOGS, await conn.available());
  if (!set) return new Map();
  const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
  const typeField = TYPE_FIELDS.find((f) => props.has(f));
  const select = ["Ref_Key", "Description", ...(typeField ? [typeField] : [])];
  const rows = await readByRefs(conn, set, refs, select);
  return new Map(
    [...rows].map(([ref, r]) => {
      const raw = typeField ? r[typeField] : undefined;
      return [
        ref,
        { name: String(r["Description"] ?? ref), ...(typeof raw === "string" && raw ? { type: raw } : {}) },
      ];
    }),
  );
}
