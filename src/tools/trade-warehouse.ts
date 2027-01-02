import type { CallToolResult } from "@modelcontextprotocol/server";
import { checkBasis } from "./ownership.js";
import { round2 } from "../odata/money.js";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { ODataError } from "../odata/errors.js";
import { readBriefByRefs } from "../odata/catalog-whole.js";
import { EMPTY_REF } from "../odata/pricing.js";
import { buildQuery, cmp, odataGuid, refGuid } from "../odata/query.js";
import { InputError } from "../errors.js";
import { tradeWriting } from "../odata/configuration.js";
import {
  characteristicField,
  characteristicNotes,
  characteristicsInRows,
  characteristicsSavedNote,
  readLineItems,
} from "./characteristic.js";
import { convertUnits, packFields, packsSavedNote, type Packed } from "./line-units.js";
import { createCore, docDate, resolveCatalogItem, resolveOrgRef } from "./write-core.js";

/**
 * Складские документы Управления торговлей: перемещение, оприходование излишков, списание недостач, пересчёт.
 * Проверено на копии рабочей УТ 11.5 (21.11.2026): документ с минимальным набором полей 1С принимает, а вид запасов,
 * ключ аналитики номенклатуры и идентификаторы строк заполняет сама при проведении. Проверка проведения — по
 * регистру «Товары на складах»: движения самого документа совпадают с его строками.
 */

export const STOCK_DOCS = {
  transfer: "Document_ПеремещениеТоваров",
  surplus: "Document_ОприходованиеИзлишковТоваров",
  writeoff: "Document_СписаниеНедостачТоваров",
  inventory: "Document_ПересчетТоваров",
  consumption: "Document_ВнутреннееПотребление",
} as const;
export type StockKind = keyof typeof STOCK_DOCS;
const STOCK_REGISTER = "AccumulationRegister_ТоварыНаСкладах";
const WAREHOUSES = "Catalog_Склады";
const ITEMS = "Catalog_Номенклатура";
const KINDS = "Catalog_ВидыНоменклатуры";
const EXPENSE_ITEMS = "ChartOfCharacteristicTypes_СтатьиРасходов";
const INCOME_ITEMS = "ChartOfCharacteristicTypes_СтатьиДоходов";

/**
 * Складской документ УТ для записи: база УТ, КА 2 или ERP 2 и документ устроен как в УТ. undefined — сборщик
 * Бухгалтерии.
 */
export async function tradeStockSet(conn: Connection, kind: StockKind): Promise<string | undefined> {
  const set = STOCK_DOCS[kind];
  if (!(await tradeWriting(conn))) return undefined;
  return (await tradeStockSchema(conn, set)) === kind ? set : undefined;
}

/**
 * Складской документ устроен как в УТ, а база не узнана ни как УТ, ни как КА 2 / ERP 2 (регистр бухгалтерии есть,
 * поля «Партнёр» нет ни у одного объекта). Сборщик Бухгалтерии записал бы в документ счета учёта, которых у него нет:
 * отказ с причиной. undefined — отказывать не нужно.
 */
export async function stockInAccountingBaseRefusal(
  conn: Connection,
  set: string,
): Promise<string | undefined> {
  const kind = (Object.keys(STOCK_DOCS) as StockKind[]).find((k) => STOCK_DOCS[k] === set);
  if (!kind || (await tradeWriting(conn)) || (await tradeStockSchema(conn, set)) !== kind) return undefined;
  return (
    `Документ ${set} устроен как в Управлении торговлей, а база на неё не похожа: есть регистр бухгалтерии, ` +
    "а объектов с партнёром нет. Если это КА 2 или ERP 2, опубликуйте в составе OData справочники и документы продаж. " +
    "Ничего не записано."
  );
}

/** Поля, которые пишет сборщик УТ: документ подходит, если в схеме есть все. */
export const STOCK_HEAD: Record<StockKind, readonly string[]> = {
  transfer: [
    "Организация_Key",
    "СкладОтправитель_Key",
    "СкладПолучатель_Key",
    "ХозяйственнаяОперация",
    "Статус",
  ],
  surplus: [
    "Организация_Key",
    "Склад_Key",
    "ВидЦены_Key",
    "СтатьяДоходов_Key",
    "Валюта_Key",
    "ПересчетТоваров_Key",
  ],
  writeoff: ["Организация_Key", "Склад_Key", "СтатьяРасходов", "ПересчетТоваров_Key"],
  inventory: ["Склад_Key", "Статус", "УчетныеДанныеЗаполнены"],
  consumption: ["Организация_Key", "Склад_Key", "ХозяйственнаяОперация", "ПотреблениеДляДеятельности"],
};
export const STOCK_ROWS: Record<StockKind, readonly string[]> = {
  transfer: ["Номенклатура_Key", "Количество", "КоличествоУпаковок"],
  surplus: ["Номенклатура_Key", "Количество", "Цена", "Сумма", "Серия_Key"],
  writeoff: ["Номенклатура_Key", "Количество", "Серия_Key"],
  inventory: [
    "Номенклатура_Key",
    "Количество",
    "КоличествоФакт",
    "КоличествоУпаковок",
    "КоличествоУпаковокФакт",
  ],
  consumption: ["Номенклатура_Key", "Количество", "КоличествоУпаковок", "СтатьяРасходов"],
};

/**
 * Документ устроен как в УТ: есть все поля сборщика УТ и нет счетов учёта Бухгалтерии в строках. Перемещение
 * называется одинаково в обеих конфигурациях — различает его только состав полей.
 */
export async function tradeStockSchema(conn: Connection, set: string): Promise<StockKind | undefined> {
  const kind = (Object.keys(STOCK_DOCS) as StockKind[]).find((k) => STOCK_DOCS[k] === set);
  if (!kind || !(await conn.available()).has(set)) return undefined;
  const meta = await conn.getMetadata();
  const head = new Set(meta.entities.get(set)?.properties.map((p) => p.name) ?? []);
  const rows = new Set(meta.entities.get(`${set}_Товары`)?.properties.map((p) => p.name) ?? []);
  if (rows.has("СчетУчета_Key")) return undefined;
  return STOCK_HEAD[kind].every((f) => head.has(f)) && STOCK_ROWS[kind].every((f) => rows.has(f))
    ? kind
    : undefined;
}

export interface StockLine {
  nomenclatureRef: string;
  quantity: number;
  price?: number | undefined;
  seriesRef?: string | undefined;
  characteristicRef?: string | undefined;
  /** Единица количества; без неё — единица хранения (line-units.ts). */
  unit?: string | undefined;
}

/** Сколько позиций назвать в заметке о сериях. */
const NOTE_NAMES = 10;

/** Ведёт ли вид номенклатуры серии — видно ли это в схеме этой базы. */
async function seriesKnown(conn: Connection): Promise<boolean> {
  if (!(await conn.available()).has(KINDS)) return false;
  const meta = await conn.getMetadata();
  const has = (set: string, f: string) => !!meta.entities.get(set)?.properties.some((p) => p.name === f);
  return has(ITEMS, "ВидНоменклатуры_Key") && has(KINDS, "ИспользоватьСерии");
}

/**
 * Характеристики и серии строк: проверка указанных характеристик (отказ — до записи) и заметки о неуказанных. Карточки
 * позиций читаются один раз на обе проверки. seriesAdvice — null: в этом документе серий нет (пересчёт).
 */
export async function stockLineNotes(
  conn: Connection,
  kind: StockKind,
  lines: readonly StockLine[],
  seriesAdvice?: string | null,
): Promise<string[]> {
  const set = STOCK_DOCS[kind];
  const wanted =
    (await characteristicsInRows(conn, set)) || (seriesAdvice !== null && (await seriesKnown(conn)));
  const cards = wanted
    ? await readLineItems(
        conn,
        lines.map((l) => refGuid(l.nomenclatureRef)),
      )
    : new Map<string, ODataEntity>();
  const notes = await characteristicNotes(conn, set, lines, cards);
  return seriesAdvice === null ? notes : [...(await seriesNotes(conn, lines, cards, seriesAdvice)), ...notes];
}

/**
 * Позиции, вид которых ведёт серии, а серия не указана. Не отказ: нужна ли серия, решает политика учёта серий на
 * складе (на копии рабочей базы у одного вида — разные политики по складам). Проверено на копии: без серии 1С
 * проводит документ без отказа — учёт серий остаётся неполным, поэтому предупреждение. Схема без видов — проверки нет.
 */
async function seriesNotes(
  conn: Connection,
  lines: readonly StockLine[],
  /** Карточки позиций строк (readLineItems); ключ — ссылка в нижнем регистре. */
  cards: Map<string, ODataEntity>,
  /** Что посоветовать: в перемещении — указать серию, в оприходовании и списании — оформить в 1С. */
  advice = "укажите seriesRef в строке, если склад их учитывает.",
): Promise<string[]> {
  const without = [
    ...new Set(lines.filter((l) => !l.seriesRef).map((l) => refGuid(l.nomenclatureRef).toLowerCase())),
  ];
  if (!without.length || !(await seriesKnown(conn))) return [];
  const items = without.map((r) => cards.get(r)).filter((i): i is ODataEntity => !!i);
  const kinds = [...new Set(items.map((i) => String(i["ВидНоменклатуры_Key"] ?? "")))].filter(
    (k) => k && k !== EMPTY_REF,
  );
  if (!kinds.length) return [];
  const withSeries = await readBriefByRefs(conn, KINDS, kinds, ["Ref_Key", "ИспользоватьСерии"]);
  const series = new Set(
    [...withSeries.values()].filter((k) => k["ИспользоватьСерии"] === true).map((k) => String(k["Ref_Key"])),
  );
  const names = items
    .filter((i) => series.has(String(i["ВидНоменклатуры_Key"])))
    .map((i) => `«${i["Description"]}»`);
  // Первые NOTE_NAMES позиций, остальные — числом: на 1000 строк перечень занимал 58 тыс. знаков (копия УТ, 23.11.2026).
  const listed =
    names.length > NOTE_NAMES
      ? `${names.slice(0, NOTE_NAMES).join(", ")} и ещё ${names.length - NOTE_NAMES}`
      : names.join(", ");
  return names.length
    ? [
        `Вид номенклатуры ведёт серии, а серия не указана: ${listed}. 1С проведёт документ и без ` +
          `серии, но учёт серий на складе останется неполным — ${advice}`,
      ]
    : [];
}

const VAT_ACTIVITY = "ПеремещениеПодДеятельность";
const SERIES_IN_1C =
  "серии в этом документе коннектор пока не пишет; если склад их учитывает, оформите документ в 1С.";
const SERIES_IN_TABLE = {
  СтатусУказанияСерий: 2,
  СтатусУказанияСерийОтправитель: 2,
  СтатусУказанияСерийПолучатель: 2,
} as const;

/**
 * Серии в оприходовании и списании УТ не поддержаны: на копии рабочей базы нет ни одной такой строки с серией, а без
 * верного статуса указания серий 1С очищает серию при записи — она потерялась бы молча.
 */
function refuseSeries(lines: readonly StockLine[], what: string): void {
  if (lines.some((l) => l.seriesRef))
    throw new InputError(
      `Серии в ${what} Управления торговлей пока не поддержаны: 1С сбросила бы серию без ошибки. Серию можно ` +
        "указать в перемещении; здесь — уберите seriesRef или оформите документ в 1С. Ничего не записано.",
    );
}

/**
 * Налогообложение НДС перемещения. При записи через OData 1С его не заполняет (у списания — заполняет сама), а у
 * организации оно одно во всех перемещениях копии рабочей базы. Берётся из последнего проведённого перемещения той
 * же организации, с заметкой; нет такого — поле пустое, тоже с заметкой (решение владельца, 21.11.2026).
 */
async function vatActivity(
  conn: Connection,
  org: string,
  kind: "transfer" | "consumption",
): Promise<{ value?: string; note: string }> {
  const [set, field, of, many] =
    kind === "transfer"
      ? [STOCK_DOCS.transfer, VAT_ACTIVITY, "перемещения", "перемещений"]
      : [STOCK_DOCS.consumption, "ПотреблениеДляДеятельности", "внутреннего потребления", "таких документов"];
  const meta = await conn.getMetadata();
  if (!meta.entities.get(set)?.properties.some((p) => p.name === field))
    return { note: `Налогообложение НДС ${of} в этой схеме не опубликовано — не заполняется.` };
  const last = (
    await conn.client.getCollection<ODataEntity>(
      `${set}${buildQuery({
        filter: `${cmp("Организация_Key", "eq", odataGuid(org))} and Posted eq true and DeletionMark eq false`,
        orderby: "Date desc",
        top: 1,
        select: ["Number", "Date", field],
      })}`,
    )
  ).value[0];
  const value = String(last?.[field] ?? "");
  if (!last || !value)
    return {
      note:
        `Налогообложение НДС ${of} («${field}») не заполнено: у организации нет проведённых ` +
        `${many}, откуда его взять. Проверьте документ в 1С.`,
    };
  return {
    value,
    note: `Налогообложение НДС «${value}» — как в последнем проведённом документе этого вида у организации № ${String(last["Number"])} от ${String(last["Date"]).slice(0, 10)}.`,
  };
}

/**
 * Строки складского документа УТ из позиций: одна сборка для создания и правки строк. Перемещение — с количеством
 * упаковок и серией в таблице «Серии» (статус 2, без него 1С очищает серии при записи); оприходование — с ценой и
 * суммой; списание — только количество. Пересчёт строится отдельно: у него учёт и факт.
 */
export function stockRows(
  kind: Exclude<StockKind, "inventory">,
  lines: ReadonlyArray<Packed<StockLine>>,
  /** Поля, одинаковые у всех строк: статья расходов внутреннего потребления. */
  common: Record<string, unknown> = {},
): { Товары: Array<Record<string, unknown>>; Серии?: Array<Record<string, unknown>> } {
  const Товары = lines.map((l, i) => ({
    LineNumber: i + 1,
    Номенклатура_Key: l.nomenclatureRef,
    ...characteristicField(l.characteristicRef),
    Количество: l.quantity,
    ...(kind === "transfer"
      ? {
          // Форма 1С показывает и правит количество упаковок; без упаковки оно равно количеству (так у всех
          // перемещений копии рабочей базы).
          ...packFields(l),
          ...(l.seriesRef ? SERIES_IN_TABLE : {}),
        }
      : {}),
    ...(kind === "consumption" ? packFields(l) : {}),
    ...common,
    ...(kind === "surplus" ? { Цена: l.price!, Сумма: round2(l.quantity * l.price!) } : {}),
  }));
  const series = kind === "transfer" ? lines.filter((l) => l.seriesRef) : [];
  return series.length
    ? {
        Товары,
        Серии: series.map((l, i) => ({
          LineNumber: i + 1,
          Номенклатура_Key: l.nomenclatureRef,
          ...characteristicField(l.characteristicRef),
          Серия_Key: l.seriesRef,
          Количество: l.quantity,
        })),
      }
    : { Товары };
}

/** Что 1С не сохранила из строк нового документа: серии и характеристики. */
export function rowsSavedNote(
  series: number,
  rows: ReadonlyArray<Record<string, unknown>>,
  created: ODataEntity,
): string | undefined {
  return (
    [seriesSavedNote(series, created), characteristicsSavedNote(rows, created), packsSavedNote(rows, created)]
      .filter(Boolean)
      .join(" ") || undefined
  );
}

/** Молчаливую потерю серий видно сразу: 1С возвращает записанный документ. */
export function seriesSavedNote(sent: number, saved: ODataEntity): string | undefined {
  const n = (saved["Серии"] as unknown[] | undefined)?.length ?? 0;
  return sent && n !== sent
    ? `1С сохранила серий ${n} из ${sent}. Проверьте документ в 1С, прежде чем проводить.`
    : undefined;
}

const DEPARTMENTS = "Catalog_СтруктураПредприятия";

/**
 * Подразделение оприходования и списания — аналитика доходов и расходов, заполнена в 95–98% документов копии рабочей
 * базы, но с подразделением склада совпадает у списаний лишь в трети случаев: не угадываем. Не указано — пусто, с
 * заметкой (решение владельца, 21.11.2026).
 */
async function departmentOf(
  conn: Connection,
  department: string | undefined,
): Promise<{ field: Record<string, string>; note?: string }> {
  if (!department)
    return {
      field: {},
      note:
        "Подразделение не указано — поле пустое; для аналитики доходов и расходов укажите department " +
        "(название, код или Ref_Key).",
    };
  const d = await resolveCatalogItem(conn, [DEPARTMENTS], "Подразделение", department);
  return { field: { Подразделение_Key: d.ref } };
}

export interface TransferInput {
  organization?: string | undefined;
  from: string;
  to: string;
  date?: string | undefined;
  status?: "Принято" | "Отгружено" | undefined;
  comment?: string | undefined;
  lines: StockLine[];
}

/** Перемещение: по умолчанию «Принято» — один документ, расход с отправителя и приход на получателя. */
export async function createTradeTransfer(
  conn: Connection,
  input: TransferInput,
  confirm: boolean,
): Promise<CallToolResult> {
  if (input.from === input.to)
    throw new InputError("Склад-отправитель и склад-получатель совпадают. Ничего не записано.");
  const series = input.lines.filter((l) => l.seriesRef);
  const notes = await stockLineNotes(conn, "transfer", input.lines);
  if (input.lines.some((l) => l.price))
    notes.push("Цена в перемещении Управления торговлей не указывается: 1С берёт себестоимость сама.");
  const org = await resolveOrgRef(conn, input.organization);
  const activity = await vatActivity(conn, org, "transfer");
  notes.push(activity.note);
  const converted = await convertUnits(conn, STOCK_DOCS.transfer, input.lines);
  notes.push(...converted.notes);
  const built = stockRows("transfer", converted.lines);
  const payload = {
    Date: await docDate(conn, input.date),
    Posted: false,
    Организация_Key: org,
    ...(activity.value ? { ПеремещениеПодДеятельность: activity.value } : {}),
    СкладОтправитель_Key: input.from,
    СкладПолучатель_Key: input.to,
    ХозяйственнаяОперация: "ПеремещениеТоваров",
    Статус: input.status ?? "Принято",
    ...(input.comment ? { Комментарий: input.comment } : {}),
    ...built,
  };
  return createCore(conn, STOCK_DOCS.transfer, payload, confirm, notes, (created) =>
    rowsSavedNote(series.length, built.Товары, created),
  );
}

export interface SurplusInput {
  organization?: string | undefined;
  department?: string | undefined;
  warehouse: string;
  priceKind: string;
  incomeItem: string;
  inventoryRef?: string | undefined;
  date?: string | undefined;
  comment?: string | undefined;
  lines: StockLine[];
}

/** Оприходование излишков: вид цены и статья доходов — обязательные, коннектор их не угадывает (решение владельца). */
export async function createTradeSurplus(
  conn: Connection,
  input: SurplusInput,
  confirm: boolean,
): Promise<CallToolResult> {
  refuseSeries(input.lines, "оприходовании");
  // В строках оприходования и списания единицы нет — convertUnits откажет с причиной.
  await convertUnits(conn, STOCK_DOCS.surplus, input.lines);
  const [kind, item, currency] = [
    await resolveCatalogItem(conn, ["Catalog_ВидыЦен"], "Вид цены", input.priceKind),
    await resolveCatalogItem(conn, [INCOME_ITEMS], "Статья доходов", input.incomeItem),
    await resolveCatalogItem(conn, ["Catalog_Валюты"], "Справочник «Валюты»", "643"),
  ];
  requirePrices(input.lines, kind.name ?? input.priceKind);
  const date = await docDate(conn, input.date);
  const department = await departmentOf(conn, input.department);
  const built = stockRows("surplus", input.lines);
  const payload = {
    Date: date,
    Posted: false,
    Организация_Key: await resolveOrgRef(conn, input.organization),
    ...department.field,
    Склад_Key: input.warehouse,
    ВидЦены_Key: kind.ref,
    СтатьяДоходов_Key: item.ref,
    Валюта_Key: currency.ref,
    ...(input.inventoryRef ? { ПересчетТоваров_Key: refGuid(input.inventoryRef) } : {}),
    ...(input.comment ? { Комментарий: input.comment } : {}),
    ...built,
  };
  const notes = [
    ...(department.note ? [department.note] : []),
    ...(input.inventoryRef
      ? await checkBasis(
          conn,
          STOCK_DOCS.inventory,
          refGuid(input.inventoryRef),
          { Склад_Key: input.warehouse },
          "inventoryRef",
          ["Склад_Key"],
        )
      : []),
    ...(await stockLineNotes(conn, "surplus", input.lines, SERIES_IN_1C)),
  ];
  return createCore(conn, STOCK_DOCS.surplus, payload, confirm, notes, (created) =>
    rowsSavedNote(0, built.Товары, created),
  );
}

/**
 * Цена каждой строки оприходования обязательна (решение владельца, 21.11.2026). Подстановка по виду цены дважды дала
 * находки ревью: цена в валюте и за упаковку уходила бы без пересчёта. Узнать цену — read.analytics.get_prices.
 */
function requirePrices(lines: readonly StockLine[], kindName: string): void {
  const missing = lines.map((l, i) => (l.price ? 0 : i + 1)).filter(Boolean);
  if (missing.length)
    throw new InputError(
      `Оприходование излишков: укажите price в строках ${missing.join(", ")} — коннектор цену не подставляет. ` +
        `Действующую цену вида «${kindName}» покажет read.analytics.get_prices; уточните её у пользователя. ` +
        "Ничего не записано.",
    );
}

export interface WriteoffInput {
  organization?: string | undefined;
  department?: string | undefined;
  warehouse: string;
  expenseItem: string;
  inventoryRef?: string | undefined;
  date?: string | undefined;
  comment?: string | undefined;
  lines: StockLine[];
}

/** Списание недостач: статья расходов обязательна; налогообложение НДС 1С заполняет сама по организации. */
export async function createTradeWriteoff(
  conn: Connection,
  input: WriteoffInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const item = await resolveCatalogItem(conn, [EXPENSE_ITEMS], "Статья расходов", input.expenseItem);
  refuseSeries(input.lines, "списании");
  await convertUnits(conn, STOCK_DOCS.writeoff, input.lines);
  const notes = await stockLineNotes(conn, "writeoff", input.lines, SERIES_IN_1C);
  if (input.lines.some((l) => l.price))
    notes.push("Цена в списании Управления торговлей не указывается: 1С списывает по себестоимости.");
  const department = await departmentOf(conn, input.department);
  if (department.note) notes.unshift(department.note);
  if (input.inventoryRef)
    notes.push(
      ...(await checkBasis(
        conn,
        STOCK_DOCS.inventory,
        refGuid(input.inventoryRef),
        { Склад_Key: input.warehouse },
        "inventoryRef",
        ["Склад_Key"],
      )),
    );
  const built = stockRows("writeoff", input.lines);
  const payload = {
    Date: await docDate(conn, input.date),
    Posted: false,
    Организация_Key: await resolveOrgRef(conn, input.organization),
    ...department.field,
    Склад_Key: input.warehouse,
    // Составное поле: тип рядом со значением, как у документов, созданных в 1С.
    СтатьяРасходов: item.ref,
    СтатьяРасходов_Type: `StandardODATA.${EXPENSE_ITEMS}`,
    ...(input.inventoryRef ? { ПересчетТоваров_Key: refGuid(input.inventoryRef) } : {}),
    ...(input.comment ? { Комментарий: input.comment } : {}),
    ...built,
  };
  return createCore(conn, STOCK_DOCS.writeoff, payload, confirm, notes, (created) =>
    rowsSavedNote(0, built.Товары, created),
  );
}

export interface ConsumptionInput {
  organization?: string | undefined;
  department?: string | undefined;
  warehouse: string;
  expenseItem: string;
  date?: string | undefined;
  comment?: string | undefined;
  lines: StockLine[];
}

/** Статья расходов строки внутреннего потребления; поле составное, тип рядом. */
const expenseField = (ref: string) => ({
  СтатьяРасходов: ref,
  СтатьяРасходов_Type: `StandardODATA.${EXPENSE_ITEMS}`,
});

/**
 * Внутреннее потребление («Списание товаров по требованию») — в УТ, КА и ERP вместо требования-накладной. Статья расходов
 * в форме 1С стоит в строке; здесь одна на документ. Виды запасов и ключи аналитики 1С заполняет при проведении.
 */
export async function createTradeConsumption(
  conn: Connection,
  input: ConsumptionInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const item = await resolveCatalogItem(conn, [EXPENSE_ITEMS], "Статья расходов", input.expenseItem);
  const org = await resolveOrgRef(conn, input.organization);
  const activity = await vatActivity(conn, org, "consumption");
  const department = await departmentOf(conn, input.department);
  const converted = await convertUnits(conn, STOCK_DOCS.consumption, input.lines);
  const built = stockRows("consumption", converted.lines, expenseField(item.ref));
  const notes = [
    ...converted.notes,
    ...(department.note ? [department.note] : []),
    activity.note,
    ...(await stockLineNotes(conn, "consumption", input.lines, SERIES_IN_1C)),
  ];
  const payload = {
    Date: await docDate(conn, input.date),
    Posted: false,
    Организация_Key: org,
    ...department.field,
    Склад_Key: input.warehouse,
    ХозяйственнаяОперация: "СписаниеТоваровПоТребованию",
    ...(activity.value ? { ПотреблениеДляДеятельности: activity.value } : {}),
    ...(input.comment ? { Комментарий: input.comment } : {}),
    ...built,
  };
  return createCore(conn, STOCK_DOCS.consumption, payload, confirm, notes, (created) =>
    rowsSavedNote(0, built.Товары, created),
  );
}

/** Статья и аналитика прежних строк — для новых при правке; разные в одном документе — не угадываем, чья она. */
export function consumptionExpense(rows: readonly Record<string, unknown>[]): Record<string, unknown> {
  const fields = ["СтатьяРасходов", "СтатьяРасходов_Type", "АналитикаРасходов", "АналитикаРасходов_Type"];
  const own = rows.map((r) => Object.fromEntries(fields.filter((f) => f in r).map((f) => [f, r[f]])));
  if (new Set(own.map((o) => JSON.stringify(o))).size > 1)
    throw new InputError(
      "В строках документа разные статьи расходов: какую поставить новой строке, не определить. Создайте отдельный " +
        "документ (write.warehouse.create_requisition). Ничего не записано.",
    );
  return own[0] ?? {};
}

export interface InventoryInput {
  organization?: string | undefined;
  warehouse: string;
  date?: string | undefined;
  comment?: string | undefined;
  lines: Array<{
    nomenclatureRef: string;
    characteristicRef?: string | undefined;
    factQuantity: number;
    accountingQuantity: number;
    price: number;
  }>;
}

/**
 * Пересчёт товаров: «Количество» — по учёту, «КоличествоФакт» — по факту (так в пересчётах, созданных в 1С).
 * Учёт и факт переданы — пересчёт выполнен: статус «Выполнено», учётные данные заполнены. Движений по складу нет.
 */
export async function createTradeInventory(
  conn: Connection,
  input: InventoryInput,
  confirm: boolean,
): Promise<CallToolResult> {
  // В КА 2.6 цен и сумм в пересчёте нет: пишем только то, что есть в схеме.
  const priced = (await conn.getMetadata()).entities
    .get(`${STOCK_DOCS.inventory}_Товары`)
    ?.properties.some((p) => p.name === "СуммаФакт");
  const payload = {
    Date: await docDate(conn, input.date),
    Posted: false,
    Склад_Key: input.warehouse,
    Статус: "Выполнено",
    УчетныеДанныеЗаполнены: true,
    ...(input.comment ? { Комментарий: input.comment } : {}),
    Товары: input.lines.map((l, i) => ({
      LineNumber: i + 1,
      Номенклатура_Key: l.nomenclatureRef,
      ...characteristicField(l.characteristicRef),
      Количество: l.accountingQuantity,
      КоличествоФакт: l.factQuantity,
      // Без упаковки — те же числа, как у всех пересчётов копии рабочей базы.
      КоличествоУпаковок: l.accountingQuantity,
      КоличествоУпаковокФакт: l.factQuantity,
      ...(l.price && priced
        ? {
            Цена: l.price,
            Сумма: round2(l.accountingQuantity * l.price),
            СуммаФакт: round2(l.factQuantity * l.price),
          }
        : {}),
    })),
  };
  const notes = input.organization
    ? ["У пересчёта товаров в Управлении торговлей нет организации: organization не используется."]
    : [];
  if (!priced && input.lines.some((l) => l.price))
    notes.push("В этой конфигурации у пересчёта товаров нет цен: price не используется.");
  notes.push(
    ...(await stockLineNotes(
      conn,
      "inventory",
      input.lines.map((l) => ({ ...l, quantity: l.factQuantity })),
      null,
    )),
  );
  return createCore(conn, STOCK_DOCS.inventory, payload, confirm, notes, (created) =>
    rowsSavedNote(0, payload.Товары, created),
  );
}

type Direction = "Receipt" | "Expense";
interface StockMove {
  warehouse: string;
  item: string;
  characteristic: string;
  direction: Direction;
  quantity: number;
}
const ref = (v: unknown) => {
  const s = String(v ?? "");
  return s && s !== EMPTY_REF ? s.toLowerCase() : "";
};
// Серия не в ключе: на копии рабочей базы регистр не хранит серию даже у документов с сериями.
const moveKey = (m: Omit<StockMove, "quantity">) =>
  `${m.direction} ${m.warehouse} ${m.item} ${m.characteristic}`;
const qty = (n: number) => Math.round(n * 1000);

/** Ожидаемые движения по строкам документа; undefined — статус, для которого ожидание неизвестно. */
export function expectedStockMoves(kind: StockKind, doc: ODataEntity): StockMove[] | undefined {
  const rows = (doc["Товары"] as ODataEntity[] | undefined) ?? [];
  const sides: Array<[Direction, string]> =
    kind === "surplus"
      ? [["Receipt", ref(doc["Склад_Key"])]]
      : kind === "writeoff" || kind === "consumption"
        ? [["Expense", ref(doc["Склад_Key"])]]
        : kind === "transfer"
          ? doc["Статус"] === "Принято"
            ? [
                ["Expense", ref(doc["СкладОтправитель_Key"])],
                ["Receipt", ref(doc["СкладПолучатель_Key"])],
              ]
            : doc["Статус"] === "Отгружено"
              ? [["Expense", ref(doc["СкладОтправитель_Key"])]]
              : []
          : [];
  if (kind === "transfer" && !sides.length) return undefined;
  return sides.flatMap(([direction, warehouse]) =>
    rows.map((r) => ({
      direction,
      warehouse,
      item: ref(r["Номенклатура_Key"]),
      characteristic: ref(r["Характеристика_Key"]),
      quantity: Number(r["Количество"] ?? 0),
    })),
  );
}

/** Сверка: по каждому складу, товару и направлению количество равно, лишних движений нет. */
export function compareStockMoves(
  expected: readonly StockMove[],
  records: readonly ODataEntity[],
): { matched: boolean; expected: number; found: number; mismatches: string[] } {
  const sum = (items: Array<[string, number]>) => {
    const m = new Map<string, number>();
    for (const [k, n] of items) m.set(k, (m.get(k) ?? 0) + qty(n));
    return m;
  };
  const want = sum(expected.map((e) => [moveKey(e), e.quantity]));
  const got = sum(
    records.map((r) => [
      moveKey({
        direction: r["RecordType"] === "Expense" ? "Expense" : "Receipt",
        warehouse: ref(r["Склад_Key"]),
        item: ref(r["Номенклатура_Key"]),
        characteristic: ref(r["Характеристика_Key"]),
      }),
      Number(r["ВНаличии"] ?? 0),
    ]),
  );
  const mismatches: string[] = [];
  for (const [k, n] of want) {
    const g = got.get(k);
    if (g === undefined) mismatches.push(`нет движения: ${k}`);
    else if (g !== n) mismatches.push(`${k}: в регистре ${g / 1000}, в документе ${n / 1000}`);
    got.delete(k);
  }
  for (const [k, n] of got) mismatches.push(`лишнее движение: ${k} — ${n / 1000}`);
  return { matched: !mismatches.length, expected: want.size, found: records.length, mismatches };
}

/** Какие флаги ордерной схемы склада касаются документа: сторона склада → поле флага и даты начала. */
const ORDER_SCHEME: Record<Exclude<StockKind, "inventory">, Array<[string, string]>> = {
  surplus: [["Склад_Key", "ПриОтраженииИзлишковНедостач"]],
  writeoff: [["Склад_Key", "ПриОтраженииИзлишковНедостач"]],
  consumption: [["Склад_Key", "ПриОтгрузке"]],
  transfer: [
    ["СкладОтправитель_Key", "ПриОтгрузке"],
    ["СкладПолучатель_Key", "ПриПоступлении"],
  ],
};

/**
 * Склады документа с ордерной схемой на его дату. При ордерной схеме «в наличии» меняет складской ордер, а не
 * распоряжение, и сверка по строкам ложно показала бы расхождение с советом отменить проведение (ревью выпуска 3).
 * На копии рабочей базы ордерных складов нет — поэтому не сверяем, а не угадываем движения. Схема без флагов — нет.
 */
async function orderSchemeWarehouses(
  conn: Connection,
  kind: Exclude<StockKind, "inventory">,
  doc: ODataEntity,
): Promise<string[]> {
  const out: string[] = [];
  for (const [side, f] of ORDER_SCHEME[kind])
    out.push(...(await orderedWarehouses(conn, [String(doc[side] ?? "")], f, String(doc["Date"] ?? ""))));
  return out;
}

/**
 * Какие из складов на дату работают по ордерной схеме для стороны f (ПриОтгрузке, ПриПоступлении,
 * ПриОтраженииИзлишковНедостач): названия в кавычках. Схема справочника без флага — ордерных нет.
 */
export async function orderedWarehouses(
  conn: Connection,
  refs: readonly string[],
  f: string,
  date: string,
): Promise<string[]> {
  const props = new Set(
    (await conn.getMetadata()).entities.get(WAREHOUSES)?.properties.map((p) => p.name) ?? [],
  );
  const flag = `ИспользоватьОрдернуюСхему${f}`;
  if (!props.has(flag)) return [];
  const since = `ДатаНачалаОрдернойСхемы${f}`;
  const day = date.slice(0, 10);
  const out: string[] = [];
  for (const ref of new Set(refs.map((r) => r.toLowerCase()))) {
    if (!ref || ref === EMPTY_REF) continue;
    const w = await conn.client.getEntity<ODataEntity>(
      `${WAREHOUSES}(${odataGuid(ref)})${buildQuery({ select: ["Description", flag, ...(props.has(since) ? [since] : [])] })}`,
    );
    const start = String(w[since] ?? "").slice(0, 10);
    if (w[flag] === true && (!start || start === "0001-01-01" || start <= day))
      out.push(`«${String(w["Description"] ?? ref)}»`);
  }
  return out;
}

async function stockRecords(conn: Connection, set: string, guid: string): Promise<ODataEntity[]> {
  try {
    const s = await conn.client.getEntity<ODataEntity>(
      `${STOCK_REGISTER}(Recorder='${guid}', Recorder_Type='StandardODATA.${set}')?$format=json`,
    );
    return ((s["RecordSet"] as ODataEntity[] | undefined) ?? []).filter((r) => r["Active"] !== false);
  } catch (e) {
    // Живая УТ 11.5: у документа без движений набора записей нет — 404, а не пустой набор.
    if (e instanceof ODataError && e.kind === "not_found") return [];
    throw e;
  }
}

/**
 * Проверка проведения складского документа УТ по регистру «Товары на складах». undefined — не складской документ УТ
 * (проверяют другие). Пересчёт движений не делает — только пояснение, проверено состояние документа.
 */
export async function verifyStockMovements(
  conn: Connection,
  entitySet: string,
  docRef: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  const kind = (Object.keys(STOCK_DOCS) as StockKind[]).find((k) => STOCK_DOCS[k] === entitySet);
  // Как у сборщика: только база без регистра бухгалтерии; в КА и ERP — проводки, как раньше.
  if (!kind || !(await tradeStockSet(conn, kind))) return undefined;
  if (kind === "inventory")
    return { movementsNote: "Пересчёт товаров не делает движений по складу: проверено состояние документа." };
  const guid = refGuid(docRef);
  try {
    const records = await stockRecords(conn, entitySet, guid);
    let expected: StockMove[] | undefined = [];
    if (post) {
      const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(${odataGuid(guid)})?$format=json`);
      const ordered = await orderSchemeWarehouses(conn, kind, doc);
      if (ordered.length)
        return {
          movementsNote:
            `Склад с ордерной схемой (${ordered.join(", ")}): товар в наличии меняют складские ордера, а не этот ` +
            "документ — сверка движений не выполнялась. Проверено состояние документа.",
          movements: { register: STOCK_REGISTER, found: records.length },
        };
      expected = expectedStockMoves(kind, doc);
      if (!expected)
        return {
          movementsNote: `Статус перемещения «${String(doc["Статус"])}»: какие движения ждать, коннектор не знает — сверка не выполнялась.`,
          movements: { register: STOCK_REGISTER, found: records.length },
        };
    }
    const check = compareStockMoves(expected, records);
    return {
      movementsVerified: check.matched,
      movements: {
        register: STOCK_REGISTER,
        expected: check.expected,
        found: check.found,
        ...(check.mismatches.length ? { mismatches: check.mismatches.slice(0, 20) } : {}),
      },
      ...(check.matched
        ? {}
        : {
            verified: false,
            note: post
              ? "Документ проведён, но движения по складу не совпали со строками. Проверьте документ в 1С; отменить " +
                "проведение — write.document.post_document с post=false."
              : "Проведение отменено, но в регистре «Товары на складах» остались движения документа. Проверьте его в 1С.",
          }),
    };
  } catch (e) {
    return {
      movementsVerified: false,
      verified: false,
      note:
        `Действие выполнено, но движения по складу прочитать не удалось (${e instanceof Error ? e.message : String(e)}). ` +
        "Проверьте документ в 1С, прежде чем повторять.",
    };
  }
}
