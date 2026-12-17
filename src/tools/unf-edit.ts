import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { unfRetail } from "../odata/configuration.js";
import { odataGuid, refGuid } from "../odata/query.js";
import { fail } from "./_shared.js";
import { rowsCheck } from "./trade-edit.js";
import {
  SPEC,
  STOCK_SPEC,
  unfGoodsRows,
  unfStockRows,
  unfWarehouse,
  type Spec,
  type UnfGoodsLine,
  type UnfStockKind,
} from "./unf-sales.js";
import { UNF_MONEY_OPS, UNF_MONEY_SETS } from "./unf-money.js";
import { createCore, docDate, patchLinesOrPreview, patchOrPreview, stripForCopy } from "./write.js";

/**
 * Правка, копия и поля шапки документов Розницы и УНФ, которые создаёт коннектор: накладные, заказы и счета
 * (строки «Запасы» — той же сборкой, что при создании), складские документы и деньги (только копия и поля шапки).
 * Только непроведённые: правка проведённого меняла бы движения. Сумму документа 1С пересчитывает при записи.
 */

type Row = Record<string, unknown>;
export type UnfEditTarget =
  { kind: "goods"; spec: Spec } | { kind: "stock"; stock: UnfStockKind } | { kind: "money" };

/** Документ Розницы, который правят эти инструменты; undefined — другая конфигурация или другой документ. */
export async function unfEditTarget(conn: Connection, entitySet: string): Promise<UnfEditTarget | undefined> {
  // Имена этих документов есть только в Рознице и УНФ: в Бухгалтерии и УТ проверка конфигурации не запрашивается.
  const spec = Object.values(SPEC).find((s) => s.set === entitySet);
  const stock = (Object.keys(STOCK_SPEC) as UnfStockKind[]).find((k) => STOCK_SPEC[k].set === entitySet);
  if (!spec && !stock && !UNF_MONEY_SETS.has(entitySet)) return undefined;
  if (!(await unfRetail(conn))) return undefined;
  if (spec) return { kind: "goods", spec };
  if (stock) return { kind: "stock", stock };
  return { kind: "money" };
}

const POSTED =
  "Документ проведён. Сначала отмените проведение (write.document.post_document с post=false), затем меняйте его. " +
  "Ничего не записано.";
const NO_LINES_MONEY =
  "У денежного документа Розницы строк товаров нет; сумму меняют новым документом (write.money.create_*). " +
  "Ничего не записано.";
const INVENTORY_LINES =
  "Строки инвентаризации (учёт и факт) этими инструментами не правятся: создайте новую инвентаризацию " +
  "(write.warehouse.create_inventory), а эту пометьте на удаление. Ничего не записано.";

/**
 * Вид операции документа, который коннектор сам не создаёт (розничная выручка по отчёту о продажах, приём на
 * комиссию…), — отказ: копия розничной выручки на живой rtl не провелась (17.12.2026), чеки и смены — отказ по
 * решению владельца.
 */
function operationRefusal(entitySet: string, target: UnfEditTarget, doc: ODataEntity): string | undefined {
  const op = doc["ВидОперации"];
  let allowed: Set<unknown> | undefined;
  if (target.kind === "money") allowed = UNF_MONEY_OPS;
  else if (target.kind === "stock")
    allowed = STOCK_SPEC[target.stock].operation ? new Set([STOCK_SPEC[target.stock].operation]) : undefined;
  else {
    const ops = Object.values(SPEC)
      .filter((s) => s.set === entitySet)
      .map((s) => s.operation);
    allowed = ops.includes(undefined) ? undefined : new Set(ops);
  }
  if (!allowed || op === undefined || allowed.has(op)) return undefined;
  return (
    `Вид операции «${String(op)}» коннектор в Рознице не создаёт и не правит (поддержаны: ` +
    `${[...allowed].join(", ")}). Ничего не записано.`
  );
}

const rowsOf = (doc: ODataEntity, section: string) => (doc[section] as Row[] | undefined) ?? [];
const renumber = (rows: Row[]) => rows.map((r, i) => ({ ...r, LineNumber: String(i + 1) }));

async function readDoc(conn: Connection, entitySet: string, ref: string): Promise<ODataEntity> {
  return conn.client.getEntity<ODataEntity>(`${entitySet}(${odataGuid(refGuid(ref))})?$format=json`);
}

/** Строка общих инструментов правки (сумма, количество, цена, ставка; счета — Бухгалтерии). */
export interface UnfEditLine {
  nomenclatureRef: string;
  quantity: number;
  price: number;
  vatRate: string;
  content?: string | undefined;
  seriesRef?: string | undefined;
  incomeAccount?: unknown;
  expenseAccount?: unknown;
}

/** Строки «Запасы» для документа Розницы или текст отказа. */
async function buildRows(
  conn: Connection,
  target: UnfEditTarget,
  doc: ODataEntity,
  lines: readonly UnfEditLine[],
): Promise<Row[] | string> {
  if (target.kind === "money") return NO_LINES_MONEY;
  if (target.kind === "stock" && target.stock === "inventory") return INVENTORY_LINES;
  const extra = lines.flatMap((l) =>
    (["seriesRef", "incomeAccount", "expenseAccount"] as const).filter((k) => l[k] !== undefined),
  );
  if (extra.length)
    return `В Рознице и УНФ у строки нет того, что задают ${[...new Set(extra)].join(", ")}: уберите их. Ничего не записано.`;
  if (target.kind === "stock")
    return unfStockRows(
      conn,
      target.stock,
      lines.map((l) => ({ nomenclatureRef: l.nomenclatureRef, quantity: l.quantity, price: l.price })),
    );
  return unfGoodsRows(conn, target.spec, lines as UnfGoodsLine[], doc["СуммаВключаетНДС"] === true);
}

/** Замена всех строк «Запасы». */
export async function replaceUnfLines(
  conn: Connection,
  entitySet: string,
  target: UnfEditTarget,
  ref: string,
  lines: readonly UnfEditLine[],
  confirm: boolean,
): Promise<CallToolResult> {
  if (target.kind === "money") return fail(NO_LINES_MONEY);
  const doc = await readDoc(conn, entitySet, ref);
  if (doc["Posted"] === true) return fail(POSTED);
  const opRefusal = operationRefusal(entitySet, target, doc);
  if (opRefusal) return fail(opRefusal);
  const built = await buildRows(conn, target, doc, lines);
  if (typeof built === "string") return fail(built);
  const rows = inheritRowFields(rowsOf(doc, "Запасы"), built);
  if (typeof rows === "string") return fail(rows);
  const result = await patchOrPreview(conn, entitySet, ref, { Запасы: rows }, confirm);
  return rowsCheck(conn, entitySet, ref, rows, result, "Запасы");
}

/** Поля строки, которых нет у общих инструментов правки: при замене строк они не должны теряться молча. */
const KEPT_ROW_FIELDS = [
  "Характеристика_Key",
  "НомерГТД_Key",
  "СтранаПроисхождения_Key",
  "Партия_Key",
] as const;
const itemOf = (r: Row) => String(r["Номенклатура_Key"] ?? r["Номенклатура"] ?? "").toLowerCase();
const filled = (v: unknown) => typeof v === "string" && v !== "" && !/^0{8}-0{4}-0{4}-0{4}-0{12}$/.test(v);

/**
 * Замена строк сохраняет характеристику, ГТД, страну и партию прежней строки, если позиция была в документе одной
 * строкой и в новом наборе тоже одна (как в Бухгалтерии — по однозначной позиции). Иначе — отказ: чью
 * характеристику взять, не определить (ревью 17.12.2026: замена теряла их без предупреждения).
 */
function inheritRowFields(before: readonly Row[], built: Row[]): Row[] | string {
  const count = (rows: readonly Row[], item: string) => rows.filter((r) => itemOf(r) === item).length;
  const out = built.map((r) => ({ ...r }));
  for (const old of before) {
    const kept = KEPT_ROW_FIELDS.filter((k) => filled(old[k]));
    if (!kept.length) continue;
    const item = itemOf(old);
    const fresh = out.filter((r) => itemOf(r) === item);
    if (!fresh.length) continue;
    if (count(before, item) !== 1 || fresh.length !== 1)
      return (
        `У позиции в строке ${String(old["LineNumber"])} заданы ${kept.join(", ")}, а сама позиция встречается в ` +
        "документе или в новом наборе несколько раз: какой строке их передать, не определить. Меняйте строки " +
        "по одной (write.document.add_document_line, remove_document_line). Ничего не записано."
      );
    for (const k of kept) if (!filled(fresh[0]![k])) fresh[0]![k] = old[k];
  }
  return out;
}

/** Добавление строки: прежние строки остаются со всеми полями, которые заполнила 1С. */
export async function addUnfLine(
  conn: Connection,
  entitySet: string,
  target: UnfEditTarget,
  ref: string,
  line: UnfEditLine,
  confirm: boolean,
): Promise<CallToolResult> {
  if (target.kind === "money") return fail(NO_LINES_MONEY);
  const doc = await readDoc(conn, entitySet, ref);
  if (doc["Posted"] === true) return fail(POSTED);
  const opRefusal = operationRefusal(entitySet, target, doc);
  if (opRefusal) return fail(opRefusal);
  const built = await buildRows(conn, target, doc, [line]);
  if (typeof built === "string") return fail(built);
  const before = rowsOf(doc, "Запасы");
  const rows = renumber([...before, ...built]);
  const result = await patchLinesOrPreview(conn, entitySet, ref, { Запасы: rows }, confirm, {
    section: "Запасы",
    before: before.length,
    expected: before.length + 1,
  });
  return rowsCheck(conn, entitySet, ref, rows, result, "Запасы");
}

/** Удаление строки по номеру; последнюю строку не удаляет. */
export async function removeUnfLine(
  conn: Connection,
  entitySet: string,
  target: UnfEditTarget,
  ref: string,
  lineNumber: number,
  confirm: boolean,
): Promise<CallToolResult> {
  if (target.kind === "money") return fail(NO_LINES_MONEY);
  if (target.kind === "stock" && target.stock === "inventory") return fail(INVENTORY_LINES);
  const doc = await readDoc(conn, entitySet, ref);
  if (doc["Posted"] === true) return fail(POSTED);
  const opRefusal = operationRefusal(entitySet, target, doc);
  if (opRefusal) return fail(opRefusal);
  const rows = rowsOf(doc, "Запасы");
  if (lineNumber > rows.length) return fail(`В документе всего ${rows.length} строк(и). Ничего не записано.`);
  const kept = renumber(rows.filter((_, i) => i + 1 !== lineNumber));
  if (!kept.length)
    return fail(
      "Нельзя удалить последнюю строку — в документе должна остаться хотя бы одна позиция. Ничего не записано.",
    );
  const result = await patchLinesOrPreview(conn, entitySet, ref, { Запасы: kept }, confirm, {
    section: "Запасы",
    before: rows.length,
    expected: kept.length,
  });
  return rowsCheck(conn, entitySet, ref, kept, result, "Запасы");
}

/** Поля шапки, которые можно менять (update_entity) и задавать копии (copy_document). */
const COMMON = ["Комментарий", "Date", "Ответственный_Key"] as const;
function editable(target: UnfEditTarget): Set<string> {
  if (target.kind === "money") return new Set([...COMMON, "НазначениеПлатежа", "Основание"]);
  if (target.kind === "stock")
    return new Set([
      ...COMMON,
      "СтруктурнаяЕдиница_Key",
      ...(target.stock === "transfer" ? ["СтруктурнаяЕдиницаПолучатель_Key"] : []),
    ]);
  const s = target.spec;
  return new Set([
    ...COMMON,
    ...(s.warehouseField ? [s.warehouseField] : []),
    ...(s.dueField ? [s.dueField] : []),
    ...(s.set === SPEC.supplierInvoice.set ? ["НомерВходящегоДокумента", "ДатаВходящегоДокумента"] : []),
  ]);
}
const WAREHOUSE_FIELDS = new Set([
  "СтруктурнаяЕдиница_Key",
  "СтруктурнаяЕдиницаПолучатель_Key",
  "СтруктурнаяЕдиницаРезерв_Key",
]);

/** Поля вне белого списка и склады, которые не склады, — отказ текстом. */
async function fieldsRefusal(
  conn: Connection,
  target: UnfEditTarget,
  fields: Record<string, unknown>,
): Promise<string | undefined> {
  const allowed = editable(target);
  const bad = Object.keys(fields).filter((k) => !allowed.has(k));
  if (bad.length)
    return (
      `Поля ${bad.join(", ")} в этом документе Розницы коннектор не меняет: хозяйственную операцию, договор, ` +
      `расчёты и суммы 1С связывает сама. Можно: ${[...allowed].join(", ")}; строки — инструментами строк документа. ` +
      "Ничего не записано."
    );
  for (const [k, v] of Object.entries(fields))
    if (WAREHOUSE_FIELDS.has(k)) {
      try {
        await unfWarehouse(conn, String(v ?? ""));
      } catch (e) {
        return `${k}: ${e instanceof Error ? e.message : String(e)}`;
      }
    }
  return undefined;
}

/** Изменение полей шапки по белому списку, только у непроведённого документа. */
export async function updateUnfFields(
  conn: Connection,
  entitySet: string,
  target: UnfEditTarget,
  ref: string,
  fields: Record<string, unknown>,
  confirm: boolean,
): Promise<CallToolResult> {
  const refusal = await fieldsRefusal(conn, target, fields);
  if (refusal) return fail(refusal);
  const doc = await readDoc(conn, entitySet, ref);
  if (doc["Posted"] === true) return fail(POSTED);
  const opRefusal = operationRefusal(entitySet, target, doc);
  if (opRefusal) return fail(opRefusal);
  return patchOrPreview(conn, entitySet, ref, fields, confirm);
}

/**
 * Поля, которые копия не берёт у образца: основание и заказ (новый документ по тому же заказу или накладной задвоил
 * бы его), состояние заказа, штрихкоды упаковок, автор, номер чека и смены ККМ.
 */
const NOT_COPIED = new Set([
  "ДокументОснование",
  "ДокументОснование_Type",
  "Заказ",
  "Заказ_Type",
  "СостояниеЗаказа",
  "СостояниеЗаказа_Type",
  "ДатаИзменения",
  "ШтрихкодыУпаковок",
  "Автор_Key",
  "НомерЧекаККМ",
  "НомерСменыККМ",
]);
const NOT_COPIED_ROW = new Set(["Заказ", "Заказ_Type", "ДокументПоступления", "ДокументПоступления_Type"]);
const ROW_EDITABLE = new Set(["Количество", "Цена"]);

export interface UnfCopyInput {
  date?: string | undefined;
  fields?: Record<string, unknown> | undefined;
  lines?: Array<{ lineNumber: number; fields: Record<string, unknown> }> | undefined;
}

/** Процент ставки НДС строки по элементу справочника. */
async function vatPercents(conn: Connection, rows: readonly Row[]): Promise<Map<string, number>> {
  const keys = [...new Set(rows.map((r) => String(r["СтавкаНДС_Key"] ?? "")).filter(Boolean))];
  const out = new Map<string, number>();
  for (const k of keys) {
    const r = await conn.client.getEntity<ODataEntity>(
      `Catalog_СтавкиНДС(${odataGuid(k)})?$format=json&$select=Ref_Key,Ставка`,
    );
    out.set(k, Number(r["Ставка"] ?? 0));
  }
  return out;
}

const money = (n: number): number => Math.round(n * 100) / 100;

/** Копия документа Розницы: непроведённая, без основания и заказа, с новым номером и датой. */
export async function copyUnfDocument(
  conn: Connection,
  entitySet: string,
  target: UnfEditTarget,
  ref: string,
  input: UnfCopyInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const refusal = await fieldsRefusal(conn, target, input.fields ?? {});
  if (refusal) return fail(refusal);
  if (input.lines?.length) {
    if (target.kind === "money") return fail(NO_LINES_MONEY);
    if (target.kind === "stock" && target.stock === "inventory") return fail(INVENTORY_LINES);
    const badRow = input.lines.flatMap((l) => Object.keys(l.fields).filter((k) => !ROW_EDITABLE.has(k)));
    if (badRow.length)
      return fail(
        `Поля строк ${[...new Set(badRow)].join(", ")} в копии не меняются: можно ${[...ROW_EDITABLE].join(", ")}. ` +
          "Ничего не записано.",
      );
  }
  const original = await readDoc(conn, entitySet, ref);
  const opRefusal = operationRefusal(entitySet, target, original);
  if (opRefusal) return fail(opRefusal);
  const source = stripForCopy(original);
  const payload: Row = {};
  for (const [k, v] of Object.entries(source)) if (!NOT_COPIED.has(k)) payload[k] = v;
  const date = await docDate(conn, input.date);
  const day = `${date.slice(0, 10)}T00:00:00`;
  const notes: string[] = [];
  if (target.kind !== "money") {
    const rows = rowsOf(source, "Запасы").map((r) =>
      Object.fromEntries(Object.entries(r).filter(([k]) => !NOT_COPIED_ROW.has(k))),
    );
    const vat = target.kind === "goods" && input.lines?.length ? await vatPercents(conn, rows) : undefined;
    for (const l of input.lines ?? []) {
      const row = rows[l.lineNumber - 1];
      if (!row) return fail(`В документе-образце нет строки ${l.lineNumber}. Ничего не записано.`);
      Object.assign(row, l.fields);
      if (!("Сумма" in row)) continue;
      const sum = money(Number(row["Количество"] ?? 0) * Number(row["Цена"] ?? 0));
      row["Сумма"] = sum;
      if (vat) {
        const pct = vat.get(String(row["СтавкаНДС_Key"] ?? "")) ?? 0;
        const inc = source["СуммаВключаетНДС"] === true;
        const tax = pct ? money(inc ? (sum * pct) / (100 + pct) : (sum * pct) / 100) : 0;
        row["СуммаНДС"] = tax;
        row["Всего"] = inc ? sum : money(sum + tax);
      }
      // Автоматическая скидка образца к новой цене не относится: 1С пересчитает скидки при записи.
      delete row["ПроцентАвтоматическойСкидки"];
      delete row["СуммаАвтоматическойСкидки"];
    }
    const due = target.kind === "goods" ? target.spec.dueField : undefined;
    if (due) for (const r of rows) if (due in r) r[due] = day;
    payload["Запасы"] = rows;
  } else
    notes.push(
      "Расшифровка платежа скопирована как в образце (договор и документ расчётов): проверьте, что оплата по этому " +
        "документу ещё нужна.",
    );
  if (target.kind === "goods" && target.spec.dueField) payload[target.spec.dueField] = day;
  payload["Date"] = date;
  payload["Posted"] = false;
  Object.assign(payload, input.fields ?? {});
  notes.push(
    "Копия — без основания и заказа образца; сумму документа, скидки и хозяйственную операцию 1С заполнит при записи; " +
      "копия непроведённая — провести: write.document.post_document.",
  );
  return createCore(conn, entitySet, payload, confirm, notes);
}
