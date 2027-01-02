import { currencyField, currencySplit, type CurrencySplit } from "../odata/doc-currency.js";
import { traits } from "./traits.js";
import { requireEntity } from "../odata/publication.js";
import { accountPrefixes } from "../config/accounting.js";
import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import { ok, fail, guard, databaseField, organizationField, dateField } from "./_shared.js";
import { and, cmp, odataGuid } from "../odata/query.js";
import { CATALOGS, DOC_FIELDS, DOCUMENTS, UNF_MONEY, resolveEntity } from "../config/mapping.js";
import {
  balanceByAccounts,
  resolveAccounts,
  resolveNames,
  num,
  turnoversByAccounts,
  BALANCE_AND_TURNOVERS,
  GUID_RE,
  EMPTY_GUID,
  REGISTER_RECORDS,
  accountLookupKey,
  accountsByRef,
  fetchRegistrarPostings,
  readDocumentHeader,
  requireDocumentEntity,
  type Account,
  type PostingsSource,
} from "../odata/accounting.js";
import { resolveOrganization } from "../odata/orgs.js";
import {
  aggregateStock,
  hasSubcontoTypes,
  loadItemGroups,
  nomenclatureSet,
  readAllItems,
  readItemAttributes,
  selectByItem,
  selectionNotes,
  warehouseNames,
  type StockLine,
} from "../odata/inventory.js";
import { InputError } from "../errors.js";
import { stockInsteadOfAccounts } from "../odata/stock.js";
import { readTradeCost, readUnfCost, tradeCostAvailable, preliminaryCloseNote } from "../odata/trade-cost.js";
import { tradeAccounting, unfRetail } from "../odata/configuration.js";
import { RETAIL_NOT_INCLUDED } from "./sales.js";
import { callPageStart } from "../odata/call-context.js";
import {
  collectDocuments,
  emptyMeta,
  addMeta,
  fetchAllForAggregation,
  type ScanMeta,
} from "../odata/aggregate.js";
import { UNF_SALES_REGISTER, turnoversPath } from "../odata/item-sales.js";
import {
  getSalesResultSchema,
  getCashflowResultSchema,
  getInventoryResultSchema,
  getAccountTurnoverResultSchema,
  getDocumentPostingsResultSchema,
} from "../schemas/output.js";
import type { ODataEntity } from "../types/odata.js";

// Деньги копим в целых копейках (float-сложение тысяч сумм даёт дрейф).
const toCents = (v: unknown): number => Math.round(num(v) * 100);
const fromCents = (c: number): number => Math.round(c) / 100;

/**
 * Суммирует СуммаДокумента по проведённым документам за период (+орг). Через
 * collectDocuments: полная выборка с авто-чанкингом и громким переполнением
 * (раньше стояло под общим maxRows=1000 → годовые итоги занижались).
 */
async function sumDocuments(
  conn: Connection,
  docKeys: readonly string[],
  from: string,
  to: string,
  orgKey: string | undefined,
): Promise<{ docs: DocSum[]; usedSets: string[]; meta: ScanMeta }> {
  const available = await conn.available();
  const baseFilter =
    and(
      orgKey ? cmp(DOC_FIELDS.organization, "eq", odataGuid(orgKey)) : undefined,
      cmp(DOC_FIELDS.posted, "eq", "true"),
    ) || undefined;
  const docs: DocSum[] = [];
  const usedSets: string[] = [];
  let meta = emptyMeta();
  const { entities } = await conn.getMetadata();

  for (const key of docKeys) {
    const set = resolveEntity([key], available);
    if (!set) continue;
    usedSets.push(set);
    const currency = currencyField(new Set(entities.get(set)?.properties.map((p) => p.name)));
    const { rows, meta: m } = await collectDocuments(conn, set, {
      baseFilter,
      dateField: DOC_FIELDS.date,
      from,
      to,
      select: [DOC_FIELDS.date, DOC_FIELDS.amount, ...(currency ? [currency] : [])],
    });
    meta = addMeta(meta, m);
    docs.push(
      ...rows.map((r) => ({
        set,
        cents: toCents(r[DOC_FIELDS.amount]),
        currency: currency && r[currency],
      })),
    );
  }
  return { docs, usedSets, meta };
}

interface DocSum {
  set: string;
  cents: number;
  currency: unknown;
}

/** Итог и суммы по видам документов в основной валюте. */
function totalsOf(
  r: { docs: readonly DocSum[]; usedSets: readonly string[] },
  split: CurrencySplit,
  isIn: boolean,
): { totalCents: number; perSet: Record<string, number> } {
  const bySet = new Map(r.usedSets.map((s) => [s, 0]));
  for (const d of r.docs)
    if (split.main(d.currency, { cents: d.cents, isIn })) bySet.set(d.set, bySet.get(d.set)! + d.cents);
  return {
    totalCents: [...bySet.values()].reduce((a, c) => a + c, 0),
    perSet: Object.fromEntries([...bySet].map(([s, c]) => [s, fromCents(c)])),
  };
}

/** Код счёта или префикс: «51», «60», «90.01», «90.01.1», забалансовые «МЦ.04», «001». */
const ACCOUNT_CODE_RE = /^[0-9A-Za-zА-Яа-яЁё]+(\.[0-9A-Za-zА-Яа-яЁё]+)*$/;

/** Сальдо/обороты ОСВ в целых копейках. */
export interface TurnoverCents {
  openingDr: number;
  openingCr: number;
  turnoverDr: number;
  turnoverCr: number;
  closingDr: number;
  closingCr: number;
}

const zeroTurnover = (): TurnoverCents => ({
  openingDr: 0,
  openingCr: 0,
  turnoverDr: 0,
  turnoverCr: 0,
  closingDr: 0,
  closingCr: 0,
});

const turnoverToRub = (t: TurnoverCents) => ({
  openingDebit: fromCents(t.openingDr),
  openingCredit: fromCents(t.openingCr),
  debitTurnover: fromCents(t.turnoverDr),
  creditTurnover: fromCents(t.turnoverCr),
  closingDebit: fromCents(t.closingDr),
  closingCredit: fromCents(t.closingCr),
});

/**
 * Сворачивает строки «Остатков и оборотов» в ОСВ: итог и разбивка по субсчетам.
 * Dr и Cr копятся РАЗДЕЛЬНО по строкам (строка = счёт × измерения × субконто) —
 * это развёрнутое сальдо, как в стандартной ОСВ по счёту с аналитикой.
 * Всё в целых копейках — без float-дрейфа.
 */
export function aggregateAccountTurnover(
  rows: readonly ODataEntity[],
  accounts: readonly Account[],
): {
  total: TurnoverCents;
  byAccount: Array<{ account: Account; sums: TurnoverCents }>;
  consistent: boolean;
} {
  const f = BALANCE_AND_TURNOVERS.fields;
  const total = zeroTurnover();
  const per = new Map<string, TurnoverCents>();
  for (const r of rows) {
    const key = String(r["Account_Key"] ?? "");
    const acc = per.get(key) ?? zeroTurnover();
    const add = (k: keyof TurnoverCents, field: string): void => {
      const c = toCents(r[field]);
      acc[k] += c;
      total[k] += c;
    };
    add("openingDr", f.openingDr);
    add("openingCr", f.openingCr);
    add("turnoverDr", f.turnoverDr);
    add("turnoverCr", f.turnoverCr);
    add("closingDr", f.closingDr);
    add("closingCr", f.closingCr);
    per.set(key, acc);
  }
  // Субсчета — в порядке плана счетов; без движений и остатков не показываем.
  const byAccount = accounts
    .filter((a) => per.has(a.key))
    .map((a) => ({ account: a, sums: per.get(a.key)! }));
  // Контроль: Сн + ОбДт − ОбКт = Ск (в копейках, по сальдо «Дт − Кт»).
  const consistent =
    total.openingDr - total.openingCr + total.turnoverDr - total.turnoverCr ===
    total.closingDr - total.closingCr;
  return { total, byAccount, consistent };
}

/**
 * Отрицательная сумма в колонке Дт или Кт — не ошибка расчёта: 1С отдаёт развёрнутое сальдо по
 * аналитике, и по отдельным субконто бывает «красное» (сторно) сальдо. Поясняем это в ответе и
 * даём чистое сальдо (Дт − Кт), которое всегда сходится с оборотами.
 */
export function redBalanceNote(t: TurnoverCents): { note?: string } {
  const negative = [t.openingDr, t.openingCr, t.closingDr, t.closingCr].some((c) => c < 0);
  if (!negative) return {};
  const net = (t.closingDr - t.closingCr) / 100;
  return {
    note:
      "Отрицательное значение в колонке Дт/Кт — «красное» сальдо по отдельным аналитикам (1С отдаёт " +
      `сальдо развёрнутым по субконто), а не ошибка. Чистое сальдо на конец (Дт − Кт): ${net.toFixed(2)} ` +
      "(closingNet); с оборотами оно сходится (consistent).",
  };
}

// ─── Проводки документа ───────────────────────────────────────────────────────

/**
 * Строгое число из поля записи регистра: отсутствие/null/не-число — ошибка
 * (с ИМЕНЕМ поля, без значения), а не молчаливый 0.
 */
function strictNumber(v: unknown, field: string, row: number): number {
  if (typeof v === "number" && Number.isFinite(v)) return v;
  if (typeof v === "string" && v.trim() !== "" && Number.isFinite(Number(v))) return Number(v);
  throw new Error(`Поле ${field} (строка #${row}) отсутствует или не является числом.`);
}

/** Необязательное число: поля нет в строке — undefined; есть, но не число — ошибка. */
function optionalNumber(r: ODataEntity, field: string, row: number): number | undefined {
  const v = r[field];
  if (v === undefined || v === null) return undefined;
  return strictNumber(v, field, row);
}

/** GUID-поле, где пустая ссылка = «нет значения». */
function refOrUndefined(v: unknown): string | undefined {
  return typeof v === "string" && v !== "" && v !== EMPTY_GUID ? v : undefined;
}

export interface PostingDimension {
  index: number;
  type?: string;
  ref?: string;
  value?: string;
}

/**
 * Что известно об аналитике (субконто) стороны проводки (#49):
 * present — есть значения; empty — субконто подтверждённо пусты (поля вернулись пустыми или у
 * счёта нет такого субконто по плану счетов);
 * not_in_schema — в $metadata регистра нет полей ExtDimension этой стороны (аналитику не установить);
 * not_returned — поля объявлены, но 1С не вернула значения (null/нет в ответе) — не то же, что «пусто».
 */
export type DimensionsStatus = "present" | "empty" | "not_in_schema" | "not_returned";

export interface PostingSide {
  accountCode: string;
  accountName: string;
  accountRef: string;
  dimensions?: PostingDimension[];
  dimensionsStatus: DimensionsStatus;
  divisionRef?: string;
}

export interface Posting {
  period: string;
  lineNumber?: number;
  active?: boolean;
  debit: PostingSide | null;
  credit: PostingSide | null;
  amount: number;
  quantityDebit?: number;
  quantityCredit?: number;
  currencyAmountDebit?: number;
  currencyAmountCredit?: number;
  organizationRef?: string;
  content?: string;
}

const GUIDISH = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;

function dimensionsOf(
  r: ODataEntity,
  source: PostingsSource,
  side: "Dr" | "Cr",
): { dimensions: PostingDimension[]; status: DimensionsStatus } {
  const out: PostingDimension[] = [];
  let declared = 0;
  let returned = 0;
  for (const d of source.extDimensions) {
    if (d.side !== side) continue;
    declared += 1;
    const v = r[d.field];
    if (v === undefined || v === null) continue;
    returned += 1;
    if (v === "" || v === EMPTY_GUID) continue;
    const t = d.typeField ? r[d.typeField] : undefined;
    const type = typeof t === "string" && t ? t.slice(t.lastIndexOf(".") + 1) : undefined;
    const s = String(v);
    out.push({ index: d.index, ...(type ? { type } : {}), ...(GUIDISH.test(s) ? { ref: s } : { value: s }) });
  }
  const status: DimensionsStatus =
    out.length > 0 ? "present" : declared === 0 ? "not_in_schema" : returned === 0 ? "not_returned" : "empty";
  return { dimensions: out, status };
}

/**
 * Сворачивает записи регистра одного регистратора в проводки, итоги и
 * корреспонденции. Деньги — в целых копейках. Итоги и byCorrespondence — только
 * по активным записям (неактивные в 1С не влияют на обороты); в postings — все.
 * Сторона с пустым счётом (забалансовые проводки) — null и не идёт в итог стороны.
 */
export function aggregateDocumentPostings(
  rows: readonly ODataEntity[],
  accounts: ReadonlyMap<string, Account>,
  source: PostingsSource,
): {
  postings: Posting[];
  debitCents: number;
  creditCents: number;
  inactiveCount: number;
  byCorrespondence: Array<{
    debitAccount: string | null;
    creditAccount: string | null;
    amount: number;
    entries: number;
  }>;
} {
  const f = REGISTER_RECORDS.required;
  const o = REGISTER_RECORDS.optional;
  const has = (field: string): boolean => source.properties.has(field);
  let debitCents = 0;
  let creditCents = 0;
  let inactiveCount = 0;
  const corr = new Map<
    string,
    { debitAccount: string | null; creditAccount: string | null; cents: number; entries: number }
  >();

  const sideOf = (r: ODataEntity, field: string, side: "Dr" | "Cr", row: number): PostingSide | null => {
    const raw = r[field];
    if (typeof raw !== "string") {
      throw new Error(`Поле ${field} (строка #${row}) отсутствует или не является ссылкой.`);
    }
    const key = refOrUndefined(raw);
    if (!key) return null;
    const acc = accounts.get(accountLookupKey(key));
    if (!acc) throw new Error(`Счёт ${key} (поле ${field}) не сопоставлен с планом счетов.`);
    const { dimensions: dims, status } = dimensionsOf(r, source, side);
    const division = refOrUndefined(r[side === "Dr" ? o.divisionDr : o.divisionCr]);
    return {
      accountCode: acc.code,
      accountName: acc.description,
      accountRef: acc.key,
      ...(dims.length ? { dimensions: dims } : {}),
      dimensionsStatus: status,
      ...(division ? { divisionRef: division } : {}),
    };
  };

  const postings = rows.map((r, i): Posting => {
    const row = i + 1;
    const period = r[f.period];
    if (typeof period !== "string" || !period) {
      throw new Error(`Поле ${f.period} (строка #${row}) отсутствует или не является датой.`);
    }
    const cents = Math.round(strictNumber(r[f.amount], f.amount, row) * 100);
    const debit = sideOf(r, f.accountDr, "Dr", row);
    const credit = sideOf(r, f.accountCr, "Cr", row);
    const activeRaw = has(o.active) ? r[o.active] : undefined;
    const active = typeof activeRaw === "boolean" ? activeRaw : undefined;
    const lineRaw = has(o.lineNumber) ? optionalNumber(r, o.lineNumber, row) : undefined;

    if (active === false) {
      inactiveCount += 1;
    } else {
      if (debit) debitCents += cents;
      if (credit) creditCents += cents;
      const dk = debit?.accountCode ?? null;
      const ck = credit?.accountCode ?? null;
      const k = `${dk ?? ""}\u0000${ck ?? ""}`;
      const g = corr.get(k) ?? { debitAccount: dk, creditAccount: ck, cents: 0, entries: 0 };
      g.cents += cents;
      g.entries += 1;
      corr.set(k, g);
    }

    const nz = (field: string): number | undefined => {
      if (!has(field)) return undefined;
      const v = optionalNumber(r, field, row);
      return v === undefined || v === 0 ? undefined : v;
    };
    const qDr = nz(o.quantityDr);
    const qCr = nz(o.quantityCr);
    const cDr = nz(o.currencyAmountDr);
    const cCr = nz(o.currencyAmountCr);
    const org = has(o.organization) ? refOrUndefined(r[o.organization]) : undefined;
    const content =
      has(o.content) && typeof r[o.content] === "string" && r[o.content] ? String(r[o.content]) : undefined;
    return {
      period,
      ...(lineRaw !== undefined ? { lineNumber: lineRaw } : {}),
      ...(active !== undefined ? { active } : {}),
      debit,
      credit,
      amount: fromCents(cents),
      ...(qDr !== undefined ? { quantityDebit: qDr } : {}),
      ...(qCr !== undefined ? { quantityCredit: qCr } : {}),
      ...(cDr !== undefined ? { currencyAmountDebit: cDr } : {}),
      ...(cCr !== undefined ? { currencyAmountCredit: cCr } : {}),
      ...(org ? { organizationRef: org } : {}),
      ...(content ? { content } : {}),
    };
  });

  const byCorrespondence = [...corr.values()]
    .sort(
      (a, b) =>
        b.cents - a.cents ||
        (a.debitAccount ?? "").localeCompare(b.debitAccount ?? "") ||
        (a.creditAccount ?? "").localeCompare(b.creditAccount ?? ""),
    )
    .map((g) => ({
      debitAccount: g.debitAccount,
      creditAccount: g.creditAccount,
      amount: fromCents(g.cents),
      entries: g.entries,
    }));
  return { postings, debitCents, creditCents, inactiveCount, byCorrespondence };
}

const str = (v: unknown): string | undefined => (typeof v === "string" && v !== "" ? v : undefined);
const bool = (v: unknown): boolean | undefined => (typeof v === "boolean" ? v : undefined);

/**
 * Проводки одного документа целиком: проверка вида документа по $metadata → шапка
 * (not_found, если нет) → записи регистра по регистратору (отбор в 1С) → счета
 * пачкой → итоги. Только GET-запросы.
 */
export async function getDocumentPostings(conn: Connection, documentEntity: string, documentRef: string) {
  const t0 = Date.now();
  const ref = documentRef.trim().replace(/^\{|\}$/g, "");
  // До любого запроса к 1С.
  if (!GUID_RE.test(ref))
    throw new InputError(`documentRef должен быть GUID (Ref_Key документа): ${documentRef}`);
  const em = await requireDocumentEntity(conn, documentEntity);
  const doc = await readDocumentHeader(conn, em, ref);
  const { rows, meta, source, filter, dimensions } = await fetchRegistrarPostings(conn, documentEntity, ref);

  const accountKeys: string[] = [];
  for (const r of rows) {
    for (const fld of [REGISTER_RECORDS.required.accountDr, REGISTER_RECORDS.required.accountCr]) {
      const k = refOrUndefined(r[fld]);
      if (k) accountKeys.push(k);
    }
  }
  const accounts = await accountsByRef(conn, accountKeys);
  const agg = aggregateDocumentPostings(rows, accounts, source);

  // Организация: из шапки; если в шапке нет — единственная организация проводок.
  let orgRef = refOrUndefined(doc["Организация_Key"]);
  if (!orgRef) {
    const fromRows = new Set(agg.postings.map((p) => p.organizationRef).filter(Boolean));
    if (fromRows.size === 1) orgRef = [...fromRows][0];
  }
  let orgName: string | undefined;
  if (orgRef) {
    const orgSet = resolveEntity(CATALOGS.organizations, await conn.available());
    if (orgSet) orgName = (await resolveNames(conn, orgSet, [orgRef])).get(orgRef) || undefined;
  }

  const posted = bool(doc["Posted"]);
  const note =
    // Причину пустого набора по Posted НЕ выводим: в БП 3.0 бывает Posted=false при
    // существующих движениях (напр. РегламентнаяОперация закрытия месяца, Состояние=Выполнено).
    rows.length === 0
      ? "У документа нет записей в регистре Хозрасчетный."
      : agg.inactiveCount > 0
        ? `Неактивных записей: ${agg.inactiveCount} — показаны в postings (active=false), в итоги не входят.`
        : undefined;

  return {
    database: conn.cfg.name,
    document: {
      entitySet: documentEntity,
      ref: str(doc["Ref_Key"]) ?? ref,
      ...(str(doc["Number"]) ? { number: str(doc["Number"]) } : {}),
      ...(str(doc["Date"]) ? { date: str(doc["Date"]) } : {}),
      ...(posted !== undefined ? { posted } : {}),
      ...(bool(doc["DeletionMark"]) !== undefined ? { deletionMark: bool(doc["DeletionMark"]) } : {}),
      ...(orgName ? { organization: orgName } : {}),
      ...(orgRef ? { organizationRef: orgRef } : {}),
      ...(str(doc["ВидОперации"]) ? { operation: str(doc["ВидОперации"]) } : {}),
      ...(str(doc["Состояние"]) ? { state: str(doc["Состояние"]) } : {}),
      ...(str(doc["Комментарий"]) ? { comment: str(doc["Комментарий"]) } : {}),
    },
    postingsCount: agg.postings.length,
    debitTotal: fromCents(agg.debitCents),
    creditTotal: fromCents(agg.creditCents),
    postings: agg.postings,
    byCorrespondence: agg.byCorrespondence,
    ...(note ? { note } : {}),
    ...dimensionsNote(agg.postings, dimensions),
    source: { entitySet: source.entitySet, filter },
    scan: { rowsScanned: meta.rowsScanned, windows: meta.chunks, elapsedMs: Date.now() - t0 },
  };
}

/** Пояснение, когда аналитику проводок установить не удалось: это не то же, что «субконто пусты» (#49). */
function dimensionsNote(
  postings: readonly Posting[],
  dimensions: { from: string } | { unavailable: string },
): { dimensionsNote?: string } {
  const statuses = new Set(
    postings.flatMap((p) => [p.debit, p.credit]).flatMap((side) => (side ? [side.dimensionsStatus] : [])),
  );
  if (statuses.has("not_in_schema"))
    return {
      dimensionsNote:
        "Субконто проводок получить не удалось: в записях регистра их нет, а из «Движений с субконто» " +
        "(RecordsWithExtDimensions) — " +
        ("unavailable" in dimensions ? dimensions.unavailable : "нет полей ExtDimensionDr/Cr") +
        ". Это не означает, что субконто пусты.",
    };
  if (statuses.has("not_returned"))
    return {
      dimensionsNote:
        "1С не вернула значения субконто для части проводок (dimensionsStatus=not_returned) — аналитика " +
        "неизвестна, это не означает, что субконто пусты.",
    };
  return {};
}

async function orgKeyOf(conn: Connection, organization?: string): Promise<{ key?: string; name?: string }> {
  if (!organization) return {};
  const org = await resolveOrganization(conn, organization);
  return { key: org.ref, name: org.name };
}

export function registerRegisterTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.analytics.get_sales",
    {
      title: "Продажи за период",
      description:
        "Сумма выручки по проведённым документам реализации за период (по полю СуммаДокумента); в Рознице 3.0 и УНФ — " +
        "итог регистра «Продажи» (розница после закрытия смены, накладные, возвраты). " +
        "Можно ограничить организацией. Период задаётся датами YYYY-MM-DD. " +
        "Это сумма документов, а не выручка в учёте: при агентской схеме сюда входят деньги комитентов. Выручка компании — " +
        "кредитовый оборот счёта 90.01 (read.accounting.get_account_turnover). " +
        "Не разбивает по способу оплаты: реализация в 1С с картой, СБП или банком не связана. Поступившие деньги по каналам — " +
        "read.accounting.get_account_card по счёту 62 с groupBy corrAccount (кредит с 51, 50, 57) и по счёту 57.03: " +
        "это оплаты, а не выручка периода, и эквайринг, ещё не отнесённый на покупателей, виден только на 57.03." +
        " " +
        "Здесь одна сумма: разбивка по покупателям, месяцам и договорам — get_sales_breakdown, по товарам, складам и марже — get_sales_report.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        from: dateField("Дата начала периода"),
        to: dateField("Дата конца периода"),
      }),
      outputSchema: getSalesResultSchema,
    },
    ({ database, organization, from, to }) =>
      guard("read.analytics.get_sales", async () => {
        const t0 = Date.now();
        if (from > to) return fail(`Период задан наоборот: from (${from}) позже to (${to}).`);
        const conn = ctx.db(database);
        const org = await orgKeyOf(conn, organization);
        // Розница и УНФ (решение владельца 17.12.2026): итог регистра «Продажи» — розница (отчёты о розничных
        // продажах), накладные и возвраты одной суммой; документы УНФ многооперационные и разной природы.
        if (await unfRetail(conn)) {
          const register = await requireEntity(conn, [UNF_SALES_REGISTER], "Регистр накопления «Продажи»");
          const { rows, meta } = await fetchAllForAggregation(
            conn,
            // Свёртка на стороне 1С до организации: без Dimensions обороты приходят по всем измерениям (на rtl за
            // полгода — 2 124 строки вместо одной).
            turnoversPath(
              register,
              from,
              to,
              org.key ? cmp("Организация_Key", "eq", odataGuid(org.key)) : undefined,
            ).replace(/\)$/, ",Dimensions='Организация')"),
            { select: ["СуммаTurnover"] },
            `${from}…${to}`,
          );
          const cents = rows.reduce((t, x) => t + Math.round(num(x["СуммаTurnover"]) * 100), 0);
          return ok({
            database: conn.cfg.name,
            organization: org.name,
            period: { from, to },
            total: fromCents(cents),
            byDocument: { [register]: fromCents(cents) },
            note:
              "Розница/УНФ: итог регистра «Продажи» с НДС — отчёты о розничных продажах (чеки — после закрытия смены), " +
              "накладные и возвраты. Разрезы — get_sales_report, по товарам — get_sales_register.",
            scan: { documentsScanned: meta.rowsScanned, windows: meta.chunks, elapsedMs: Date.now() - t0 },
          });
        }
        const r = await sumDocuments(conn, [...DOCUMENTS.sales], from, to, org.key);
        if (r.usedSets.length === 0) {
          return fail("Документы реализации не опубликованы в OData. Добавьте их в «Состав OData».");
        }
        const split = await currencySplit(
          conn,
          r.docs.map((d) => d.currency),
        );
        const sum = totalsOf(r, split, true);
        const mixed = split.note();
        return ok({
          database: conn.cfg.name,
          organization: org.name,
          period: { from, to },
          total: fromCents(sum.totalCents),
          byDocument: sum.perSet,
          ...split.extra(true),
          note:
            (mixed ? `${mixed} ` : "") +
            ((await tradeAccounting(conn))
              ? RETAIL_NOT_INCLUDED
              : "Сумма документов реализации, включая деньги комитентов при агентской схеме. Выручка в учёте — кредитовый оборот 90.01."),
          scan: { documentsScanned: r.meta.rowsScanned, windows: r.meta.chunks, elapsedMs: Date.now() - t0 },
        });
      }),
  );

  server.registerTool(
    "read.analytics.get_cashflow",
    {
      title: "Движение денежных средств",
      description:
        "Приход и расход денег за период по проведённым банковским и кассовым документам. " +
        "Возвращает приток, отток и сальдо. Можно ограничить организацией. Период — даты YYYY-MM-DD." +
        " " +
        "Считаются все проведённые документы, включая переводы между своими счетами и кассой. Остаток денег — get_cash_balance; разбивка по статьям, контрагентам и видам операций — get_payments_breakdown.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        from: dateField("Дата начала периода"),
        to: dateField("Дата конца периода"),
      }),
      outputSchema: getCashflowResultSchema,
    },
    ({ database, organization, from, to }) =>
      guard("read.analytics.get_cashflow", async () => {
        const t0 = Date.now();
        if (from > to) return fail(`Период задан наоборот: from (${from}) позже to (${to}).`);
        const conn = ctx.db(database);
        const org = await orgKeyOf(conn, organization);
        const [income, expense] = await Promise.all([
          sumDocuments(conn, [...DOCUMENTS.bankIn, ...DOCUMENTS.cashIn, ...UNF_MONEY.in], from, to, org.key),
          sumDocuments(
            conn,
            [...DOCUMENTS.bankOut, ...DOCUMENTS.cashOut, ...UNF_MONEY.out],
            from,
            to,
            org.key,
          ),
        ]);
        if (income.usedSets.length === 0 && expense.usedSets.length === 0) {
          return fail("Банковские/кассовые документы не опубликованы в OData. Добавьте их в «Состав OData».");
        }
        const scanned = income.meta.rowsScanned + expense.meta.rowsScanned;
        const windows = income.meta.chunks + expense.meta.chunks;
        const split = await currencySplit(
          conn,
          [...income.docs, ...expense.docs].map((d) => d.currency),
        );
        const inflow = totalsOf(income, split, true);
        const outflow = totalsOf(expense, split, false);
        const note = [
          split.note(),
          income.usedSets.some((s) => (UNF_MONEY.in as readonly string[]).includes(s)) &&
            "Розница/УНФ: по документам поступления и расхода на счёт и в кассу. Выручка, которая ещё в кассе ККМ, " +
              "сюда не входит, пока её не перенесли в кассу; перемещения между кассами и счетами входят в обе стороны.",
        ]
          .filter(Boolean)
          .join(" ");
        return ok({
          database: conn.cfg.name,
          organization: org.name,
          period: { from, to },
          inflow: fromCents(inflow.totalCents),
          outflow: fromCents(outflow.totalCents),
          net: fromCents(inflow.totalCents - outflow.totalCents),
          byDocument: { ...inflow.perSet, ...outflow.perSet },
          ...split.extra(),
          ...(note ? { note } : {}),
          scan: { documentsScanned: scanned, windows, elapsedMs: Date.now() - t0 },
        });
      }),
  );

  server.registerTool(
    "read.accounting.get_account_turnover",
    {
      title: "ОСВ по счёту",
      _meta: traits({ postings: true }),
      description:
        "Оборотно-сальдовая ведомость по бухгалтерскому счёту (регистр бухгалтерии Хозрасчетный, " +
        "виртуальная таблица «Остатки и обороты») за период: сальдо на начало Дт/Кт, обороты Дт/Кт, " +
        "сальдо на конец Дт/Кт — итогом и по субсчетам. account — код счёта или префикс " +
        "(«51», «60», «62», «90.01»): берутся все субсчета, код которых начинается с него. " +
        "Сальдо развёрнутое по аналитике (измерения и субконто), как в стандартной ОСВ по счёту. " +
        "Можно ограничить организацией. Период — даты YYYY-MM-DD включительно. " +
        "Не отбирает по аналитике и не разбивает по месяцам. Оборот по контрагенту, договору или другому субконто, " +
        "по месяцам или корреспондирующим счетам — read.accounting.get_account_card с counterpartyRef или " +
        "dimensionRef, groupBy и summaryOnly=true; ссылку договора дают его группы (groupBy: contract). " +
        "Деньги по статье ДДС — read.analytics.get_payments_breakdown с cashflowItem." +
        " " +
        "Из каких документов сложился остаток — get_balance_origin.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        account: z
          .string()
          .trim()
          .min(1)
          .max(20)
          .regex(ACCOUNT_CODE_RE, "Код счёта: цифры/буквы через точку, напр. 51, 60.01, 90.01.1")
          .describe("Код счёта или префикс субсчетов, напр. 51, 60, 62, 90.01"),
        from: dateField("Дата начала периода"),
        to: dateField("Дата конца периода"),
      }),
      outputSchema: getAccountTurnoverResultSchema,
    },
    ({ database, organization, account, from, to }) =>
      guard("read.accounting.get_account_turnover", async () => {
        const t0 = Date.now();
        if (from > to) return fail(`Период задан наоборот: from (${from}) позже to (${to}).`);
        const conn = ctx.db(database);
        const org = await orgKeyOf(conn, organization);
        const accounts = await resolveAccounts(conn, [account]);
        if (accounts.length === 0) {
          throw new InputError(`Счёт "${account}" не найден в плане счетов «Хозрасчётный».`);
        }
        // resolveAccounts листает до maxRows без сигнала об усечке: упёрлись в потолок —
        // список субсчетов мог быть неполным, а неполная ОСВ хуже явной ошибки.
        if (accounts.length >= conn.behavior.maxRows) {
          throw new InputError(
            `Под префикс "${account}" подходит слишком много счетов (≥ ${conn.behavior.maxRows}). ` +
              `Уточните код счёта.`,
          );
        }
        const { rows, meta } = await turnoversByAccounts(
          conn,
          accounts.map((a) => a.key),
          from,
          to,
          org.key,
        );
        const agg = aggregateAccountTurnover(rows, accounts);
        return ok({
          database: conn.cfg.name,
          organization: org.name,
          account,
          period: { from, to },
          ...turnoverToRub(agg.total),
          consistent: agg.consistent,
          accounts: agg.byAccount.map(({ account: a, sums }) => ({
            code: a.code,
            description: a.description,
            ref: a.key,
            ...turnoverToRub(sums),
          })),
          openingNet: (agg.total.openingDr - agg.total.openingCr) / 100,
          closingNet: (agg.total.closingDr - agg.total.closingCr) / 100,
          ...(rows.length === 0
            ? { note: "За период нет ни остатков, ни движений по счёту." }
            : redBalanceNote(agg.total)),
          scan: { rowsScanned: meta.rowsScanned, windows: meta.chunks, elapsedMs: Date.now() - t0 },
        });
      }),
  );

  server.registerTool(
    "read.accounting.get_document_postings",
    {
      title: "Проводки документа",
      _meta: traits({ postings: true }),
      description:
        "Бухгалтерские проводки, сформированные одним документом (регистратором), из регистра " +
        "бухгалтерии Хозрасчетный: Дт/Кт (код, наименование, Ref_Key счёта, субконто), сумма, " +
        "у каждой стороны dimensionsStatus: present/empty — субконто есть/подтверждённо пусты, " +
        "not_in_schema/not_returned — аналитику установить нельзя (это не «пусто»). " +
        "количество/валютная сумма, итоги Дт/Кт и свод по корреспонденциям счетов. Подходит для " +
        "любого вида документа (Document_*). Только чтение. documentEntity — имя документа из " +
        "list_entities (class=document), documentRef — его Ref_Key (из search_documents).",
      inputSchema: z.object({
        database: databaseField,
        documentEntity: z
          .string()
          .trim()
          .regex(/^Document_[^\s()'/?#&]+$/, "Имя документа вида Document_<Имя>")
          .describe("Имя документа, напр. Document_РегламентнаяОперация"),
        documentRef: z
          .string()
          .trim()
          .regex(
            /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/,
            "GUID",
          )
          .describe("Ref_Key документа (GUID)"),
      }),
      outputSchema: getDocumentPostingsResultSchema,
    },
    ({ database, documentEntity, documentRef }) =>
      guard("read.accounting.get_document_postings", async () =>
        ok(await getDocumentPostings(ctx.db(database), documentEntity, documentRef)),
      ),
  );

  server.registerTool(
    "read.analytics.get_inventory",
    {
      title: "Остатки товаров",
      _meta: traits({ page: { list: "items", countIsTotal: true } }),
      description:
        "Остатки товаров/материалов: сальдо счетов 41/10/43 регистра Хозрасчетный, сгруппированное по номенклатуре; в " +
        "Управлении торговлей, КА 2 и ERP 2 — количество и стоимость по регистру «Себестоимость товаров» (сумма в " +
        "валюте регламентированного учёта, до расчёта себестоимости — предварительная); в Рознице 3.0 и УНФ — по " +
        "регистру «Запасы и затраты» (валюта управленческого учёта, до закрытия месяца — предварительная). " +
        "Возвращает количество, сумму, артикул и группу номенклатуры (родитель). Можно ограничить организацией и группой " +
        "номенклатуры с её подгруппами (group). По умолчанию — текущие остатки; asOf=YYYY-MM-DD даёт остатки на конец даты. " +
        "groupBy=warehouse разбивает по складам и на первой странице добавляет итоги byWarehouse; если склад в субконто этих счетов не ведётся, " +
        "ответ скажет об этом (warehouseTracked=false), сумму и количество по складам из документов он не выводит. " +
        "Сумма на счетах без номенклатуры в субконто (например, 41.12) — в withoutNomenclature, она входит в totalAmount. " +
        "query находит товар по части названия или артикулу: все части запроса, без учёта регистра; похожие буквы кириллицы и латиницы совпадают, только если точных совпадений нет, остальные названы в otherSimilar; словоформы не распознаются (пишите основу: «бумаг»). Итоги — только по найденному; при пустом ответе примечание говорит, есть ли товар в справочнике или группе. count — всего позиций; длинный список читайте с offset=nextOffset, пока он есть. (В БП 3.0 учёт ведётся на счетах бухучёта, а не в отдельном регистре остатков. В УТ остатки по складам без сумм, с резервом к отгрузке — get_warehouse_stock.)",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        asOf: dateField("Дата остатков — на конец этой даты (без параметра — текущие)").optional(),
        groupBy: z
          .enum(["item", "warehouse", "itemGroup"])
          .default("item")
          .describe(
            "item — по номенклатуре (по умолчанию); warehouse — номенклатура в разрезе складов; itemGroup — ещё итоги по группам товаров (byItemGroup)",
          ),
        group: z
          .string()
          .trim()
          .min(1)
          .max(200)
          .optional()
          .describe(
            "Группа номенклатуры: Ref_Key, название целиком или его часть, путь через «/» («Канцелярия/Бумага»); несколько совпадений — отказ со списком путей. Подгруппы входят. Итоги — только по этой группе",
          ),
        query: z
          .string()
          .trim()
          .min(1)
          .max(200)
          .optional()
          .describe(
            "Поиск товара: части слов из названия или артикул (основа слова: «бумаг а4»). Можно вместе с group",
          ),
        limit: z.number().int().positive().max(1000).default(200).describe("Сколько позиций вернуть"),
      }),
      outputSchema: getInventoryResultSchema,
    },
    ({ database, organization, asOf, groupBy, group, query, limit }) =>
      guard("read.analytics.get_inventory", async () => {
        const t0 = Date.now();
        const conn = ctx.db(database);
        const byWarehouse = groupBy === "warehouse";
        // Управление торговлей (1.1): Хозрасчётного нет — суммы из регистра «Себестоимость товаров».
        // Розница и УНФ: бухучёта нет — количество и сумма из регистра «Запасы и затраты».
        const unf = await unfRetail(conn);
        const trade = unf || (await tradeCostAvailable(conn));
        if (!trade) await stockInsteadOfAccounts(conn);
        const org = await orgKeyOf(conn, organization);
        const accounts = trade ? [] : await resolveAccounts(conn, accountPrefixes(conn.cfg, "inventory"));
        const rows = trade
          ? []
          : await balanceByAccounts(
              conn,
              accounts.map((a) => a.key),
              org.key,
              asOf,
            );
        const cost = unf
          ? await readUnfCost(conn, { orgKey: org.key, asOf, byWarehouse })
          : trade
            ? await readTradeCost(conn, { orgKey: org.key, asOf, byWarehouse })
            : undefined;
        const nomSet = await nomenclatureSet(conn);
        let lines = cost ? cost.lines : aggregateStock(rows, byWarehouse);
        // До отбора по группе: при отборе может остаться только часть без склада, а вопрос про весь учёт.
        const anyStock = lines.length > 0;
        // Без типов субконто неизвестно, ведётся ли склад: это не то же самое, что «не ведётся».
        const typesKnown = !!cost || rows.some(hasSubcontoTypes);
        const tracked = lines.some((l) => l.warehouseRef);
        const pageStart = callPageStart();

        // Группы нужны для отбора и названий; без отбора читаем только названия групп показанных позиций.
        const sel = await selectByItem(conn, nomSet, lines, { group, query });
        const { attributes, selectedGroup, otherSimilar, groups } = sel;
        lines = sel.lines;
        const readAttributes = async (refs: Iterable<string>) => {
          if (!nomSet) return;
          for (const [ref, a] of await readItemAttributes(conn, nomSet, refs)) attributes.set(ref, a);
        };

        const withItem = lines
          .filter((l): l is StockLine & { itemRef: string } => !!l.itemRef)
          // Вторичные ключи обязательны: каждая страница считается заново, а порядок равных сумм не гарантирован.
          .sort(
            (a, b) =>
              b.cents - a.cents ||
              a.itemRef.localeCompare(b.itemRef) ||
              (a.warehouseRef ?? "").localeCompare(b.warehouseRef ?? ""),
          );
        const shown = withItem.slice(0, limit);
        // Строки до начала страницы обёртка отбросит: сведения для них у 1С не запрашиваем.
        const page = shown.slice(pageStart);
        if (!group && !query) await readAttributes(page.map((l) => l.itemRef));

        const parentRefs = [...new Set(page.flatMap((l) => attributes.get(l.itemRef)?.groupRef ?? []))];
        const groupNames = groups
          ? new Map(groups.map((g) => [g.ref, g.name]))
          : nomSet
            ? await resolveNames(conn, nomSet, parentRefs)
            : new Map<string, string>();
        const warehouses = byWarehouse
          ? await warehouseNames(conn, pageStart ? page : lines)
          : new Map<string, string>();

        const items = shown.map((l) => {
          const a = attributes.get(l.itemRef);
          const groupName = a?.groupRef ? groupNames.get(a.groupRef) : undefined;
          return {
            item: a?.name ?? l.itemRef,
            ref: l.itemRef,
            ...(a?.article ? { article: a.article } : {}),
            ...(groupName ? { group: groupName } : {}),
            ...(a?.groupRef ? { groupRef: a.groupRef } : {}),
            ...(l.warehouseRef
              ? { warehouse: warehouses.get(l.warehouseRef) ?? l.warehouseRef, warehouseRef: l.warehouseRef }
              : {}),
            quantity: Math.round(l.quantity * 1000) / 1000,
            amount: fromCents(l.cents),
          };
        });

        const noItem = lines.filter((l) => !l.itemRef);
        const noItemCents = noItem.reduce((s, l) => s + l.cents, 0);
        const totalCents = lines.reduce((s, l) => s + l.cents, 0);
        const notes = await selectionNotes(
          conn,
          nomSet,
          sel,
          { group, query },
          cost ? "остатка в себестоимости" : "остатка на счетах",
        );
        if (cost && unf)
          notes.push(
            "Розница/УНФ: количество и сумма — по регистру «Запасы и затраты», сумма в валюте управленческого учёта; " +
              "магазины с суммовым учётом — строкой без номенклатуры (withoutNomenclature). " +
              (cost.lastCalc
                ? `Последнее закрытие месяца — ${cost.lastCalc}; движения после него оценены предварительно.`
                : "Закрытие месяца не найдено: суммы предварительные."),
          );
        else if (cost)
          notes.push(
            "Управление торговлей: количество и сумма — по регистру «Себестоимость товаров», сумма в валюте " +
              "регламентированного учёта. " +
              (cost.lastCalc
                ? `Последний расчёт себестоимости — ${cost.lastCalc}; движения после него оценены предварительно, до следующего расчёта.`
                : "Расчёт себестоимости не найден: суммы предварительные, до закрытия месяца.") +
              " Количество может отличаться от get_warehouse_stock на товары вне складов (в пути, у комиссионера).",
          );
        if (cost && !unf && callPageStart() === 0) {
          const preliminary = await preliminaryCloseNote(
            conn,
            cost.lastCalc ? `${cost.lastCalc.slice(0, 7)}-01` : undefined,
            asOf,
            org.key,
          );
          if (preliminary) notes.push(preliminary);
        }
        if (noItem.length) {
          notes.push(
            "В totalAmount входит withoutNomenclature: сумма строк без номенклатуры в субконто (она не ведётся на счёте, как на 41.12, или не заполнена).",
          );
        }

        const warehouseTotals = new Map<string, { cents: number; positions: number }>();
        for (const l of lines) {
          const key = l.warehouseRef ?? "";
          const t = warehouseTotals.get(key) ?? { cents: 0, positions: 0 };
          t.cents += l.cents;
          if (l.itemRef) t.positions += 1;
          warehouseTotals.set(key, t);
        }
        if (byWarehouse && anyStock && !typesKnown) {
          notes.push(
            "1С не отдаёт типы субконто, поэтому склад определить нельзя: показаны итоги по номенклатуре.",
          );
        } else if (byWarehouse && !tracked && anyStock) {
          notes.push(
            "В субконто остатков склада нет: эти счета ведутся без разбивки по складам, показаны итоги по номенклатуре.",
          );
        } else if (byWarehouse && pageStart === 0 && warehouseTotals.has("")) {
          notes.push("Часть остатков без склада в субконто: они в byWarehouse со значением warehouse: null.");
        }

        // Итоги по группам товаров (1.1): папка номенклатуры каждой позиции; справочник читается один раз (кэш).
        let byItemGroup: Array<Record<string, unknown>> | undefined;
        if (groupBy === "itemGroup" && pageStart === 0 && nomSet) {
          const all = await readAllItems(conn, nomSet);
          const names = new Map((await loadItemGroups(conn, nomSet)).map((g) => [g.ref, g.name]));
          const t = new Map<string, { positions: Set<string>; quantity: number; cents: number }>();
          for (const l of lines) {
            const g = (l.itemRef && all.get(l.itemRef)?.groupRef) || "";
            const x = t.get(g) ?? { positions: new Set<string>(), quantity: 0, cents: 0 };
            if (l.itemRef) x.positions.add(l.itemRef);
            x.quantity += l.quantity;
            x.cents += l.cents;
            t.set(g, x);
          }
          byItemGroup = [...t]
            .map(([ref, x]) => ({
              group: ref ? (names.get(ref) ?? ref) : null,
              ...(ref ? { groupRef: ref } : {}),
              positions: x.positions.size,
              quantity: Math.round(x.quantity * 1000) / 1000,
              amount: fromCents(x.cents),
            }))
            .sort((a, b) => b.amount - a.amount || String(a.groupRef).localeCompare(String(b.groupRef)));
        }

        return ok({
          database: conn.cfg.name,
          organization: org.name,
          ...(asOf ? { asOf } : {}),
          ...(byWarehouse
            ? { groupBy, ...(anyStock && typesKnown ? { warehouseTracked: tracked } : {}) }
            : {}),
          ...(query ? { query } : {}),
          ...(otherSimilar.length
            ? {
                otherSimilar: {
                  count: otherSimilar.length,
                  amount: fromCents(otherSimilar.reduce((t, l) => t + l.cents, 0)),
                  examples: [...new Set(otherSimilar.map((l) => attributes.get(l.itemRef ?? "")?.name ?? ""))]
                    .filter(Boolean)
                    .slice(0, 5),
                },
              }
            : {}),
          ...(selectedGroup
            ? { itemGroup: { name: selectedGroup.name, ref: selectedGroup.ref, includesSubgroups: true } }
            : {}),
          accounts: accounts.map((a) => `${a.code} ${a.description}`),
          totalAmount: fromCents(totalCents),
          // Всего, а не на странице: сколько в этом ответе — длина списка и returned.
          count: withItem.length,
          ...(noItem.length
            ? {
                withoutNomenclature: {
                  quantity: Math.round(noItem.reduce((s, l) => s + l.quantity, 0) * 1000) / 1000,
                  amount: fromCents(noItemCents),
                },
              }
            : {}),
          // Итоги по складам на первой странице: на остальных они вытесняли бы сами строки.
          ...(byWarehouse && tracked && pageStart === 0
            ? {
                byWarehouse: [...warehouseTotals]
                  .map(([ref, t]) => ({
                    warehouse: ref ? (warehouses.get(ref) ?? ref) : null,
                    ...(ref ? { warehouseRef: ref } : {}),
                    positions: t.positions,
                    amount: fromCents(t.cents),
                  }))
                  .sort(
                    (a, b) =>
                      b.amount - a.amount || String(a.warehouseRef).localeCompare(String(b.warehouseRef)),
                  ),
              }
            : {}),
          ...(notes.length ? { note: notes.join(" ") } : {}),
          ...(byItemGroup ? { byItemGroup } : {}),
          items,
          scan: { rowsScanned: cost ? cost.rows : rows.length, elapsedMs: Date.now() - t0 },
        });
      }),
  );
}
