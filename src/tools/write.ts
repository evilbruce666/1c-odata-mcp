import { createUnfAdvanceReport, createUnfInvoice, verifyUnfDocMovements } from "./unf-docs.js";
import { reportGap } from "../odata/gaps.js";
import { versionCheck } from "../odata/version-context.js";
import { documentTotal, round2, vatAmount, withVat } from "../odata/money.js";
import { BARCODE_RE, barcodeOwners, barcodeRefusal, writeBarcode } from "./barcode-write.js";
import { addUnfLine, copyUnfDocument, removeUnfLine, unfEditTarget, updateUnfFields } from "./unf-edit.js";
import {
  ACQUIRING_KIND,
  NO_SETTLEMENT_KINDS,
  OTHER_OPERATIONS,
  TRANSFER_KIND,
  WRITEOFF_REFUSED,
  otherOperationFields,
} from "../odata/corr-account.js";
import {
  ALIGN_HINT,
  bankPostingBlocker,
  expectedDocumentVersion,
  guardedDocumentAction,
} from "../odata/existing-bank-settlement.js";
import { operationKind as configuredOperationKind, type AccountDefault } from "../config/accounting.js";
import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import { writableHint } from "../config/env.js";
import { ok, fail, guard, databaseField, organizationField, withContent } from "./_shared.js";
import { CATALOGS, WRITE_DOCUMENTS, resolveEntity } from "../config/mapping.js";
import { resolveOrgOrDefault } from "../odata/orgs.js";
import { requirePublished, requireEntity } from "../odata/publication.js";
import {
  accountsByCode,
  readByRefs,
  accountsByRef,
  nomenclatureAccountsByWarehouses,
  nomenclatureAccountsMany,
  resolveDefaultAccounts,
  type NomAccounts,
} from "../odata/accounting.js";
import { settlementAccountsFor, type SettlementSide } from "../odata/settlement-accounts.js";
import {
  contactKindsForCounterparties,
  resolveBankByBik,
  resolveAdditionalProperty,
  type ContactKinds,
} from "../odata/refdata.js";
import { fetchAll } from "../odata/pagination.js";
import { and, buildQuery, cmp, contains, odataGuid, odataString, or, refGuid } from "../odata/query.js";
import type { ODataEntity } from "../types/odata.js";
import {
  createResultSchema,
  patchResultSchema,
  markForDeletionResultSchema,
  postDocumentResultSchema,
  operationStatusSchema,
} from "../schemas/output.js";
import { currentWriteOperationId, fingerprintRecordFields } from "../odata/write-operation-context.js";
import { InputError } from "../errors.js";
import { ODataError } from "../odata/errors.js";
import { getDocumentPostings } from "./registers.js";
import { PRICE_DOC, priceMechanisms, verifyPriceMovements } from "../odata/pricing.js";
import { tryPreviewView } from "./preview-view.js";
import { checkDuplicateInn } from "../odata/duplicates.js";
import { invoicesOnBasisNote } from "../odata/invoice-duplicates.js";
import { parentMoveRefusal } from "../odata/parent-move.js";
import { checkResponsible } from "../odata/users.js";
import { RESPONSIBLE_FIELDS, currentResponsible } from "../odata/responsible-context.js";
import {
  createPartner,
  createTradeCounterparty,
  partnerFieldWithoutCatalog,
  partnerOf,
  previewDay,
  tradeCounterpartySchema,
} from "./trade-counterparty.js";
import {
  NO_CHARACTERISTICS_BP,
  NO_CHARACTERISTICS_RETAIL,
  namesCharacteristic,
  type CharacteristicLine,
} from "./characteristic.js";
import { createAgreement, createTradeContract } from "./trade-contracts.js";
import {
  createUnfContract,
  createUnfCounterparty,
  createUnfNomenclature,
  unfOwnerCurrency,
  UNF_NO_AGREEMENT,
  UNF_NO_PARTNER,
} from "./unf-catalogs.js";
import { ERP_NOTE, erpBase, tradeBase, tradeWithAccounting, unfRetail } from "../odata/configuration.js";
import { verifyTradeAssemblyMovements, verifyUnfAssemblyMovements } from "./assembly.js";
import { verifyDebtAdjustmentMovements } from "./debt-adjustment.js";
import { findCountry, findCustomsDeclaration } from "./receipt-line.js";
import { createUnfMoney, type UnfMoneyKind, verifyUnfMoneyMovements } from "./unf-money.js";
import {
  createUnfGoods,
  type UnfGoodsKind,
  type UnfGoodsLine,
  verifyUnfGoodsMovements,
  createUnfStock,
  type UnfStockInput,
  type UnfStockKind,
  verifyUnfStockMovements,
} from "./unf-sales.js";
import { createTradeNomenclature, tradeNomenclatureSchema } from "./trade-nomenclature.js";
import {
  SERVICES_ACT_IN_TRADE,
  SUPPLIER_INVOICE_IN_TRADE,
  SALES_OPS,
  copyTradeSales,
  editTradeSalesLines,
  salesPostedRefusal,
  salesWhitelistRefusal,
  tradeSalesEditKind,
  createTradeSales,
  explainOrderRefusal,
  orderPostingReason,
  tradeSalesSet,
  verifySalesMovements,
  type SalesInput,
  type SalesKind,
} from "./trade-sales.js";
import {
  MONEY_OPS,
  PAYOUT_ORDER_IN_TRADE,
  copyTradeMoney,
  createTradeMoney,
  tradeMoneyEditKind,
  tradeMoneySet,
  updateTradeMoney,
  verifyMoneyMovements,
  type MoneyInput,
  type MoneyKind,
} from "./trade-money.js";
import {
  addTradeLine,
  rowsCheck,
  copyTradeDocument,
  removeTradeLine,
  replaceTradeLines,
  tradeEditKind,
  updateTradeFields,
} from "./trade-edit.js";
import {
  createTradeInventory,
  createTradeSurplus,
  createTradeTransfer,
  createTradeConsumption,
  createTradeWriteoff,
  stockInAccountingBaseRefusal,
  tradeStockSet,
  verifyStockMovements,
} from "./trade-warehouse.js";
import { createTradeAdvance, tradeAdvanceSet, verifyTradeAdvance } from "./trade-advance.js";
import { verifyAccountingCorrection } from "./accounting-correction.js";
import { verifyTradeCorrection } from "./trade-correction.js";
import { verifyTradeReport } from "./commission.js";
import { STOCK_DOCS as STOCK_SET } from "./trade-warehouse.js";
import {
  SERVICE_ANALYTIC_FIELDS,
  serviceRowAccounts,
  serviceVatAccounts,
} from "../odata/service-accounts.js";
import {
  ACCOUNTABLE_BY_DOC,
  ACCOUNTABLE_KINDS,
  accountableFields,
  personBankAccount,
} from "../odata/accountable.js";

/** Тип ссылки на номенклатуру в табличной части (полиморфная ссылка 1С). */
const NOMENCLATURE_TYPE = "StandardODATA.Catalog_Номенклатура";
const COUNTERPARTY_TYPE = "StandardODATA.Catalog_Контрагенты";

/** Строит строки табличной части «КонтактнаяИнформация» из телефона/email/адреса. */
function buildContactRows(
  kinds: ContactKinds,
  data: { phone?: string | undefined; email?: string | undefined; address?: string | undefined },
): Array<Record<string, unknown>> {
  const rows: Array<Record<string, unknown>> = [];
  if (data.phone && kinds.phone)
    rows.push({
      Тип: kinds.phone.тип,
      Вид_Key: kinds.phone.key,
      Представление: data.phone,
      НомерТелефона: data.phone,
    });
  if (data.email && kinds.email)
    rows.push({
      Тип: kinds.email.тип,
      Вид_Key: kinds.email.key,
      Представление: data.email,
      АдресЭП: data.email,
    });
  if (data.address && kinds.address)
    rows.push({ Тип: kinds.address.тип, Вид_Key: kinds.address.key, Представление: data.address });
  return rows.map((r, i) => ({ LineNumber: i + 1, ...r }));
}

function missingContactKinds(
  kinds: ContactKinds,
  data: { phone?: string | undefined; email?: string | undefined; address?: string | undefined },
): string[] {
  const notes: string[] = [];
  if (data.phone && !kinds.phone) notes.push("Вид «Телефон» не найден — телефон не записан.");
  if (data.email && !kinds.email) notes.push("Вид «Email» не найден — email не записан.");
  if (data.address && !kinds.address) notes.push("Вид «Адрес» не найден — адрес не записан.");
  return notes;
}

/**
 * Прежние строки контактной информации с новыми вместо строк тех же видов. Строки других видов — в том числе того же
 * типа (фактический и почтовый адрес при смене юридического, второй телефон) — остаются как есть.
 */
function replaceContactRows(
  existing: Array<Record<string, unknown>>,
  added: Array<Record<string, unknown>>,
): { rows: Array<Record<string, unknown>>; notes: string[] } {
  const kind = (r: Record<string, unknown>) => String(r["Вид_Key"]).toLowerCase();
  const replaced = new Set(added.map(kind));
  const kept = existing.filter((r) => !replaced.has(kind(r)));
  const notes: string[] = [];
  for (const row of added) {
    const type = String(row["Тип"]);
    const same = existing.filter((r) => kind(r) === kind(row)).length;
    const other = kept.filter((r) => String(r["Тип"]) === type).length;
    if (same > 1) notes.push(`Строк того же вида было ${same} (${type}) — они заменяются одной.`);
    if (other)
      notes.push(
        `Контакты других видов того же типа (${type}: ${other}) не меняются — проверьте предпросмотр.`,
      );
  }
  return { rows: [...kept, ...added].map((r, i) => ({ ...r, LineNumber: i + 1 })), notes };
}

/** Дополнительные поля карточки контрагента: контактная информация + ОГРН (доп.реквизит). */
async function counterpartyExtras(
  conn: Connection,
  data: {
    phone?: string | undefined;
    email?: string | undefined;
    address?: string | undefined;
    ogrn?: string | undefined;
  },
): Promise<{ fields: Record<string, unknown>; notes: string[] }> {
  const fields: Record<string, unknown> = {};
  const notes: string[] = [];
  if (data.phone || data.email || data.address) {
    const kinds = await contactKindsForCounterparties(conn);
    const rows = buildContactRows(kinds, data);
    if (rows.length) fields["КонтактнаяИнформация"] = rows;
    notes.push(...missingContactKinds(kinds, data));
  }
  if (data.ogrn) {
    const prop = await resolveAdditionalProperty(conn, "ОГРН");
    if (prop)
      fields["ДополнительныеРеквизиты"] = [
        { LineNumber: 1, Свойство_Key: prop, Значение: data.ogrn, Значение_Type: ADDITIONAL_STRING },
      ];
    else
      notes.push(
        "ОГРН не записан: в этой базе нет дополнительного реквизита «ОГРН» для контрагентов. Заведите его в 1С (Администрирование → Дополнительные реквизиты), либо вносите ОГРН вручную.",
      );
  }
  return { fields, notes };
}

/** Виды договоров (Enum_ВидыДоговоровКонтрагентов). */
const CONTRACT_KINDS = ["СПокупателем", "СПоставщиком", "Прочее", "СКомиссионером", "СКомитентом"] as const;

/** Ставки НДС (Enum_СтавкиНДС), подмножество ходовых. */
const VAT_RATES = ["БезНДС", "НДС0", "НДС5", "НДС7", "НДС10", "НДС20", "НДС22"] as const;

/**
 * Дата → формат 1С Edm.DateTime ('YYYY-MM-DDTHH:mm:ss', без зоны).
 * Берём ЛОКАЛЬНЫЕ компоненты (не toISOString/UTC): 1С хранит «настенную» дату без
 * зоны, а UTC-сдвиг в плюсовых поясах уводит полночь на предыдущий день.
 */
export function odataDate(d: Date): string {
  const p = (n: number): string => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
}

/**
 * Дата документа или договора: заданный день — на полночь; по умолчанию — момент предпросмотра этой операции (при
 * подтверждении — из журнала). Журнал сравнивает у дат только день, и «сейчас» при подтверждении после полуночи давало
 * другой день: подтверждение отказывало, а документ получил бы не ту дату, что в предпросмотре.
 */
export async function docDate(conn: Connection, date: string | undefined): Promise<string> {
  if (date) return odataDate(new Date(`${date}T00:00:00`));
  const operationId = currentWriteOperationId();
  const entry = operationId ? await conn.client.operationEntry(operationId) : undefined;
  return odataDate(entry?.createdAt ? new Date(entry.createdAt) : new Date());
}

/** Резолвит организацию: по названию, либо авто, если в базе ровно одна. */
async function resolveOrg(
  conn: Connection,
  organization: string | undefined,
): Promise<{ key: string; name: string }> {
  const o = await resolveOrgOrDefault(conn, organization);
  return { key: o.ref, name: o.name };
}

/** Ref_Key организации (по названию или единственной в базе) — для сборщиков Управления торговлей. */
export async function resolveOrgRef(conn: Connection, organization: string | undefined): Promise<string> {
  return (await resolveOrg(conn, organization)).key;
}

/** Сколько совпадений по части названия читать, чтобы назвать варианты в отказе. */
const NAME_MATCH_LIMIT = 20;

/** Единственный объект; несколько — отказ с кодами и ссылками: первое дало бы документ с чужим складом или валютой. */
function singleMatch(rows: readonly ODataEntity[], query: string, label: string): ODataEntity {
  if (rows.length === 1) return rows[0] as ODataEntity;
  const variants = rows
    .slice(0, 10)
    .map((r) => {
      const code = r["Code"] ? `код ${String(r["Code"]).trim()}, ` : "";
      return `${String(r["Description"] ?? "")} (${code}${String(r["Ref_Key"])})`;
    })
    .join("; ");
  throw new InputError(
    `${label}: под «${query}» подходит несколько: ${variants}. Укажите Ref_Key, код или название точнее. Ничего не записано.`,
  );
}

const catalogProps = async (conn: Connection, set: string): Promise<Set<string>> =>
  new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));

/** Рабочие объекты: помеченные на удаление и папки документ не должен получать. */
const activeOnly = (props: ReadonlySet<string>): string =>
  and(
    props.has("DeletionMark") ? cmp("DeletionMark", "eq", "false") : undefined,
    props.has("IsFolder") ? cmp("IsFolder", "eq", "false") : undefined,
  );

/**
 * Объект справочника по Ref_Key, коду или названию. Помеченные на удаление и папки не выбираются. Точное название
 * ищется отдельным запросом: среди совпадений по части оно могло бы не попасть в выборку и потеряться.
 */
export async function findCatalogObject(
  conn: Connection,
  set: string,
  query: string,
  label: string,
  codeFirst: boolean,
): Promise<ODataEntity | undefined> {
  const props = await catalogProps(conn, set);
  const select = ["Ref_Key", "Description", ...(props.has("Code") ? ["Code"] : [])];
  const active = activeOnly(props);
  const read = async (condition: string) =>
    (
      await fetchAll<ODataEntity>(
        conn.client,
        set,
        { filter: and(condition, active || undefined), select },
        NAME_MATCH_LIMIT,
        NAME_MATCH_LIMIT,
      )
    ).rows;
  if (GUID_RE.test(query)) {
    const rows = await read(cmp("Ref_Key", "eq", odataGuid(query.replace(/[{}]/g, ""))));
    return rows[0];
  }
  // Пустой substringof в 1С находит всё, и единственный объект выбрался бы по строке из пробелов.
  if (!query) throw new InputError(`${label}: пустое значение. Ничего не записано.`);
  const byCode = () =>
    props.has("Code") ? read(cmp("Code", "eq", odataString(query))) : Promise.resolve([] as ODataEntity[]);
  const byName = () => read(cmp("Description", "eq", odataString(query)));
  for (const step of codeFirst ? [byCode, byName] : [byName, byCode]) {
    const rows = await step();
    if (rows.length) return singleMatch(rows, query, label);
    // Точное название у помеченного объекта: иначе молча выбрался бы другой, с таким кодом или похожим названием.
    if (step === byName) {
      const { rows: hidden } = await fetchAll<ODataEntity>(
        conn.client,
        set,
        { filter: cmp("Description", "eq", odataString(query)), select },
        1,
        1,
      );
      if (hidden.length) {
        throw new InputError(
          `${label}: «${query}» помечен на удаление или это папка. Укажите рабочий объект точным названием, кодом или Ref_Key. Ничего не записано.`,
        );
      }
    }
  }
  const partial = await read(contains("Description", query));
  if (!partial.length) return undefined;
  const wanted = query.toLowerCase();
  const exact = partial.filter(
    (r) =>
      String(r["Description"] ?? "")
        .trim()
        .toLowerCase() === wanted,
  );
  return singleMatch(exact.length ? exact : partial, query, label);
}

/** Резолвит склад по названию; если не задан и склад один — берёт его; иначе undefined. */
export async function resolveWarehouse(
  conn: Connection,
  rawName: string | undefined,
): Promise<string | undefined> {
  const name = rawName?.trim();
  if (rawName !== undefined && !name) throw new InputError("Склад: пустое значение. Ничего не записано.");
  const set = resolveEntity(CATALOGS.warehouses, await conn.available());
  if (!set) {
    if (name)
      throw new InputError(
        `Справочник складов не опубликован в OData: склад "${name}" выбрать нельзя. Ничего не записано.`,
      );
    return undefined;
  }
  if (name) {
    const found = await findCatalogObject(conn, set, name, "Склад", false);
    if (!found) throw new InputError(`Склад "${name}" не найден (см. list_entities / справочник складов).`);
    return String(found["Ref_Key"]);
  }
  const active = activeOnly(await catalogProps(conn, set));
  const { rows } = await fetchAll(
    conn.client,
    set,
    { filter: active || undefined, select: ["Ref_Key"] },
    2,
    2,
  );
  return rows.length === 1 ? String((rows[0] as ODataEntity)["Ref_Key"]) : undefined;
}

/**
 * Резолвит элемент справочника по точному коду или части наименования.
 * Публикацию проверяет (requireEntity). Бросает Error, если не найдено.
 */
export async function resolveCatalogItem(
  conn: Connection,
  candidates: readonly string[],
  label: string,
  query: string,
): Promise<{ ref: string; code?: string; name?: string }> {
  const set = await requireEntity(conn, candidates, label);
  const first = await findCatalogObject(conn, set, query.trim(), label, true);
  if (!first) throw new InputError(`${label}: «${query}» не найдено (по коду или наименованию).`);
  return {
    ref: String(first["Ref_Key"]),
    code: first["Code"] ? String(first["Code"]) : undefined,
    name: first["Description"] ? String(first["Description"]) : undefined,
  };
}

const GUID_RE = /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/;

/** Находит папку (группу, IsFolder=true) в иерархическом справочнике по части имени. */
async function resolveFolder(
  conn: Connection,
  entitySet: string,
  query: string,
): Promise<{ ref: string; name: string }> {
  const { rows } = await fetchAll(
    conn.client,
    entitySet,
    {
      filter: and(contains("Description", query), cmp("IsFolder", "eq", "true")),
      select: ["Ref_Key", "Description"],
    },
    10,
    10,
  );
  if (rows.length === 0) throw new InputError(`Папка «${query}» не найдена в ${entitySet}.`);
  if (rows.length > 1) {
    const names = rows.map((r) => String(r["Description"])).join(", ");
    throw new InputError(`Под «${query}» несколько папок: ${names}. Уточните название.`);
  }
  const r = rows[0] as ODataEntity;
  return { ref: String(r["Ref_Key"]), name: String(r["Description"] ?? "") };
}

/** Папка по ref (GUID) или по имени (резолв). undefined → без родителя. */
async function folderRefOf(
  conn: Connection,
  entitySet: string,
  folder: string | undefined,
): Promise<string | undefined> {
  if (!folder) return undefined;
  return GUID_RE.test(folder.trim())
    ? folder.replace(/[{}]/g, "")
    : (await resolveFolder(conn, entitySet, folder)).ref;
}

export interface GoodsLine {
  nomenclatureRef: string;
  quantity: number;
  price: number;
  vatRate: string;
  /** Содержание строки — печатается в счёте/УПД (для услуг обязательно по смыслу). */
  content?: string | undefined;
  /** Счёт доходов: код плана счетов («90.01.2») или готовый Ref_Key. */
  incomeAccount?: string | undefined;
  /** Счёт расходов/себестоимости: код («90.02.2») или Ref_Key. */
  expenseAccount?: string | undefined;
  /** Исходная строка документа (при правке существующего) — чтобы не терять её поля. */
  source?: Record<string, unknown> | undefined;
  /** Серия и характеристика — Управление торговлей; в Бухгалтерии — отказ. */
  seriesRef?: string | undefined;
  characteristicRef?: string | undefined;
}
type LineAccountsFor = (line: GoodsLine) => Record<string, string>;

/** Счета в строке не заполняются (счёт поставщика, счёт покупателю — проводок нет). */
const noAccounts: LineAccountsFor = () => ({});

const lineSum = (l: GoodsLine): number => round2(l.quantity * l.price);
const rowsTotal = (rows: Array<Record<string, unknown>>): number =>
  Math.round(rows.reduce((s, r) => s + (r["Сумма"] as number), 0) * 100) / 100;

/**
 * Поля исходной строки, которые НЕ переносим: считаем заново (иначе после смены
 * количества/цены останется старая сумма НДС) либо это служебная ссылка.
 */
const NOT_CARRIED_ROW_FIELDS = ["LineNumber", "Сумма", "СуммаНДС", "СуммаСНДС", "Ref_Key"] as const;

/**
 * Слагаемые суммы НДС строки не изменились — значит прежняя сумма налога верна.
 * Её мог поправить бухгалтер, поэтому она переносится; у изменённой строки налог считает
 * withVat (src/odata/money.ts).
 */
function vatInputsUnchanged(l: GoodsLine): boolean {
  const s = l.source;
  if (!s) return false;
  return (
    Number(s["Количество"]) === l.quantity &&
    Number(s["Цена"]) === l.price &&
    String(s["СтавкаНДС"] ?? "БезНДС") === l.vatRate &&
    // Сумму строки мы считаем как количество×цену. Если в исходной строке она была
    // другой (ручная скидка в 1С), то и прежний налог посчитан не от нашей суммы.
    Number(s["Сумма"]) === lineSum(l)
  );
}

/**
 * Прочие поля исходной строки (номенклатурная группа, ГТД, страна происхождения,
 * субконто) — переносим как есть: мы ими не управляем, но терять их нельзя.
 * СуммаНДС переносится только при неизменных количестве/цене/ставке.
 */
export function carriedRowFields(l: GoodsLine): Record<string, unknown> {
  if (!l.source) return {};
  const out: Record<string, unknown> = { ...l.source };
  for (const f of NOT_CARRIED_ROW_FIELDS) delete out[f];
  if (vatInputsUnchanged(l)) out["СуммаНДС"] = l.source["СуммаНДС"];
  return out;
}

/** Характеристик в Бухгалтерии нет: параметр строки — отказ, а не молчаливая потеря. */
function refuseBpCharacteristics(lines: readonly CharacteristicLine[]): void {
  if (namesCharacteristic(lines)) throw new InputError(NO_CHARACTERISTICS_BP);
}

/** Строки табличной части «Товары»/«Услуги» для поступления/реализации (Номенклатура_Key + счета). */
/** Серии — понятие Управления торговлей: в документе Бухгалтерии серию некуда записать, молча терять нельзя. */
function refuseBpSeries(lines: ReadonlyArray<CharacteristicLine & { seriesRef?: string | undefined }>): void {
  refuseBpCharacteristics(lines);
  if (lines.some((l) => l.seriesRef))
    throw new InputError("seriesRef поддерживается только в Управлении торговлей. Ничего не записано.");
}

export function buildGoodsRows(
  lines: GoodsLine[],
  lineAccountsFor: LineAccountsFor,
): Array<Record<string, unknown>> {
  refuseBpSeries(lines);
  return lines.map((l, i) =>
    clean({
      ...carriedRowFields(l),
      LineNumber: i + 1,
      Номенклатура_Key: l.nomenclatureRef,
      // Только когда задано: иначе затёрли бы содержание, перенесённое из исходной строки.
      ...(l.content === undefined ? {} : { Содержание: l.content }),
      Количество: l.quantity,
      Цена: l.price,
      Сумма: lineSum(l),
      СтавкаНДС: l.vatRate,
      ...lineAccountsFor(l),
    }),
  );
}

/** Строки «Товары» для счёта покупателю (полиморфная ссылка Номенклатура+_Type). */
export function buildInvoiceRows(lines: GoodsLine[]): Array<Record<string, unknown>> {
  refuseBpSeries(lines);
  return lines.map((l, i) =>
    clean({
      ...carriedRowFields(l),
      LineNumber: i + 1,
      Номенклатура: l.nomenclatureRef,
      Номенклатура_Type: NOMENCLATURE_TYPE,
      // Только когда задано: иначе затёрли бы содержание, перенесённое из исходной строки.
      ...(l.content === undefined ? {} : { Содержание: l.content }),
      Количество: l.quantity,
      Цена: l.price,
      Сумма: lineSum(l),
      СтавкаНДС: l.vatRate,
    }),
  );
}

/** Строит и создаёт/предпросматривает товарный документ (поступление/реализация). */
async function createGoodsDoc(
  conn: Connection,
  entitySet: string,
  p: {
    orgKey: string;
    counterpartyRef: string;
    contractRef?: string | undefined;
    warehouseKey?: string | undefined;
    date?: string | undefined;
    sumIncludesVat: boolean;
    lines: GoodsLine[];
    settlement?: string | undefined; // СчетУчетаРасчетовСКонтрагентом_Key (шапка)
    bankAccountKey?: string | undefined; // БанковскийСчетОрганизации_Key (есть у реализации)
    lineAccountsFor: LineAccountsFor; // счета строки
    invoiceKey?: string | undefined; // счёт покупателю, по которому реализация (Бухгалтерия)
  },
  confirm: boolean,
) {
  const rows = withVat(buildGoodsRows(p.lines, p.lineAccountsFor), p.sumIncludesVat);
  const payload = clean({
    Date: await docDate(conn, p.date),
    Posted: false,
    Организация_Key: p.orgKey,
    Контрагент_Key: p.counterpartyRef,
    ДоговорКонтрагента_Key: p.contractRef,
    Склад_Key: p.warehouseKey,
    СчетУчетаРасчетовСКонтрагентом_Key: p.settlement,
    БанковскийСчетОрганизации_Key: p.bankAccountKey,
    СуммаВключаетНДС: p.sumIncludesVat,
    СуммаДокумента: documentTotal(rows, p.sumIncludesVat),
    Товары: rows,
  });
  return createOrPreview(conn, entitySet, withInvoiceLink(payload, p.invoiceKey), confirm);
}

/**
 * Поступление услуг в Бухгалтерии: табличная часть «Услуги», вид операции «Услуги», счёт затрат и аналитика строки —
 * src/odata/service-accounts.ts. Счёт расчётов шапки — как у поступления товаров.
 */
async function createServicesPurchase(
  conn: Connection,
  p: {
    organization?: string | undefined;
    counterpartyRef: string;
    contractRef?: string | undefined;
    warehouse?: string | undefined;
    date?: string | undefined;
    sumIncludesVat: boolean;
    services: Array<{
      nomenclatureRef: string;
      quantity: number;
      price: number;
      vatRate: string;
      content?: string | undefined;
      expenseAccount: string;
      costItem?: string | undefined;
      itemGroup?: string | undefined;
      department?: string | undefined;
    }>;
    confirm: boolean;
  },
) {
  const set = await requireEntity(conn, WRITE_DOCUMENTS.purchases, "Документ «Поступление товаров и услуг»");
  const rowProps = new Set(
    (await conn.getMetadata()).entities.get(`${set}_Услуги`)?.properties.map((x) => x.name) ?? [],
  );
  if (!rowProps.has("СчетЗатрат_Key"))
    throw new InputError(
      "В этой базе у поступления нет табличной части «Услуги» со счётом затрат: services не поддерживается. Ничего не записано.",
    );
  const org = await resolveOrg(conn, p.organization);
  const warehouseKey = await resolveWarehouse(conn, p.warehouse);
  const analytics = await serviceRowAccounts(conn, org.key, p.services, rowProps, (sets, label, query) =>
    resolveCatalogItem(conn, sets, label, query),
  );
  const settlement = conn.cfg?.accounting?.strictDefaults
    ? undefined
    : (await resolveDefaultAccounts(conn, ["payable"])).get("payable");
  const rows = withVat(
    p.services.map((l, i) =>
      clean({
        LineNumber: i + 1,
        Номенклатура_Key: l.nomenclatureRef,
        ...(l.content === undefined ? {} : { Содержание: l.content }),
        Количество: l.quantity,
        Цена: l.price,
        Сумма: round2(l.quantity * l.price),
        СтавкаНДС: l.vatRate,
        ...analytics[i],
      }),
    ),
    p.sumIncludesVat,
  );
  const payload = clean({
    Date: await docDate(conn, p.date),
    Posted: false,
    ВидОперации: "Услуги",
    Организация_Key: org.key,
    Контрагент_Key: p.counterpartyRef,
    ДоговорКонтрагента_Key: p.contractRef,
    Склад_Key: warehouseKey,
    СчетУчетаРасчетовСКонтрагентом_Key: settlement,
    СуммаВключаетНДС: p.sumIncludesVat,
    СуммаДокумента: documentTotal(rows, p.sumIncludesVat),
    Услуги: rows,
  });
  return createOrPreview(conn, set, payload, p.confirm);
}

/**
 * Счёт покупателю, по которому идёт реализация (Бухгалтерия): ссылка СчетНаОплатуПокупателю_Key — в шапке и строках,
 * как ставит 1С при вводе на основании. По ней get_unpaid_invoices видит счёт отгруженным. Счёт должен существовать,
 * не быть помеченным и принадлежать тем же организации и контрагенту — иначе ссылка соврала бы. undefined — без счёта.
 */
async function invoiceLinkOf(
  conn: Connection,
  salesSet: string,
  invoiceRef: string | undefined,
  orgKey: string,
  counterpartyRef: string,
): Promise<string | undefined> {
  if (!invoiceRef) return undefined;
  const props = new Set(
    (await conn.getMetadata()).entities.get(salesSet)?.properties.map((p) => p.name) ?? [],
  );
  if (!props.has(INVOICE_LINK))
    throw new InputError(
      `В этой базе документ ${salesSet} не хранит ссылку на счёт покупателю: уберите invoiceRef. Ничего не записано.`,
    );
  const invoiceSet = await requireEntity(
    conn,
    WRITE_DOCUMENTS.customerInvoice,
    "Документ «Счёт на оплату покупателю»",
  );
  const guid = invoiceRef.replace(/[{}']/g, "");
  let inv: ODataEntity;
  try {
    inv = await conn.client.getEntity<ODataEntity>(
      `${invoiceSet}(${odataGuid(guid)})?$format=json&$select=Организация_Key,Контрагент_Key,DeletionMark`,
    );
  } catch (e) {
    if (e instanceof ODataError && e.kind === "not_found")
      throw new InputError(`Счёт ${invoiceRef} не найден среди счетов покупателю. Ничего не записано.`);
    throw e;
  }
  const same = (a: unknown, b: string) =>
    String(a ?? "").toLowerCase() === b.replace(/[{}']/g, "").toLowerCase();
  if (inv["DeletionMark"] === true)
    throw new InputError(`Счёт ${invoiceRef} помечен на удаление. Ничего не записано.`);
  if (!same(inv["Контрагент_Key"], counterpartyRef))
    throw new InputError(
      `Счёт ${invoiceRef} выписан другому контрагенту, чем в реализации: проверьте counterpartyRef. Ничего не записано.`,
    );
  if (!same(inv["Организация_Key"], orgKey))
    throw new InputError(
      `Счёт ${invoiceRef} выписан от другой организации: укажите её в organization. Ничего не записано.`,
    );
  return guid;
}
const INVOICE_LINK = "СчетНаОплатуПокупателю_Key";
/** Ссылка на счёт — в шапку и в каждую строку тех таблиц, которые есть в документе. */
function withInvoiceLink(
  payload: Record<string, unknown>,
  invoiceKey: string | undefined,
): Record<string, unknown> {
  if (!invoiceKey) return payload;
  const linked = { ...payload, [INVOICE_LINK]: invoiceKey };
  for (const section of ["Товары", "Услуги", AGENT_SECTION]) {
    const rows = payload[section] as Array<Record<string, unknown>> | undefined;
    if (rows) Object.assign(linked, { [section]: rows.map((r) => ({ ...r, [INVOICE_LINK]: invoiceKey })) });
  }
  return linked;
}

/**
 * Резолвит счета учёта по каждой номенклатуре: сперва из регистра «Счета учёта
 * номенклатуры», недостающее добивает дефолтами по кодам плана счетов.
 */
async function resolveLineAccounts(
  conn: Connection,
  orgKey: string,
  nomRefs: string[],
  defaults: NomAccounts,
  /** Склад документа: записи регистра по складу и типу склада подходят только ему. */
  warehouseKey?: string,
): Promise<Map<string, NomAccounts>> {
  const map = new Map<string, NomAccounts>();
  const regs = await nomenclatureAccountsMany(conn, orgKey, nomRefs, { warehouseKey });
  for (const ref of new Set(nomRefs)) {
    const reg = regs?.get(ref);
    map.set(ref, {
      goods: reg?.goods ?? defaults.goods,
      incomingVat: reg?.incomingVat ?? defaults.incomingVat,
      outgoingVat: reg?.outgoingVat ?? defaults.outgoingVat,
      income: reg?.income ?? defaults.income,
      expense: reg?.expense ?? defaults.expense,
    });
  }
  return map;
}

/**
 * Делит заданные пользователем счета на готовые ссылки (GUID — берём как есть,
 * нормализуя фигурные скобки) и коды плана счетов, которые надо найти в базе.
 * Ключ карты и элементы codes — исходное значение после trim.
 */
export function splitAccountRefs(values: Array<string | undefined>): {
  refs: Map<string, string>;
  codes: string[];
} {
  const refs = new Map<string, string>();
  const codes = new Set<string>();
  for (const v of values) {
    const t = v?.trim();
    if (!t) continue;
    if (GUID_RE.test(t)) refs.set(t, t.replace(/[{}]/g, ""));
    else codes.add(t);
  }
  return { refs, codes: [...codes] };
}

/**
 * Резолвит заданные пользователем счета: код плана счетов («90.01.2») → Ref_Key,
 * готовый GUID — как есть. Все коды одним запросом; ключ карты — исходная строка
 * после trim. Неизвестный код — ошибка, чтобы не записать документ «мимо» счёта.
 */
async function resolveAccountOverrides(
  conn: Connection,
  values: Array<string | undefined>,
): Promise<Map<string, string>> {
  const { refs, codes } = splitAccountRefs(values);
  if (codes.length === 0) return refs;
  const found = await accountsByCode(conn, codes);
  for (const c of codes) {
    const ref = found.get(c);
    if (!ref)
      throw new InputError(
        `Счёт «${c}» не найден в плане счетов «Хозрасчётный». Укажите код точно как в 1С (напр. 90.01.2) или Ref_Key счёта.`,
      );
    refs.set(c, ref);
  }
  return refs;
}

/** Счета учёта, заданные на уровне документа (применяются ко всем строкам). */
interface DocAccounts {
  income?: string | undefined;
  expense?: string | undefined;
}

/**
 * Готовит счета учёта для товарного документа: счёт расчётов (шапка) и функцию
 * счетов строки по номенклатуре. kind различает поступление (Дт 41 Кт 60) и
 * реализацию (Дт 62 Кт 90, Дт 90 Кт 41). Приоритет счетов доходов/расходов:
 * строка → документ → регистр «Счета учёта номенклатуры» → коды по умолчанию.
 */
export async function goodsAccounts(
  conn: Connection,
  orgKey: string,
  lines: GoodsLine[],
  kind: "purchase" | "shipment" | "service",
  docAccounts?: DocAccounts,
  warehouseKey?: string,
): Promise<{ settlement?: string | undefined; lineAccountsFor: LineAccountsFor }> {
  const accMap = await resolveLineAccounts(
    conn,
    orgKey,
    lines.map((l) => l.nomenclatureRef),
    {},
    warehouseKey,
  );
  const overrides =
    kind === "purchase"
      ? new Map<string, string>()
      : await resolveAccountOverrides(conn, [
          docAccounts?.income,
          docAccounts?.expense,
          ...lines.flatMap((l) => [l.incomeAccount, l.expenseAccount]),
        ]);
  const ref = (v: string | undefined): string | undefined => overrides.get(v?.trim() ?? "");
  const needed = new Set<AccountDefault>(
    conn.cfg?.accounting?.strictDefaults ? [] : [kind === "purchase" ? "payable" : "receivable"],
  );
  for (const l of lines) {
    const a = accMap.get(l.nomenclatureRef);
    if (kind !== "service" && !a?.goods) needed.add("goods");
    if (kind === "purchase") {
      if (l.vatRate !== "БезНДС" && !a?.incomingVat) needed.add("incomingVat");
    } else {
      if (!(ref(l.incomeAccount) ?? ref(docAccounts?.income) ?? a?.income)) needed.add("income");
      if (!(ref(l.expenseAccount) ?? ref(docAccounts?.expense) ?? a?.expense)) needed.add("expense");
      if (l.vatRate !== "БезНДС" && !a?.outgoingVat) needed.add("outgoingVat");
    }
  }
  const defaults = await resolveDefaultAccounts(conn, [...needed]);
  return {
    settlement: defaults.get(kind === "purchase" ? "payable" : "receivable"),
    lineAccountsFor: (l) => {
      const a = accMap.get(l.nomenclatureRef);
      const goods = kind === "service" ? {} : { СчетУчета_Key: a?.goods ?? defaults.get("goods") };
      if (kind === "purchase")
        return clean({
          ...goods,
          ...(l.vatRate !== "БезНДС"
            ? { СчетУчетаНДС_Key: a?.incomingVat ?? defaults.get("incomingVat") }
            : {}),
        }) as Record<string, string>;
      return clean({
        ...goods,
        СчетДоходов_Key:
          ref(l.incomeAccount) ?? ref(docAccounts?.income) ?? a?.income ?? defaults.get("income"),
        СчетРасходов_Key:
          ref(l.expenseAccount) ?? ref(docAccounts?.expense) ?? a?.expense ?? defaults.get("expense"),
        ...(l.vatRate !== "БезНДС"
          ? { СчетУчетаНДСПоРеализации_Key: a?.outgoingVat ?? defaults.get("outgoingVat") }
          : {}),
      }) as Record<string, string>;
    },
  };
}

/**
 * Счёт учёта товаров (41.01) на строку — для складских документов без расчётов
 * с контрагентом (перемещение/оприходование/списание/инвентаризация).
 */
async function goodsOnlyAccounts(
  conn: Connection,
  orgKey: string,
  lines: GoodsLine[],
  warehouseKey?: string,
): Promise<(nomRef: string) => Record<string, string>> {
  return (await goodsOnlyAccountsFor(conn, orgKey, lines, [warehouseKey]))[0]!;
}

/** То же для нескольких складов одним чтением регистра (перемещение: отправитель и получатель). */
async function goodsOnlyAccountsFor(
  conn: Connection,
  orgKey: string,
  lines: GoodsLine[],
  warehouses: ReadonlyArray<string | undefined>,
): Promise<Array<(nomRef: string) => Record<string, string>>> {
  const refs = lines.map((l) => l.nomenclatureRef);
  const regs = await nomenclatureAccountsByWarehouses(conn, orgKey, refs, warehouses);
  const goodsOf = (i: number, ref: string) => regs?.[i]?.get(ref)?.goods;
  const needsGoods = warehouses.some((_, i) => refs.some((r) => !goodsOf(i, r)));
  const defaults = await resolveDefaultAccounts(conn, needsGoods ? ["goods"] : []);
  return warehouses.map(
    (_, i) => (nomRef: string) =>
      clean({ СчетУчета_Key: goodsOf(i, nomRef) ?? defaults.get("goods") }) as Record<string, string>,
  );
}

/**
 * Счета перемещения: СчетУчета_Key — по складу-отправителю, НовыйСчетУчета_Key — по складу-получателю, одним чтением
 * регистра. Без НовыйСчетУчета_Key БП не проводит перемещение: «Не заполнен счёт дебета» (проверено на ip
 * 24.11.2026). Поля нет в схеме или нет получателя — только счёт отправителя.
 */
async function transferAccounts(
  conn: Connection,
  entitySet: string,
  orgKey: string,
  lines: GoodsLine[],
  fromKey: string | undefined,
  toKey: string | undefined,
): Promise<(nomRef: string) => Record<string, string>> {
  const rowProps = (await conn.getMetadata()).entities.get(`${entitySet}_Товары`)?.properties ?? [];
  if (!toKey || !rowProps.some((p) => p.name === "НовыйСчетУчета_Key"))
    return goodsOnlyAccounts(conn, orgKey, lines, fromKey);
  const [from, to] = await goodsOnlyAccountsFor(conn, orgKey, lines, [fromKey, toKey]);
  return (nomRef) => {
    const receiver = to!(nomRef)["СчетУчета_Key"];
    return { ...from!(nomRef), ...(receiver ? { НовыйСчетУчета_Key: receiver } : {}) };
  };
}

const EMPTY_GUID = "00000000-0000-0000-0000-000000000000";
/** Непустая ссылка строкой; пустой GUID и пустая строка → undefined. */
const refOrUndefined = (v: unknown): string | undefined => {
  const s = typeof v === "string" ? v.replace(/[{}']/g, "") : "";
  return s && s !== EMPTY_GUID ? s : undefined;
};

/**
 * Разбирает строку ТЧ документа в GoodsLine, сохраняя исходную строку в source:
 * при пересборке ТЧ (add/remove/update_document_lines) содержание, счета и прочие
 * поля строки должны пережить правку, а не обнулиться.
 */
export function lineFromRow(r: Record<string, unknown>): GoodsLine {
  return {
    nomenclatureRef: String(r["Номенклатура_Key"] ?? r["Номенклатура"] ?? ""),
    quantity: Number(r["Количество"] ?? 0),
    price: Number(r["Цена"] ?? 0),
    vatRate: String(r["СтавкаНДС"] ?? "БезНДС"),
    content: (r["Содержание"] as string) || undefined,
    incomeAccount: refOrUndefined(r["СчетДоходов_Key"]),
    expenseAccount: refOrUndefined(r["СчетРасходов_Key"]),
    source: r,
  };
}

/**
 * Замена строк целиком: новая строка наследует поля прежней строки с той же номенклатурой (содержание, счета доходов
 * и расходов, субконто, ГТД) — иначе «поменяй цену» стирала бы их. Только при однозначной паре: номенклатура
 * встречается ровно один раз и среди прежних строк, и среди новых. Повтор номенклатуры (одна услуга «Разработка» и
 * «Хостинг» с разным содержанием) — без переноса, как раньше: угаданная пара напечатала бы в УПД чужое содержание.
 * Номенклатура, количество, цена, ставка и заданные в строке content и счета — из новой строки.
 */
export function inheritPreviousRows(lines: GoodsLine[], previous: GoodsLine[]): GoodsLine[] {
  const count = (list: GoodsLine[]) => {
    const m = new Map<string, number>();
    for (const l of list)
      m.set(l.nomenclatureRef.toLowerCase(), (m.get(l.nomenclatureRef.toLowerCase()) ?? 0) + 1);
    return m;
  };
  const before = count(previous);
  const after = count(lines);
  return lines.map((l) => {
    const key = l.nomenclatureRef.toLowerCase();
    if (before.get(key) !== 1 || after.get(key) !== 1) return l;
    const match = previous.find((p) => p.nomenclatureRef.toLowerCase() === key);
    if (!match?.source) return l;
    return {
      ...l,
      source: match.source,
      content: l.content ?? match.content,
      incomeAccount: l.incomeAccount ?? match.incomeAccount,
      expenseAccount: l.expenseAccount ?? match.expenseAccount,
    };
  });
}

/** Табличная часть документа, в которой лежат позиции. */
export type Section = "Товары" | "Услуги";

/**
 * Определяет табличную часть документа. У реализации их две: «Товары» и «Услуги»,
 * и заполнена ровно одна — акт услуг (ВидОперации=Услуги) живёт в «Услугах».
 * Ориентируемся сперва на факт (где есть строки), затем на тип и вид операции —
 * у пустого документа строк ещё нет.
 */
export function pickSection(
  doc: { goods?: unknown[] | undefined; services?: unknown[] | undefined },
  hints: { servicesAct: boolean; operationKind?: unknown },
): Section {
  if (doc.services?.length) return "Услуги";
  if (doc.goods?.length) return "Товары";
  if (hints.servicesAct) return "Услуги";
  return hints.operationKind === "Услуги" ? "Услуги" : "Товары";
}

/** Строки табличной части документа (пустой массив, если ТЧ нет или она пуста). */
export function sectionRows(doc: Record<string, unknown>, section: Section): Array<Record<string, unknown>> {
  return (doc[section] as Array<Record<string, unknown>> | undefined) ?? [];
}

/** Вторая табличная часть — та, которую сейчас не правим. */
const otherSection = (s: Section): Section => (s === "Товары" ? "Услуги" : "Товары");

/** Услуги комитентов (агентская схема в Бухгалтерии): правка строк их не меняет, но в сумму документа они входят. */
const AGENT_SECTION = "АгентскиеУслуги";
const agentRows = (doc: Record<string, unknown>): Array<Record<string, unknown>> =>
  (doc[AGENT_SECTION] as Array<Record<string, unknown>> | undefined) ?? [];

/**
 * Строки «Агентские услуги» акта Бухгалтерии: комитент, договор с ним и счёт 76.09, как во всех 2634 таких строках рабочей
 * базы. Договор обязателен и должен быть с комитентом: иначе проводка ушла бы на чужой договор.
 */
async function agentServiceRows(
  conn: Connection,
  set: string,
  orgKey: string,
  lines: ReadonlyArray<
    GoodsLine & { principalRef?: string | undefined; principalContractRef?: string | undefined }
  >,
  strayContract: boolean,
): Promise<Array<Record<string, unknown>>> {
  if (strayContract)
    throw new InputError("principalContractRef — только вместе с principalRef. Ничего не записано.");
  if (!lines.length) return [];
  if (!(await conn.getMetadata()).entities.has(`${set}_${AGENT_SECTION}`))
    throw new InputError(
      "В реализации этой базы нет таблицы «Агентские услуги»: включите продажу услуг комитентов в 1С. Ничего не записано.",
    );
  const contracts = await readByRefs(
    conn,
    "Catalog_ДоговорыКонтрагентов",
    lines.flatMap((l) => (l.principalContractRef ? [l.principalContractRef.toLowerCase()] : [])),
    ["Ref_Key", "Owner_Key", "Организация_Key", "ВидДоговора", "DeletionMark"],
  );
  const account = (await accountsByCode(conn, ["76.09"])).get("76.09");
  if (!account) throw new InputError("Счёт 76.09 не найден в плане счетов. Ничего не записано.");
  return lines.map((l, i) => {
    const c = l.principalContractRef ? contracts.get(l.principalContractRef.toLowerCase()) : undefined;
    const why = !l.principalContractRef
      ? "укажите principalContractRef — договор с комитентом"
      : !c || c["DeletionMark"] === true
        ? `договор ${l.principalContractRef} не найден или помечен на удаление`
        : String(c["Owner_Key"]).toLowerCase() !== l.principalRef!.toLowerCase()
          ? "договор — не этого комитента"
          : c["Организация_Key"] !== orgKey
            ? "договор — другой организации"
            : c["ВидДоговора"] !== "СКомитентом"
              ? `вид договора «${String(c["ВидДоговора"])}», а нужен «С комитентом»`
              : undefined;
    if (why) throw new InputError(`Строка комитента ${i + 1}: ${why}. Ничего не записано.`);
    return clean({
      LineNumber: i + 1,
      Номенклатура_Key: l.nomenclatureRef,
      Содержание: l.content,
      Количество: l.quantity,
      Цена: l.price,
      Сумма: lineSum(l),
      СтавкаНДС: l.vatRate,
      Контрагент_Key: l.principalRef,
      ДоговорКонтрагента_Key: l.principalContractRef,
      СчетРасчетов_Key: account,
    });
  });
}

/** Сумма строк, которые правка таблицы section не трогает: вторая табличная часть и агентские услуги. */
const untouchedTotal = (doc: Record<string, unknown>, section: Section): number =>
  documentTotal([...sectionRows(doc, otherSection(section)), ...agentRows(doc)], includesVat(doc));

/** Признак «сумма включает НДС» документа; у документов без него налог в сумму не добавляется. */
const includesVat = (doc: Record<string, unknown>): boolean => doc["СуммаВключаетНДС"] !== false;

/**
 * Читает документ: организация, проведён ли, заполненная ТЧ и её строки.
 * otherTotal — сумма остальных табличных частей («Товары» или «Услуги», «АгентскиеУслуги»): их мы не трогаем,
 * но в СуммаДокумента они входят.
 */
async function getDocInfo(
  conn: Connection,
  entitySet: string,
  guid: string,
): Promise<{
  orgKey: string;
  /** Склад шапки (у перемещения — отправитель): по нему подбираются записи регистра счетов по складу. */
  warehouseKey: string | undefined;
  /** Склад-получатель перемещения. */
  receiverKey: string | undefined;
  posted: boolean;
  lines: GoodsLine[];
  section: Section;
  otherTotal: number;
  /** Строк во второй табличной части: у поступления с товарами и услугами сразу правка отказывает. */
  otherCount: number;
  /** Строк «Агентские услуги»: коннектор их не правит. */
  agentCount: number;
  /** Счёт покупателю в шапке реализации (Бухгалтерия): новые строки получают ту же ссылку. */
  invoiceKey: string | undefined;
  sumIncludesVat: boolean;
}> {
  const doc = await conn.client.getEntity(`${entitySet}(guid'${guid}')${buildQuery({})}`);
  const section = pickSection(
    {
      goods: doc["Товары"] as unknown[] | undefined,
      services: doc["Услуги"] as unknown[] | undefined,
    },
    {
      servicesAct: (WRITE_DOCUMENTS.servicesAct as readonly string[]).includes(entitySet),
      operationKind: doc["ВидОперации"],
    },
  );
  return {
    orgKey: String(doc["Организация_Key"] ?? ""),
    warehouseKey: refOrUndefined(doc["Склад_Key"] ?? doc["СкладОтправитель_Key"]),
    receiverKey: refOrUndefined(doc["СкладПолучатель_Key"]),
    posted: doc["Posted"] === true,
    lines: sectionRows(doc, section).map(lineFromRow),
    section,
    otherTotal: untouchedTotal(doc, section),
    otherCount: sectionRows(doc, otherSection(section)).length,
    agentCount: agentRows(doc).length,
    invoiceKey: refOrUndefined(doc["СчетНаОплатуПокупателю_Key"]),
    sumIncludesVat: includesVat(doc),
  };
}

/**
 * Реквизиты шапки, которые в копию не переносим: они принадлежат исходному
 * документу. Number отсутствует намеренно — 1С автонумерует новый документ,
 * только если Number не передан вовсе.
 */
const NOT_COPIED_DOC_FIELDS = [
  "Ref_Key",
  "Number",
  "Posted",
  "DeletionMark",
  "DataVersion",
  "СсылочныйИдентификатор",
] as const;

/**
 * Поля строк ТЧ, которые не копируем: идентификаторы строк связывают строку с
 * исходным документом и его «потомками» — в копии они должны быть своими.
 */
const NOT_COPIED_ROW_FIELDS = ["Ref_Key", "ИдентификаторСтроки", "ИдентификаторРодительскойСтроки"] as const;

/**
 * Готовит прочитанный документ к записи как нового: убирает служебные поля 1С,
 * технические ключи OData (odata.metadata, *@navigationLinkUrl) и идентификаторы
 * строк табличных частей. Остальное переносится как есть — в этом и смысл копии.
 */
export function stripForCopy(entity: Record<string, unknown>): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(entity)) {
    if (key.startsWith("odata.") || key.includes("@")) continue;
    if ((NOT_COPIED_DOC_FIELDS as readonly string[]).includes(key)) continue;
    if (Array.isArray(value)) {
      out[key] = value.map((row) => {
        if (!row || typeof row !== "object") return row;
        const copy: Record<string, unknown> = { ...(row as Record<string, unknown>) };
        for (const f of NOT_COPIED_ROW_FIELDS) delete copy[f];
        return copy;
      });
      continue;
    }
    out[key] = value;
  }
  return out;
}

/** Переопределение полей одной строки табличной части по её номеру. */
export interface LineOverride {
  lineNumber: number;
  fields: Record<string, unknown>;
}

/**
 * Применяет переопределения к строкам ТЧ по номеру строки. Номер, которого нет
 * в документе, — ошибка ввода: молча проигнорировать правку суммы нельзя.
 */
export function applyLineOverrides(
  rows: Array<Record<string, unknown>>,
  overrides: LineOverride[],
): Array<Record<string, unknown>> {
  const byNumber = new Map(overrides.map((o) => [o.lineNumber, o.fields]));
  const missing = overrides.filter((o) => o.lineNumber < 1 || o.lineNumber > rows.length);
  if (missing.length) {
    throw new InputError(
      `В документе ${rows.length} строк(и), а правка задана для строки ${missing
        .map((m) => m.lineNumber)
        .join(", ")}.`,
    );
  }
  return rows.map((row, i) => ({ ...row, ...(byNumber.get(i + 1) ?? {}) }));
}

/**
 * Сумма документа по строкам ТЧ. undefined, если хотя бы у одной строки нет
 * числовой «Суммы» — тогда пересчитывать нельзя и сумму оставляем исходную.
 */
export function totalFromRows(rows: Array<Record<string, unknown>>): number | undefined {
  let sum = 0;
  for (const row of rows) {
    const v = row["Сумма"];
    const n = typeof v === "number" ? v : typeof v === "string" ? Number(v) : NaN;
    if (!Number.isFinite(n)) return undefined;
    sum += n;
  }
  return Math.round(sum * 100) / 100;
}

/** Читает документ-основание счёта-фактуры: организация, контрагент, договор, суммы, НДС. */
async function invoiceBasis(
  conn: Connection,
  entitySet: string,
  ref: string,
): Promise<{ org: string; counterparty: string; contract?: string; total: number; vat: number }> {
  const guid = ref.replace(/[{}']/g, "");
  const doc = await conn.client.getEntity(`${entitySet}(guid'${guid}')${buildQuery({})}`);
  // НДС собираем по ОБЕИМ табличным частям: акт услуг (create_act) живёт в
  // «Услугах», и чтение одних «Товаров» давало счёт-фактуру с нулевым НДС.
  const rows = [...sectionRows(doc, "Товары"), ...sectionRows(doc, "Услуги")];
  const vat = Math.round(rows.reduce((s, r) => s + Number(r["СуммаНДС"] ?? 0), 0) * 100) / 100;
  return {
    org: String(doc["Организация_Key"] ?? ""),
    counterparty: String(doc["Контрагент_Key"] ?? doc["Контрагент"] ?? ""),
    contract: (doc["ДоговорКонтрагента_Key"] as string) || undefined,
    total: Number(doc["СуммаДокумента"] ?? 0),
    vat,
  };
}

/**
 * Собирает строки табличной части под тип документа (счёт/поступление/реализация/акт).
 * section — куда пойдут строки: для «Услуг» счёт учёта 41 не ставится (склада нет).
 */
/**
 * Отказ правки строк поступления (Бухгалтерия) до записи. Документ с товарами и услугами сразу: какую табличную часть
 * правят, не определить (на рабочих базах таких нет, 1С так их не оформляет). Счета доходов и расходов в строке
 * поступления неприменимы, а счёт затрат строки услуг правка не меняет (новая строка берёт его у прежних) — заданный
 * счёт пропал бы молча. undefined — можно править.
 */
function purchaseEditRefusal(
  entitySet: string,
  info: { otherCount: number; lines: GoodsLine[]; section: Section },
  userLines: ReadonlyArray<{ incomeAccount?: string | undefined; expenseAccount?: string | undefined }>,
): string | undefined {
  // Авансовый отчёт и требование-накладная: правку строк коннектор не ведёт (их таблицы — «Прочее», «Материалы»).
  if (
    (WRITE_DOCUMENTS.advanceReport as readonly string[]).includes(entitySet) ||
    (WRITE_DOCUMENTS.requisition as readonly string[]).includes(entitySet)
  )
    return "Правка строк авансового отчёта и требования-накладной не поддерживается: пометьте документ на удаление (write.entity.mark_for_deletion) и создайте заново. Ничего не записано.";
  // Возврат поставщику считается как поступление (Дт 60 Кт 41): счета доходов и расходов в его строке тоже не действуют.
  if ((WRITE_DOCUMENTS.returnToSupplier as readonly string[]).includes(entitySet))
    return userLines.some((l) => l.incomeAccount?.trim() || l.expenseAccount?.trim())
      ? "В строке возврата поставщику incomeAccount и expenseAccount не применяются: счета строки берутся из регистра счетов номенклатуры. Уберите их. Ничего не записано."
      : undefined;
  if (!(WRITE_DOCUMENTS.purchases as readonly string[]).includes(entitySet)) return undefined;
  if (info.otherCount > 0 && info.lines.length > 0)
    return "В поступлении заполнены и «Товары», и «Услуги»: какую табличную часть править, не определить. Измените строки в 1С. Ничего не записано.";
  if (userLines.some((l) => l.incomeAccount?.trim() || l.expenseAccount?.trim()))
    return info.section === "Услуги"
      ? "В строке поступления incomeAccount и expenseAccount не применяются: счёт затрат строки услуг правка берёт у строк документа, другой счёт задайте в 1С или создайте поступление заново через create_purchase с services. Ничего не записано."
      : "В строке поступления товаров incomeAccount и expenseAccount не применяются: счёт учёта товаров берётся из регистра счетов номенклатуры. Уберите их. Ничего не записано.";
  return undefined;
}

/**
 * Строки табличной части при правке документа. У реализации, связанной со счётом покупателю (ссылка в шапке),
 * строка без ссылки получает её — как строки, которые поставила 1С или create_shipment с invoiceRef.
 */
async function buildSectionRows(
  conn: Connection,
  entitySet: string,
  orgKey: string,
  lines: GoodsLine[],
  section: Section,
  warehouseKey?: string,
  receiverKey?: string,
  invoiceKey?: string,
  /** Строки документа до правки: у них новая строка услуг берёт счёт затрат и статью. */
  previous?: GoodsLine[],
  sumIncludesVat = true,
): Promise<{ rows: Array<Record<string, unknown>>; total: number } | undefined> {
  const plain = await buildSectionRowsOf(
    conn,
    entitySet,
    orgKey,
    lines,
    section,
    warehouseKey,
    receiverKey,
    previous,
  );
  if (!plain) return undefined;
  const rows = withVat(plain, sumIncludesVat);
  const built = { rows, total: documentTotal(rows, sumIncludesVat) };
  if (!invoiceKey) return built;
  return {
    ...built,
    rows: built.rows.map((r) => (refOrUndefined(r[INVOICE_LINK]) ? r : { ...r, [INVOICE_LINK]: invoiceKey })),
  };
}

async function buildSectionRowsOf(
  conn: Connection,
  entitySet: string,
  orgKey: string,
  lines: GoodsLine[],
  section: Section,
  warehouseKey?: string,
  /** Склад-получатель перемещения: по нему — НовыйСчетУчета_Key строк. */
  receiverKey?: string,
  previous?: GoodsLine[],
): Promise<Array<Record<string, unknown>> | undefined> {
  const inList = (arr: readonly string[]): boolean => arr.includes(entitySet);
  if (inList(WRITE_DOCUMENTS.customerInvoice)) {
    const rows = buildInvoiceRows(lines);
    return rows;
  }
  if (inList(WRITE_DOCUMENTS.servicesAct)) {
    const { lineAccountsFor } = await goodsAccounts(conn, orgKey, lines, "service");
    const rows = buildGoodsRows(lines, lineAccountsFor);
    return rows;
  }
  // Реализация/поступление и возвраты: возврат покупателя считается как реализация
  // (Дт 90/62), возврат поставщику — как поступление (Дт 41/19).
  if (
    inList(WRITE_DOCUMENTS.purchases) ||
    inList(WRITE_DOCUMENTS.sales) ||
    inList(WRITE_DOCUMENTS.returnFromCustomer) ||
    inList(WRITE_DOCUMENTS.returnToSupplier)
  ) {
    const sale = inList(WRITE_DOCUMENTS.sales) || inList(WRITE_DOCUMENTS.returnFromCustomer);
    if (!sale && section === "Услуги") return purchaseServiceRows(conn, orgKey, lines, previous ?? lines);
    const kind = sale ? (section === "Услуги" ? "service" : "shipment") : "purchase";
    const { lineAccountsFor } = await goodsAccounts(conn, orgKey, lines, kind, undefined, warehouseKey);
    const rows = buildGoodsRows(lines, lineAccountsFor);
    return rows;
  }
  if (
    inList(WRITE_DOCUMENTS.surplus) ||
    inList(WRITE_DOCUMENTS.writeoff) ||
    inList(WRITE_DOCUMENTS.transfer)
  ) {
    const lineAcc = inList(WRITE_DOCUMENTS.transfer)
      ? await transferAccounts(conn, entitySet, orgKey, lines, warehouseKey, receiverKey)
      : await goodsOnlyAccounts(conn, orgKey, lines, warehouseKey);
    const withSum = !inList(WRITE_DOCUMENTS.transfer); // у перемещения в ТЧ нет суммы
    const rows = lines.map((l, i) =>
      clean({
        ...carriedRowFields(l),
        LineNumber: i + 1,
        Номенклатура_Key: l.nomenclatureRef,
        ...(l.content === undefined ? {} : { Содержание: l.content }),
        Количество: l.quantity,
        Цена: l.price,
        ...(withSum ? { Сумма: lineSum(l) } : {}),
        ...lineAcc(l.nomenclatureRef),
      }),
    );
    return rows;
  }
  return undefined;
}

/**
 * Строки «Услуги» поступления при правке (добавить, удалить, заменить строки). Строка, перенесённая из документа,
 * сохраняет свои счета, субконто, подразделение, признаки НДС и УСН (carriedRowFields) — её не трогаем, и счёт НДС
 * тоже. Новая строка берёт счёт затрат и аналитику у строк документа до правки, только если у всех они одинаковы:
 * иначе неизвестно, к какой статье её отнести, — отказ. Её счёт НДС — как при создании (serviceVatAccounts). Счёт
 * товаров (СчетУчета_Key) сюда не пишется: в строке услуг его нет.
 */
async function purchaseServiceRows(
  conn: Connection,
  orgKey: string,
  lines: GoodsLine[],
  previous: GoodsLine[],
): Promise<Array<Record<string, unknown>>> {
  refuseBpSeries(lines);
  const sources = previous.flatMap((l) => (l.source ? [l.source] : []));
  const pick = (r: Record<string, unknown>) =>
    JSON.stringify(SERVICE_ANALYTIC_FIELDS.map((f) => r[f] ?? null));
  const variants = new Set(sources.map(pick));
  const fresh = lines.filter((l) => !l.source);
  if (fresh.length && variants.size !== 1)
    throw new InputError(
      variants.size === 0
        ? "Новая строка услуг: счёт затрат и статью взять не у кого — в документе нет строк услуг. Создайте поступление заново через create_purchase с services. Ничего не записано."
        : "Новая строка услуг: у строк документа разные счета затрат или статьи, к какой отнести новую — неизвестно. Добавьте её в 1С или создайте отдельное поступление через create_purchase с services. Ничего не записано.",
    );
  const template = sources[0]
    ? Object.fromEntries(
        SERVICE_ANALYTIC_FIELDS.flatMap((f) => (sources[0]![f] === undefined ? [] : [[f, sources[0]![f]]])),
      )
    : {};
  const vatOf = await serviceVatAccounts(
    conn,
    orgKey,
    fresh.map((l) => l.nomenclatureRef),
  );
  const rows = lines.map((l, i) =>
    clean({
      ...(l.source ? {} : { ...template, СчетУчетаНДС_Key: vatOf(l.nomenclatureRef) }),
      ...carriedRowFields(l),
      LineNumber: i + 1,
      Номенклатура_Key: l.nomenclatureRef,
      ...(l.content === undefined ? {} : { Содержание: l.content }),
      Количество: l.quantity,
      Цена: l.price,
      Сумма: lineSum(l),
      СтавкаНДС: l.vatRate,
    }),
  );
  return rows;
}

/**
 * Банковский счёт организации. Приоритет: явный Ref_Key → поиск по названию/номеру →
 * ОСНОВНОЙ счёт организации → первый по алфавиту. Раньше без названия брался
 * произвольный счёт (rows[0] без сортировки) — на счёте и в акте печатались
 * реквизиты не того банка.
 */
export async function resolveOrgBankAccount(
  conn: Connection,
  orgKey: string,
  query: string | undefined,
): Promise<string | undefined> {
  const q = query?.trim();
  if (q && GUID_RE.test(q)) return q.replace(/[{}]/g, "");
  if (!q) {
    const main = await mainOrgBankAccount(conn, orgKey);
    if (main) return main;
    // Подбор не удался — не критично: 1С подставит счёт организации по умолчанию. Из неполного
    // списка «первый по алфавиту» был бы случайным счётом, поэтому тогда не подставляем ничего.
    const list = await orgBankAccounts(conn, orgKey).catch((e: unknown) => {
      reportGap("банковский счёт организации не подобран: 1С не ответила на чтение счетов", e);
      return undefined;
    });
    return list && !list.truncated ? list.accounts[0]?.ref : undefined;
  }
  // Ошибка чтения — не «счёта нет»: пусть дойдёт до пользователя как есть (#54).
  const { accounts, truncated } = await orgBankAccounts(conn, orgKey);
  const needle = q.toLowerCase();
  const hits = accounts.filter((a) => a.name.toLowerCase().includes(needle) || a.number.includes(q));
  // Список счетов обрезан: нужного может не быть в прочитанной части, а единственное совпадение —
  // не гарантия единственности. Без явного Ref_Key принимаем только точный номер счёта.
  if (truncated) {
    const exact = hits.filter((a) => a.number === q);
    if (exact.length === 1) return exact[0]!.ref;
    throw new InputError(
      `Банковский счёт организации «${q}»: в базе больше ${ORG_BANK_ACCOUNTS_MAX} банковских счетов, ` +
        "прочитана только часть, поэтому по названию счёт не подобрать. Укажите полный номер счёта или его Ref_Key.",
    );
  }
  if (hits.length === 1) return hits[0]?.ref;
  if (hits.length === 0) {
    const known = accounts.map((a) => a.name).join("; ");
    throw new InputError(
      `Банковский счёт организации «${q}» не найден.` +
        (known ? ` Есть: ${known}.` : " У организации нет счетов."),
    );
  }
  // Несколько совпадений: основной среди них — берём его, иначе просим уточнить.
  const main = await mainOrgBankAccount(conn, orgKey);
  const preferred = hits.find((a) => a.ref === main);
  if (preferred) return preferred.ref;
  throw new InputError(
    `Под «${q}» подходит несколько счетов организации: ${hits.map((a) => a.name).join("; ")}. Уточните номер счёта.`,
  );
}

/**
 * Банковские счета организации списком.
 *
 * Владелец счёта — полиморфная ссылка Owner (+ Owner_Type). Сравнивать саму Owner
 * в $filter 1С не даёт: «Нельзя сравнивать поля неограниченной длины и поля
 * несовместимых типов» (HTTP 500). Зато Owner_Type — обычная строка, ею и сужаем
 * выборку до счетов организаций, а конкретного владельца сверяем на клиенте.
 * Отбор по названию тоже клиентский: substringof по Description 1С отклоняет
 * по той же причине.
 */
/** Сколько банковских счетов (всех организаций) читаем для подбора по названию. */
const ORG_BANK_ACCOUNTS_MAX = 1000;

async function orgBankAccounts(
  conn: Connection,
  orgKey: string,
): Promise<{ accounts: Array<{ ref: string; name: string; number: string }>; truncated: boolean }> {
  const available = await conn.available();
  const set = resolveEntity(CATALOGS.bankAccounts, available);
  if (!set) return { accounts: [], truncated: false };
  const orgSet = resolveEntity(CATALOGS.organizations, available);
  const filter = and(
    orgSet ? cmp("Owner_Type", "eq", odataString(`StandardODATA.${orgSet}`)) : undefined,
    cmp("DeletionMark", "eq", "false"),
  );
  const { rows, truncated } = await fetchAll(
    conn.client,
    set,
    { filter, select: ["Ref_Key", "Description", "НомерСчета", "Owner"] },
    conn.behavior.pageSize,
    ORG_BANK_ACCOUNTS_MAX,
  );
  const accounts = rows
    .filter((r) => String(r["Owner"] ?? "") === orgKey)
    .map((r) => ({
      ref: String(r["Ref_Key"] ?? ""),
      name: String(r["Description"] ?? ""),
      number: String(r["НомерСчета"] ?? ""),
    }))
    .sort((a, b) => a.name.localeCompare(b.name, "ru"));
  return { accounts, truncated };
}

/** Основной банковский счёт организации (реквизит ОсновнойБанковскийСчет). */
async function mainOrgBankAccount(conn: Connection, orgKey: string): Promise<string | undefined> {
  const orgSet = resolveEntity(CATALOGS.organizations, await conn.available());
  if (!orgSet) return undefined;
  try {
    const org = await conn.client.getEntity(
      `${orgSet}(guid'${orgKey.replace(/[{}']/g, "")}')${buildQuery({ select: ["ОсновнойБанковскийСчет_Key"] })}`,
    );
    return refOrUndefined(org["ОсновнойБанковскийСчет_Key"]);
  } catch {
    return undefined;
  }
}

/** Валюта документа по умолчанию: код 643 (рубль), иначе — единственная в справочнике. */
export async function resolveDefaultCurrency(
  conn: Connection,
  /** true — сбой чтения бросается: иначе он выглядел бы как «рубля нет», и объект создался бы без валюты. */
  strict = false,
): Promise<string | undefined> {
  const set = resolveEntity(CATALOGS.currencies, await conn.available());
  if (!set) return undefined;
  try {
    const byCode = await fetchAll(
      conn.client,
      set,
      { filter: cmp("Code", "eq", odataString("643")), select: ["Ref_Key"] },
      2,
      2,
    );
    if (byCode.rows[0]) return String(byCode.rows[0]["Ref_Key"]);
    const all = await fetchAll(conn.client, set, { select: ["Ref_Key"] }, 2, 2);
    return all.rows.length === 1 ? String((all.rows[0] as ODataEntity)["Ref_Key"]) : undefined;
  } catch (e) {
    if (strict) throw e;
    return undefined;
  }
}

/** Сверка версии у правок: читает её patchOrPreview (src/odata/version-context.ts). */
const editVersionField = expectedDocumentVersion
  .optional()
  .describe(
    "dataVersion из предпросмотра: перед записью версия читается заново, и если объект изменили — отказ",
  );
export const confirmField = z
  .boolean()
  .default(false)
  .describe(
    "false (по умолчанию) — только предпросмотр (dry-run), запись НЕ выполняется. " +
      "true — выполнить создание. Сначала всегда показывайте dry-run и получайте согласие пользователя; " +
      "при подтверждении передавайте operationId из результата предпросмотра и те же аргументы. После таймаута " +
      "повторяйте подтверждение с тем же id, не создавая новый предпросмотр.",
  );

const contentField = z
  .string()
  .optional()
  .describe(
    "Содержание строки (реквизит «Содержание») — именно этот текст печатается в счёте и УПД. " +
      "Для услуг заполняйте обязательно, напр. «Услуги согласно приложению № 4 от 01.10.2025 г. " +
      "к договору № 87 от 01.12.2023 г. за июль 2026 г.». 1С сама это поле НЕ заполняет.",
  );

const incomeAccountField = z
  .string()
  .optional()
  .describe(
    "Счёт доходов — код плана счетов как в 1С (напр. «90.01.1» или «90.01.2») либо Ref_Key счёта. " +
      "Без указания берётся из регистра «Счета учёта номенклатуры», иначе 90.01.1.",
  );

const expenseAccountField = z
  .string()
  .optional()
  .describe(
    "Счёт расходов (себестоимости) — код как в 1С (напр. «90.02.1» или «90.02.2») либо Ref_Key. " +
      "Без указания берётся из регистра «Счета учёта номенклатуры», иначе 90.02.1.",
  );

const personBankAccountField = z
  .string()
  .optional()
  .describe(
    "Бухгалтерия, подотчётное лицо: его банковский счёт (карта) — номер, последние цифры или Ref_Key. Без указания — " +
      "единственный счёт лица в справочнике «Банковские счета»",
  );

/** ИНН физического лица — для ИННПолучателя платёжки подотчётному лицу; нет поля или пусто — undefined. */
async function personInnOf(conn: Connection, ref: string): Promise<string | undefined> {
  const props = new Set(
    (await conn.getMetadata()).entities.get("Catalog_ФизическиеЛица")?.properties.map((p) => p.name) ?? [],
  );
  if (!props.has("ИНН")) return undefined;
  const p = await conn.client.getEntity<ODataEntity>(
    `Catalog_ФизическиеЛица(${odataGuid(ref)})?$format=json&$select=ИНН`,
  );
  return typeof p["ИНН"] === "string" && p["ИНН"].trim() ? p["ИНН"].trim() : undefined;
}

/**
 * Чек авансового отчёта, уже включённый в другой непомеченный отчёт того же лица (тот же номер и дата документа
 * расхода), — предупреждение: так один расход не возместят дважды. Запись не запрещается: номер чека не уникален.
 * Строки без номера и даты не проверяются; ошибка проверки — заметка, а не отказ.
 */
async function advanceReceiptDuplicates(
  conn: Connection,
  set: string,
  personRef: string,
  expenses: ReadonlyArray<{ documentNumber?: string | undefined; documentDate?: string | undefined }>,
): Promise<string[]> {
  const keyed = expenses.filter((e) => e.documentNumber?.trim() && e.documentDate);
  if (!keyed.length) return [];
  try {
    const { rows } = await fetchAll<ODataEntity>(
      conn.client,
      `${set}_Прочее`,
      {
        filter: or(
          ...keyed
            .slice(0, 20)
            .map((e) =>
              and(
                cmp("НомерВходящегоДокумента", "eq", odataString(e.documentNumber!.trim())),
                cmp("ДатаВходящегоДокумента", "eq", `datetime'${e.documentDate!.slice(0, 10)}T00:00:00'`),
              ),
            ),
        ),
        select: ["Ref_Key", "НомерВходящегоДокумента", "ДатаВходящегоДокумента"],
      },
      50,
      50,
    );
    const refs = [...new Set(rows.map((r) => String(r["Ref_Key"])))];
    if (!refs.length) return [];
    const { rows: heads } = await fetchAll<ODataEntity>(
      conn.client,
      set,
      {
        filter: and(
          or(...refs.slice(0, 20).map((r) => cmp("Ref_Key", "eq", odataGuid(r)))),
          cmp("ФизЛицо_Key", "eq", odataGuid(personRef)),
          cmp("DeletionMark", "eq", "false"),
        ),
        select: ["Ref_Key", "Number", "Date"],
      },
      20,
      20,
    );
    return heads.map(
      (h) =>
        `Чек из этого отчёта уже есть в авансовом отчёте № ${String(h["Number"] ?? "").trim()} от ${String(h["Date"] ?? "").slice(0, 10)} того же лица (ref ${String(h["Ref_Key"])}) — проверьте, не возмещается ли расход дважды.`,
    );
  } catch (e) {
    if (e instanceof ODataError && (e.kind === "cancelled" || e.kind === "deadline")) throw e;
    return [
      `Проверить, нет ли этих чеков в других авансовых отчётах, не удалось (${e instanceof Error ? e.message : String(e)}).`,
    ];
  }
}

/** Единица измерения номенклатуры (ЕдиницаИзмерения_Key) по ссылкам, пачками по 20; не прочиталась — без единицы. */
async function nomenclatureUnits(conn: Connection, refs: readonly string[]): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  const set = resolveEntity(CATALOGS.nomenclature, await conn.available());
  const unique = [...new Set(refs.filter((r) => GUID_RE.test(r)))];
  if (!set || !unique.length) return out;
  for (let i = 0; i < unique.length; i += 20) {
    const { rows } = await fetchAll<ODataEntity>(
      conn.client,
      set,
      {
        filter: or(
          ...unique.slice(i, i + 20).map((r) => cmp("Ref_Key", "eq", odataGuid(r.replace(/[{}]/g, "")))),
        ),
        select: ["Ref_Key", "ЕдиницаИзмерения_Key"],
      },
      20,
      20,
    ).catch(() => ({ rows: [] as ODataEntity[] }));
    for (const r of rows) {
      const unit = refOrUndefined(r["ЕдиницаИзмерения_Key"]);
      if (unit) out.set(String(r["Ref_Key"]), unit);
    }
  }
  return out;
}

const orgBankAccountField = z
  .string()
  .optional()
  .describe(
    "Банковский счёт организации — печатается в документе как реквизиты для оплаты. " +
      "Название/номер счёта (напр. «Сбербанк» или «40802…») либо Ref_Key. " +
      "Без указания берётся ОСНОВНОЙ счёт организации.",
  );

/** Характеристика строки: проверка принадлежности — characteristic.ts. */
const characteristicRefField = z
  .string()
  .trim()
  .regex(GUID_RE, "Ref_Key (GUID)")
  .optional()
  .describe(
    "Управление торговлей, КА, ERP: Ref_Key характеристики этой номенклатуры (размер, цвет…); список — " +
      "read.catalog.list_items с withCharacteristics",
  );

/** Базовые поля позиции документа (без счетов учёта). */
const baseLineShape = {
  nomenclatureRef: z.string().describe("Ref_Key номенклатуры"),
  quantity: z.number().positive().describe("Количество"),
  price: z.number().nonnegative().describe("Цена за единицу"),
  vatRate: z.enum(VAT_RATES).default("БезНДС").describe("Ставка НДС"),
  content: contentField,
  seriesRef: z
    .string()
    .optional()
    .describe("Управление торговлей: Ref_Key серии номенклатуры (там, где документ УТ её принимает)"),
  characteristicRef: characteristicRefField,
};

/** Штрихкод позиции (create_nomenclature, update_nomenclature). */
const barcodeField = z.string().trim().regex(BARCODE_RE, "печатные символы без пробелов, до 200").optional();

/** Другая непомеченная позиция с тем же артикулом — текст отказа (решение владельца 17.12.2026: только по uniqueArticle). */
async function articleTwin(
  conn: Connection,
  set: string,
  article: string,
  self?: string,
): Promise<string | undefined> {
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${set}${buildQuery({
      filter: and(cmp("Артикул", "eq", odataString(article)), "DeletionMark eq false"),
      select: ["Ref_Key", "Description"],
      top: 5,
    })}`,
  );
  const others = value.filter(
    (r) => String(r["Ref_Key"]).toLowerCase() !== (self ? refGuid(self).toLowerCase() : ""),
  );
  return others.length
    ? `Артикул «${article}» уже у ${others.map((r) => `«${String(r["Description"])}» (${String(r["Ref_Key"])})`).join(", ")}. ` +
        "Ничего не записано."
    : undefined;
}

/** Позиция документа продажи: со счетами доходов/расходов на строку. */
const saleLine = z.object({
  ...baseLineShape,
  incomeAccount: incomeAccountField,
  expenseAccount: expenseAccountField,
});

/** Позиция документа закупки: счета доходов/расходов неприменимы. */
const purchaseLine = z.object(baseLineShape);

/**
 * Строка поступления: ещё характеристика, номер ГТД и страна происхождения. Розница и УНФ — проверка и запись в
 * строку; в конфигурациях, где ветка ещё не сделана, — отказ, а не тихая потеря.
 */
const receiptLine = purchaseLine.extend({
  characteristicRef: characteristicRefField.describe(
    "Управление торговлей, КА, ERP, Розница и УНФ: Ref_Key характеристики этой номенклатуры (размер, цвет…); " +
      "список — read.catalog.list_items с withCharacteristics",
  ),
  customsDeclaration: z
    .string()
    .trim()
    .min(1)
    .optional()
    .describe(
      "Розница, УНФ и Бухгалтерия: номер ГТД — существующий в справочнике «Номера ГТД» (полный «рег. номер/№ товара» или рег. номер)",
    ),
  country: z
    .string()
    .trim()
    .min(1)
    .optional()
    .describe("Розница, УНФ и Бухгалтерия: страна происхождения — код (156) или название («Китай»)"),
});
const RECEIPT_EXTRAS = ["characteristicRef", "customsDeclaration", "country"] as const;

/** Услуга в поступлении (Бухгалтерия): счёт затрат и аналитика — src/odata/service-accounts.ts. */
const serviceLine = z.object({
  nomenclatureRef: baseLineShape.nomenclatureRef.describe("Ref_Key номенклатуры-услуги"),
  quantity: z.number().positive().default(1).describe("Количество (по умолчанию 1)"),
  price: baseLineShape.price,
  vatRate: baseLineShape.vatRate,
  content: contentField,
  expenseAccount: z
    .string()
    .min(1)
    .describe(
      "Счёт затрат — код как в 1С (26, 44.01, 20.01, 25) или Ref_Key. Обязателен: регистр счетов номенклатуры " +
        "счёт затрат услуг не хранит, а угаданный счёт исказил бы себестоимость.",
    ),
  costItem: z
    .string()
    .optional()
    .describe(
      "Статья затрат — название, код или Ref_Key. Обязательна, если у счёта есть субконто «Статьи затрат» (26, 44, 20, 25)",
    ),
  itemGroup: z
    .string()
    .optional()
    .describe(
      "Номенклатурная группа — название, код или Ref_Key. Обязательна, если у счёта есть такое субконто (20.01)",
    ),
  department: z
    .string()
    .optional()
    .describe("Подразделение затрат — название, код или Ref_Key (необязательно)"),
});

/** Убирает undefined-поля, чтобы не слать их в 1С. */
function clean(obj: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(obj).filter(([, v]) => v !== undefined && v !== ""));
}

const resolveSet = (conn: Connection, candidates: readonly string[], human: string): Promise<string> =>
  requireEntity(conn, candidates, human);

const OPERATION_MARKER_RE = /\s*\[op:[0-9a-f-]{36}\]/gi;
const operationMarker = (operationId: string) => `[op:${operationId}]`;

/**
 * Дописывает в «Комментарий» метку операции — по ней write.operation.status находит
 * созданный объект после таймаута. Только для сущностей, у которых есть «Комментарий».
 * Метки чужих операций (напр. из копируемого документа) вырезаются.
 */
async function withOperationMarker(
  conn: Connection,
  entitySet: string,
  payload: Record<string, unknown>,
): Promise<Record<string, unknown>> {
  const operationId = currentWriteOperationId();
  if (!operationId || !conn.behavior.writeOperationMarker) return payload;
  if (!(await entityHasComment(conn, entitySet))) return payload;
  const prev = typeof payload["Комментарий"] === "string" ? payload["Комментарий"] : "";
  const base = prev.replace(OPERATION_MARKER_RE, "").trim();
  return { ...payload, Комментарий: `${base}${base ? " " : ""}${operationMarker(operationId)}` };
}

async function entityHasComment(conn: Connection, entitySet: string): Promise<boolean> {
  const meta = (await conn.getMetadata()).entities.get(entitySet);
  return !!meta?.properties.some((p) => p.name === "Комментарий");
}

/**
 * Вид договора, который 1С подставляет в документ при выборе контрагента — по направлению
 * документа. Денежные документы сюда не входят: там вид зависит от вида операции.
 */
const CONTRACT_KIND_BY_DOC: ReadonlyMap<string, "СПокупателем" | "СПоставщиком"> = new Map([
  ...[
    ...WRITE_DOCUMENTS.sales,
    ...WRITE_DOCUMENTS.customerInvoice,
    ...WRITE_DOCUMENTS.servicesAct,
    ...WRITE_DOCUMENTS.returnFromCustomer,
  ].map((set) => [set, "СПокупателем"] as const),
  ...[
    ...WRITE_DOCUMENTS.purchases,
    ...WRITE_DOCUMENTS.supplierInvoice,
    ...WRITE_DOCUMENTS.returnToSupplier,
  ].map((set) => [set, "СПоставщиком"] as const),
]);

const EMPTY_REF = "00000000-0000-0000-0000-000000000000";

/**
 * Договор не указан — поступаем как форма 1С при выборе контрагента: если у контрагента ровно один
 * договор нужного вида с этой организацией, подставляем его. Несколько или ни одного — не угадываем,
 * а предупреждаем: без договора 1С документ не проведёт (в БП 3.0 падает невнятной ошибкой модуля
 * прослеживаемости «Преобразование значения к типу Булево»).
 */
export async function withDefaultContract(
  conn: Connection,
  entitySet: string,
  payload: Record<string, unknown>,
): Promise<{ payload: Record<string, unknown>; notes: string[] }> {
  const kind = CONTRACT_KIND_BY_DOC.get(entitySet);
  const counterparty = payload["Контрагент_Key"];
  if (!kind || typeof counterparty !== "string" || !counterparty || payload["ДоговорКонтрагента_Key"]) {
    return { payload, notes: [] };
  }
  const available = await conn.available();
  const set = CATALOGS.contracts.find((c) => available.has(c));
  if (!set) return { payload, notes: [] };
  const org = typeof payload["Организация_Key"] === "string" ? payload["Организация_Key"] : undefined;
  const found = await conn.client.getCollection<ODataEntity>(
    `${set}${buildQuery({
      select: ["Ref_Key", "Description"],
      filter: and(
        cmp("Owner_Key", "eq", odataGuid(counterparty)),
        cmp("ВидДоговора", "eq", odataString(kind)),
        cmp("DeletionMark", "eq", "false"),
        org ? cmp("Организация_Key", "eq", odataGuid(org)) : undefined,
      ),
      top: 3,
    })}`,
  );
  const kindText = kind === "СПокупателем" ? "с покупателем" : "с поставщиком";
  if (found.value.length === 1) {
    const ctr = found.value[0]!;
    return {
      payload: { ...payload, ДоговорКонтрагента_Key: ctr["Ref_Key"] },
      notes: [
        `Договор не указан — подставлен единственный договор ${kindText}: «${String(ctr["Description"] ?? "")}».`,
      ],
    };
  }
  return {
    payload,
    notes: [
      found.value.length === 0
        ? `У контрагента нет договора ${kindText} — документ создастся, но 1С его не проведёт. ` +
          "Создайте договор (write.catalog.create_contract; вид уточните у пользователя) и передайте contractRef."
        : `У контрагента несколько договоров ${kindText} — укажите нужный в contractRef, ` +
          "иначе 1С документ не проведёт.",
    ],
  };
}

const SETTLE_FIELD = "СчетУчетаРасчетовСКонтрагентом_Key";
const ADVANCE_FIELD = "СчетУчетаРасчетовПоАвансам_Key";
const PAYMENT_ROWS = "РасшифровкаПлатежа";
const MONEY_DOCUMENTS: ReadonlySet<string> = new Set([
  ...WRITE_DOCUMENTS.bankIn,
  ...WRITE_DOCUMENTS.bankOut,
  ...WRITE_DOCUMENTS.cashIn,
  ...WRITE_DOCUMENTS.cashOut,
]);
const LEVEL_TEXT = {
  договор: "настройки договора",
  контрагент: "настройки контрагента",
  группа: "настройки группы",
  организация: "настройки организации",
  общая: "общей настройки",
} as const;

/** Сторона расчётов документа: по виду документа, для денежных — по виду операции. */
function documentSettlementSide(
  entitySet: string,
  payload: Record<string, unknown>,
): SettlementSide | undefined {
  const kind = CONTRACT_KIND_BY_DOC.get(entitySet);
  if (kind) return kind === "СПокупателем" ? "customer" : "supplier";
  const op = typeof payload["ВидОперации"] === "string" ? payload["ВидОперации"] : "";
  if (/Покупател/i.test(op)) return "customer";
  if (/Поставщик/i.test(op)) return "supplier";
  return undefined;
}

/** В строгом режиме defaults нужны лишь после более приоритетной настройки расчётов. */
async function strictSettlementDefaults(
  conn: Connection,
  payload: Record<string, unknown>,
  side: SettlementSide | undefined,
  hasHeader: boolean,
  choice?: { settle?: string | undefined; advance?: string | undefined },
): Promise<{ payload: Record<string, unknown>; used: boolean }> {
  if (!conn.cfg?.accounting?.strictDefaults || !side) return { payload, used: false };
  const settleGroup = side === "customer" ? "receivable" : "payable";
  const advanceGroup = side === "customer" ? "receivableAdvance" : "payableAdvance";
  const rows = Array.isArray(payload[PAYMENT_ROWS])
    ? (payload[PAYMENT_ROWS] as Record<string, unknown>[])
    : [];
  const matching = rows.filter((r) => r["ДоговорКонтрагента_Key"] === payload["ДоговорКонтрагента_Key"]);
  const missing = new Set<AccountDefault>();
  if (
    !choice?.settle &&
    ((hasHeader && !refOrUndefined(payload[SETTLE_FIELD])) ||
      matching.some((r) => !refOrUndefined(r[SETTLE_FIELD])))
  )
    missing.add(settleGroup);
  if (!choice?.advance && matching.some((r) => !refOrUndefined(r[ADVANCE_FIELD]))) missing.add(advanceGroup);
  const defaults = await resolveDefaultAccounts(conn, [...missing]);
  const fill = (target: Record<string, unknown>, advance: boolean) =>
    clean({
      ...target,
      ...(!choice?.settle && !refOrUndefined(target[SETTLE_FIELD])
        ? { [SETTLE_FIELD]: defaults.get(settleGroup) }
        : {}),
      ...(advance && !choice?.advance && !refOrUndefined(target[ADVANCE_FIELD])
        ? { [ADVANCE_FIELD]: defaults.get(advanceGroup) }
        : {}),
    });
  return {
    payload: {
      ...(hasHeader ? fill(payload, false) : payload),
      ...(rows.length ? { [PAYMENT_ROWS]: rows.map((r) => (matching.includes(r) ? fill(r, true) : r)) } : {}),
    },
    used: missing.size > 0,
  };
}

/**
 * Счета расчётов и авансов из регистра «Счета учёта расчётов с контрагентами» (#38). 1С через OData
 * настройку договора не применяет, поэтому подставляем сами: самая частная запись по договору →
 * контрагенту → организации с учётом вида расчётов. Регистр не опубликован или подходящей записи нет —
 * остаются счета по умолчанию, и предпросмотр говорит об этом прямо.
 */
export async function withSettlementAccounts(
  conn: Connection,
  entitySet: string,
  payload: Record<string, unknown>,
  side: SettlementSide | undefined = documentSettlementSide(entitySet, payload),
): Promise<{ payload: Record<string, unknown>; notes: string[] }> {
  // Для оплаты по договору счета нужны в расшифровке, а не в шапке (#39).
  // Явную шапку сохраняем; отсутствие поля в payload не заменяем наличием в metadata.
  const rowSettlement =
    MONEY_DOCUMENTS.has(entitySet) &&
    side !== undefined &&
    Array.isArray(payload[PAYMENT_ROWS]) &&
    payload[PAYMENT_ROWS].length > 0;
  const contractRef = payload["ДоговорКонтрагента_Key"];
  if (typeof contractRef !== "string" || !contractRef || contractRef === EMPTY_REF) {
    if (!conn.cfg?.accounting?.strictDefaults) return { payload, notes: [] };
    const hasHeader =
      !rowSettlement &&
      ((await conn.getMetadata()).entities.get(entitySet)?.properties.some((p) => p.name === SETTLE_FIELD) ??
        false);
    const fallback = await strictSettlementDefaults(conn, payload, side, hasHeader);
    return {
      payload: fallback.payload,
      notes: fallback.used
        ? ["Счёт расчётов — по настроенным значениям по умолчанию; договор не выбран."]
        : [],
    };
  }
  const props = new Set(
    (await conn.getMetadata()).entities.get(entitySet)?.properties.map((p) => p.name) ?? [],
  );
  let rows = Array.isArray(payload[PAYMENT_ROWS]) ? (payload[PAYMENT_ROWS] as Record<string, unknown>[]) : [];
  const hasHeader = !rowSettlement && props.has(SETTLE_FIELD);
  if (!hasHeader && rows.length === 0) return { payload, notes: [] };

  const codesOf = async (...refs: Array<unknown>) => {
    const keys = refs.filter((r): r is string => typeof r === "string" && !!r);
    const accounts = await accountsByRef(conn, keys);
    return keys.map((k) => accounts.get(k)?.code ?? "?").join(" / ");
  };

  const orgKey = typeof payload["Организация_Key"] === "string" ? payload["Организация_Key"] : undefined;
  const found = await settlementAccountsFor(conn, {
    orgKey,
    contractRef,
    side,
  });
  const choice = found.published && found.side ? found.choice : undefined;
  const fallback = await strictSettlementDefaults(conn, payload, found.side, hasHeader, choice);
  payload = fallback.payload;
  if (Array.isArray(payload[PAYMENT_ROWS])) rows = payload[PAYMENT_ROWS] as Record<string, unknown>[];
  const current = [
    payload[SETTLE_FIELD] ?? rows[0]?.[SETTLE_FIELD],
    payload[ADVANCE_FIELD] ?? rows[0]?.[ADVANCE_FIELD],
  ];
  const notes: string[] = [];
  if (choice) {
    notes.push(
      `Счета расчётов ${await codesOf(choice.settle, choice.advance)} — из ${LEVEL_TEXT[choice.level]} ` +
        "(регистр «Счета учёта расчётов с контрагентами»).",
      `Источник каждого счёта (правило MCP): ${JSON.stringify(choice.provenance)}`,
    );
  } else {
    notes.push(
      `Счета расчётов — по умолчанию (${await codesOf(...current)}): ` +
        (!found.published
          ? "регистр «Счета учёта расчётов с контрагентами» не опубликован в OData, поэтому особая настройка договора не учтена."
          : found.side
            ? "в регистре «Счета учёта расчётов с контрагентами» нет подходящей записи."
            : "вид договора не «с покупателем» и не «с поставщиком» — настройка не подбирается."),
    );
  }
  if (choice && fallback.used)
    notes.push("Недостающие в настройке счета расчётов/авансов — по настроенным значениям по умолчанию.");
  const apply = (target: Record<string, unknown>, settleKey: boolean, advanceKey: boolean) =>
    choice
      ? {
          ...target,
          ...(settleKey && choice.settle ? { [SETTLE_FIELD]: choice.settle } : {}),
          ...(advanceKey && choice.advance ? { [ADVANCE_FIELD]: choice.advance } : {}),
        }
      : target;

  // Сумма взаиморасчётов в расшифровке платежа: без неё 1С проводит оплату молча и без проводок
  // (проверено на живой базе). Для договора в рублях она равна сумме платежа при курсе 1; для валюты
  // и у.е. курс не угадываем — говорим прямо.
  const rowProps = new Set(
    (await conn.getMetadata()).entities.get(`${entitySet}_${PAYMENT_ROWS}`)?.properties.map((p) => p.name) ??
      [],
  );
  const regulated = found.kind === "РасчетыВВалютеРегламентированногоУчета";
  const withSettlementSum = (r: Record<string, unknown>) =>
    regulated && rowProps.has("СуммаВзаиморасчетов") && r["СуммаВзаиморасчетов"] === undefined
      ? {
          ...r,
          СуммаВзаиморасчетов: r["СуммаПлатежа"],
          ...(rowProps.has("КурсВзаиморасчетов") ? { КурсВзаиморасчетов: 1 } : {}),
          ...(rowProps.has("КратностьВзаиморасчетов") ? { КратностьВзаиморасчетов: 1 } : {}),
        }
      : r;

  let next: Record<string, unknown> = apply(payload, hasHeader, props.has(ADVANCE_FIELD) && !rows.length);
  if (rows.length) {
    next = {
      ...next,
      [PAYMENT_ROWS]: rows.map((r) =>
        r["ДоговорКонтрагента_Key"] === contractRef ? withSettlementSum(apply(r, true, true)) : r,
      ),
    };
    if (found.kind && !regulated) {
      notes.push(
        "Договор в иностранной валюте или у.е.: сумму взаиморасчётов и курс MCP не заполняет — укажите их " +
          "в 1С до проведения, иначе 1С проведёт оплату без проводок по расчётам.",
      );
    }
  }
  return { payload: next, notes };
}

/** Оплата несколькими строками (1.1): строки расшифровки задаёт пользователь, сумма не разносится сама. */
const settlementLinesField = z
  .array(
    z.object({
      contractRef: z
        .string()
        .trim()
        .regex(GUID_RE, "Ref_Key договора (GUID)")
        .optional()
        .describe("Бухгалтерия: Ref_Key договора строки — из read.counterparty.list_contracts"),
      basisRef: z
        .string()
        .trim()
        .regex(GUID_RE, "Ref_Key документа-основания (GUID)")
        .optional()
        .describe(
          "Управление торговлей: Ref_Key документа, по которому идут расчёты строки (поставщику — приобретение или заказ поставщику; от клиента — реализация или заказ клиента)",
        ),
      amount: z.number().positive().describe("Сумма строки"),
    }),
  )
  .min(2)
  .max(50)
  .optional()
  .describe(
    "Оплата одного контрагента несколькими строками расшифровки, сумма строк = amount. Бухгалтерия — по договорам {contractRef, amount}, счета расчётов по настройке договора каждой строки; Управление торговлей — по документам {basisRef, amount} (оплата поставщику, поступление от клиента). Как разнести сумму, решает пользователь — не угадывать",
  );

const TRANSFER_NOTE =
  "Схему перевода выбирает 1С: проверьте проводки после проведения (read.accounting.get_document_postings). " +
  "Дт 51 Кт 51 между счетами — перевод отражён этим документом, поступление на счёт-получатель не создавайте. " +
  "Дт 57.01 Кт 51 — деньги в пути: поступление «Перевод с другого счёта» на счёт-получатель оформите в 1С.";

/**
 * Счёт-получатель перевода: банковский счёт той же организации, не счёт-отправитель, в той же валюте (перевод в другой
 * валюте — покупка или продажа валюты, другой вид операции). Проверено проведением на рабочей БП 3.0 (21.11.2026).
 */
async function transferTarget(
  conn: Connection,
  orgKey: string,
  source: string | undefined,
  a: {
    targetBankAccount?: string | undefined;
    counterpartyRef?: string | undefined;
    contractRef?: string | undefined;
  },
): Promise<{ ref: string }> {
  if (a.counterpartyRef || a.contractRef)
    throw new InputError(
      `У перевода между своими счетами нет контрагента и договора — уберите counterpartyRef и contractRef. Ничего не записано.`,
    );
  if (!a.targetBankAccount?.trim())
    throw new InputError(
      `Для операции «${TRANSFER_KIND}» укажите targetBankAccount — счёт-получатель той же организации: без него 1С проведёт Дт 51 Кт 51 по одному счёту. Ничего не записано.`,
    );
  if (!source)
    throw new InputError(
      "Для перевода укажите orgBankAccount — счёт-отправитель: основной счёт организации не определён. Ничего не записано.",
    );
  const ref = (await resolveOrgBankAccount(conn, orgKey, a.targetBankAccount))?.toLowerCase();
  if (!ref) throw new InputError("Счёт-получатель не найден. Ничего не записано.");
  if (ref === source.toLowerCase())
    throw new InputError("Счёт-получатель совпадает со счётом-отправителем. Ничего не записано.");
  const refusal = await transferAccountsRefusal(conn, orgKey, source, ref);
  if (refusal) throw new InputError(refusal);
  return { ref };
}

/**
 * Счета перевода: получатель задан, это не отправитель, счёт той же организации и в той же валюте. Одна проверка для
 * создания, копии и правки (ревью 1.0: копия и правка проверяли только «не пуст и не тот же»).
 */
async function transferAccountsRefusal(
  conn: Connection,
  orgKey: unknown,
  source: unknown,
  target: unknown,
): Promise<string | undefined> {
  const ref = (v: unknown) => (typeof v === "string" && v && v !== EMPTY_REF ? v.toLowerCase() : undefined);
  const src = ref(source);
  const dst = ref(target);
  if (!dst || dst === src)
    return "Перевод на другой счёт без счёта-получателя (или на тот же счёт) 1С проведёт Дт 51 Кт 51 по одному счёту. Укажите СчетКонтрагента_Key — другой банковский счёт организации. Ничего не записано.";
  if (!src) return "У перевода не указан счёт-отправитель (СчетОрганизации_Key). Ничего не записано.";
  const set = resolveEntity(CATALOGS.bankAccounts, await conn.available());
  if (!set) return "Справочник банковских счетов не опубликован в OData. Ничего не записано.";
  const read = (r: string) =>
    conn.client.getEntity<ODataEntity>(
      `${set}(${odataGuid(r)})${buildQuery({ select: ["Ref_Key", "Owner", "ВалютаДенежныхСредств_Key"] })}`,
    );
  const [a, b] = await Promise.all([read(src), read(dst)]);
  if (String(b["Owner"] ?? "").toLowerCase() !== String(orgKey ?? "").toLowerCase())
    return "Счёт-получатель — не банковский счёт этой организации. Перевод контрагенту — другой вид операции. Ничего не записано.";
  if (
    String(b["ВалютаДенежныхСредств_Key"] ?? "").toLowerCase() !==
    String(a["ВалютаДенежныхСредств_Key"] ?? "").toLowerCase()
  )
    return "Валюта счёта-получателя другая: это покупка или продажа валюты — оформите её в 1С. Ничего не записано.";
  return undefined;
}

/**
 * Вид списания, который 1С из OData-записи проводит неверно (WRITEOFF_REFUSED), — отказ и в копии, и при смене вида
 * операции через update_entity, не только при создании (ревью выпуска 5). Перевод — проверка счетов итогового
 * документа: копия — по её реквизитам, правка — по текущему документу с правкой (ревью 1.0).
 */
async function writeoffKindRefusal(
  conn: Connection,
  entitySet: string,
  fields: Record<string, unknown>,
  /** Правка через update_entity: ссылка документа, чтобы прочитать реквизиты, которых нет в правке. */
  updateRef?: string,
): Promise<string | undefined> {
  if (!(WRITE_DOCUMENTS.bankOut as readonly string[]).includes(entitySet)) return undefined;
  const kind = fields["ВидОперации"];
  if (typeof kind === "string" && Object.hasOwn(WRITEOFF_REFUSED, kind))
    return `${WRITEOFF_REFUSED[kind]} Ничего не записано.`;
  const keys = ["ВидОперации", "СчетКонтрагента_Key", "СчетОрганизации_Key", "Организация_Key"];
  let doc = fields;
  if (updateRef) {
    if (!keys.some((k) => Object.hasOwn(fields, k))) return undefined;
    // Вид задан правкой и это не перевод — итог не перевод, читать документ незачем (ревью 1.1).
    if (typeof kind === "string" && kind !== TRANSFER_KIND) return undefined;
    const current = await conn.client.getEntity<ODataEntity>(
      `${entitySet}(${odataGuid(updateRef.replace(/[{}']/g, ""))})${buildQuery({ select: keys })}`,
    );
    doc = { ...current, ...fields };
  }
  if (doc["ВидОперации"] !== TRANSFER_KIND) return undefined;
  return transferAccountsRefusal(
    conn,
    doc["Организация_Key"],
    doc["СчетОрганизации_Key"],
    doc["СчетКонтрагента_Key"],
  );
}

/** После записи: счёт расчётов пуст — 1С проведёт документ без проводок по расчётам, молча. */
export function emptySettlementWarning(
  created: ODataEntity,
  payload: Record<string, unknown>,
  /** Счёт шапки задан пользователем (corrAccount), а не настройкой договора или строгими умолчаниями. */
  corrAccountGiven = false,
): string | undefined {
  // Без договора расчётов с контрагентом нет (налог, зарплата, прочее списание) — пустой счёт законен.
  const contract = payload["ДоговорКонтрагента_Key"];
  if (typeof contract !== "string" || !contract || contract === EMPTY_REF) return undefined;
  // Операция без расчётов из белого списка со счётом в шапке (corrAccount): строка расчётов не ведёт — проверено
  // проведением прочего списания по договору на рабочей БП 3.0. Счёт шапки из настройки договора — не повод молчать.
  const header = payload[SETTLE_FIELD];
  if (
    corrAccountGiven &&
    NO_SETTLEMENT_KINDS.has(String(payload["ВидОперации"] ?? "")) &&
    typeof header === "string" &&
    header &&
    header !== EMPTY_REF
  )
    return undefined;
  const empty = (v: unknown) => v === EMPTY_REF || v === "";
  const rows = Array.isArray(created[PAYMENT_ROWS]) ? (created[PAYMENT_ROWS] as ODataEntity[]) : [];
  const headerEmpty =
    Object.hasOwn(created, SETTLE_FIELD) && empty(created[SETTLE_FIELD]) && rows.length === 0;
  const rowEmpty = rows.some((r) => Object.hasOwn(r, SETTLE_FIELD) && empty(r[SETTLE_FIELD]));
  const sumEmpty = rows.some(
    (r) =>
      r["ДоговорКонтрагента_Key"] === contract &&
      Object.hasOwn(r, "СуммаВзаиморасчетов") &&
      !r["СуммаВзаиморасчетов"],
  );
  if (!headerEmpty && !rowEmpty && !sumEmpty) return undefined;
  const what = [
    headerEmpty || rowEmpty ? "пуст счёт расчётов с контрагентом" : "",
    sumEmpty ? "не заполнена сумма взаиморасчётов в расшифровке платежа" : "",
  ]
    .filter(Boolean)
    .join(" и ");
  // Подсказка — только к инструменту, который это действительно исправляет (#61): update_entity
  // табличную часть не меняет.
  const how = [
    headerEmpty || rowEmpty ? "счёт расчётов — write.document.apply_bank_settlement_settings" : "",
    sumEmpty ? `сумму взаиморасчётов — ${ALIGN_HINT}` : "",
  ]
    .filter(Boolean)
    .join("; ");
  return (
    `ВНИМАНИЕ: в созданном документе ${what} — при проведении 1С не сформирует проводки по расчётам. ` +
    `Заполните до проведения: ${how}.`
  );
}

/**
 * Перед проведением: документ с контрагентом, но без договора 1С (БП 3.0) не проводит, причём падает
 * невнятной ошибкой модуля прослеживаемости. Говорим причину заранее, понятным текстом.
 */
async function missingContract(
  conn: Connection,
  entitySet: string,
  guid: string,
): Promise<string | undefined> {
  const em = (await conn.getMetadata()).entities.get(entitySet);
  const props = new Set(em?.properties.map((p) => p.name) ?? []);
  if (!props.has("ДоговорКонтрагента_Key") || !props.has("Контрагент_Key")) return undefined;
  const doc = await conn.client.getEntity(
    `${entitySet}(guid'${guid}')${buildQuery({ select: ["Контрагент_Key", "ДоговорКонтрагента_Key"] })}`,
  );
  const empty = (v: unknown) => !v || v === EMPTY_REF;
  if (empty(doc["Контрагент_Key"]) || !empty(doc["ДоговорКонтрагента_Key"])) return undefined;
  return (
    "В документе не заполнен договор с контрагентом — 1С его не проведёт. Укажите договор " +
    '(write.entity.update_entity с {"ДоговорКонтрагента_Key": "<Ref_Key договора>"}) и проведите снова; ' +
    "если договора нет — создайте его (write.catalog.create_contract, вид уточните у пользователя)."
  );
}

/**
 * 1С отвергла значение перечисления («Перечисление 'X' не содержит элемент 'Y'») — дописываем к
 * ошибке допустимые значения из $metadata, чтобы вызывающий мог выбрать верное, а не угадывать.
 */
export async function withEnumValues(conn: Connection, e: unknown): Promise<unknown> {
  if (!(e instanceof ODataError)) return e;
  const m = /Перечисление '([^']+)' не содержит элемент/.exec(e.message);
  if (!m) return e;
  try {
    const xml = await conn.client.getText("$metadata");
    const name = m[1]!.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const body = new RegExp(`<EnumType Name="${name}"[^>]*>([\\s\\S]*?)</EnumType>`).exec(xml)?.[1];
    const values = body ? [...body.matchAll(/Member Name="([^"]+)"/g)].map((x) => x[1]) : [];
    if (!values.length) return e;
    return new ODataError({
      kind: e.kind,
      message: `${e.message} Допустимые значения ${m[1]}: ${values.join(", ")}.`,
      cause: e,
    });
  } catch {
    return e;
  }
}

/**
 * Общий путь создания: при confirm=false возвращает предпросмотр (не пишет в 1С),
 * при confirm=true выполняет POST. Гард записи (READ_ONLY + WRITABLE) — в клиенте.
 */
async function createOrPreview(
  conn: Connection,
  entitySet: string,
  payload: Record<string, unknown>,
  confirm: boolean,
  notes?: string[],
  /** keepSettlement — счета расчётов уже заданы (копия документа): настройку договора не применять. */
  opts?: { keepSettlement?: boolean; settlementSide?: SettlementSide; corrAccountGiven?: boolean },
) {
  // Подстановки Бухгалтерии: договор по умолчанию и счета расчётов. Общее создание — createCore.
  const contract = await withDefaultContract(conn, entitySet, payload);
  const settlement = opts?.keepSettlement
    ? { payload: contract.payload, notes: [] }
    : await withSettlementAccounts(conn, entitySet, contract.payload, opts?.settlementSide);
  return createCore(
    conn,
    entitySet,
    settlement.payload,
    confirm,
    [...(notes ?? []), ...contract.notes, ...settlement.notes],
    (created, sent) => emptySettlementWarning(created, sent, opts?.corrAccountGiven === true),
  );
}

/**
 * Дубль ИНН при правке контрагента — только если пара ИНН+КПП действительно меняется: повторно переданный прежний
 * ИНН (клиент шлёт все поля) не отказ, даже если у ИНН есть головной контрагент или филиал.
 */
async function updatedInnCheck(
  conn: Connection,
  set: string,
  ref: string,
  inn: string | undefined,
  kpp: string | undefined,
) {
  if (inn === undefined && kpp === undefined) return {};
  const guid = ref.replace(/[{}']/g, "");
  const props = new Set(((await conn.getMetadata()).entities.get(set)?.properties ?? []).map((p) => p.name));
  const keys = ["ИНН", "КПП"].filter((k) => props.has(k));
  if (!keys.includes("ИНН")) return {};
  const current = await conn.client.getEntity<ODataEntity>(
    `${set}(guid'${guid}')${buildQuery({ select: keys })}`,
  );
  const now = (k: string) => String(current[k] ?? "").trim();
  const changed =
    (inn !== undefined && inn.trim() !== now("ИНН")) || (kpp !== undefined && kpp.trim() !== now("КПП"));
  if (!changed) return {};
  return checkDuplicateInn(conn, set, inn ?? now("ИНН"), kpp ?? now("КПП"), guid);
}

/**
 * Тип значения строки дополнительного реквизита. «Значение» — составного типа: без поля «Значение_Type» настоящая
 * 1С отвечает 400 («не найдено поле с указанием типа», проверено на копии УТ 11.5, 26.11.2026). ОГРН — строка.
 */
const ADDITIONAL_STRING = "Edm.String";

/** Строки «ДополнительныеРеквизиты» с новым значением одного свойства; остальные строки сохраняются как есть. */
function withAdditionalValue(rows: Array<Record<string, unknown>>, property: string, value: string) {
  const same = (r: Record<string, unknown>) =>
    String(r["Свойство_Key"]).toLowerCase() === property.toLowerCase();
  const next = rows.some(same)
    ? rows.map((r) =>
        same(r)
          ? {
              ...r,
              Значение: value,
              // Строка без типа значения («Неопределено») не принимает строку: тип нужен, как у новой строки.
              ...(!r["Значение_Type"] || r["Значение_Type"] === "Undefined"
                ? { Значение_Type: ADDITIONAL_STRING }
                : {}),
              ...(r["ТекстоваяСтрока"] ? { ТекстоваяСтрока: value } : {}),
            }
          : r,
      )
    : [...rows, { Свойство_Key: property, Значение: value, Значение_Type: ADDITIONAL_STRING }];
  return next.map((r, i) => ({ ...r, LineNumber: i + 1 }));
}

/** update_entity с ИНН или КПП контрагента — та же проверка дубля, что у update_counterparty. */
async function genericInnCheck(
  conn: Connection,
  entitySet: string,
  ref: string,
  fields: Record<string, unknown>,
) {
  if (!(CATALOGS.counterparties as readonly string[]).includes(entitySet)) return {};
  // null — очистка поля: сравнивается как пустая строка; отсутствие поля — прежнее значение.
  const given = (k: string) => (k in fields ? String(fields[k] ?? "") : undefined);
  return updatedInnCheck(conn, entitySet, ref, given("ИНН"), given("КПП"));
}

/**
 * Создание объекта без подстановок конфигурации: метка операции, предпросмотр или POST, ответ. Сборщики, которым
 * договор и счета расчётов Бухгалтерии не нужны (Управление торговлей), вызывают её напрямую.
 */
/** Ответ на повтор подтверждения создания: из журнала, найдено по ссылке после неизвестного исхода, повторный POST. */
function replayNote(created: ODataEntity): Record<string, unknown> {
  if (created["_operation_replayed"] === true)
    return {
      replayed: true,
      note: "Эта запись уже была создана с данным operationId; повторный POST не выполнялся.",
    };
  if (created["_operation_reconciled"] === true)
    return {
      replayed: true,
      reconciled: true,
      note: "Исход прошлой попытки был неизвестен; объект с назначенной ссылкой найден в 1С — запись дошла. Второго объекта нет.",
      ...(created["DeletionMark"] === true
        ? {
            deletionMark: true,
            warning:
              "Объект в 1С помечен на удаление — его пометили после создания. Новую запись не делайте, пока не решите, нужен ли он.",
          }
        : {}),
    };
  if (created["_operation_retried"] === true)
    return {
      retried: true,
      note: "Исход прошлой попытки был неизвестен, объекта в 1С не было: запись отправлена повторно с той же ссылкой и создана.",
    };
  return {};
}

export async function createCore(
  conn: Connection,
  entitySet: string,
  payload: Record<string, unknown>,
  confirm: boolean,
  allNotes: string[] = [],
  /** Своя проверка созданного: предупреждение о пустых счетах расчётов — только для Бухгалтерии. */
  check: (
    created: ODataEntity,
    payload: Record<string, unknown>,
  ) => string | undefined = emptySettlementWarning,
) {
  // Ответственный из responsibleRef (обёртка сервера уже проверила пользователя): в поле документа по его схеме.
  const responsible = currentResponsible();
  if (responsible && entitySet.startsWith("Document_")) {
    const props = new Set(
      (await conn.getMetadata()).entities.get(entitySet)?.properties.map((p) => p.name) ?? [],
    );
    const field = RESPONSIBLE_FIELDS.find((f) => props.has(f));
    if (!field)
      throw new InputError(
        `У документа ${entitySet.replace("Document_", "")} нет реквизита «Ответственный» или «Менеджер» (есть только «Автор» — его ставит 1С): responsibleRef не применить. Уберите его. Ничего не записано.`,
      );
    payload = { ...payload, [field]: responsible };
  }
  payload = await withOperationMarker(conn, entitySet, payload);
  if (await erpBase(conn)) allNotes.push(ERP_NOTE);
  const extra = allNotes.length ? { notes: allNotes } : {};
  if (!confirm) {
    // Назначенная ссылка будущего объекта (1.1): интеграция сохраняет её до подтверждения и может сама найти объект.
    const ref = await conn.client.prepareCreate(entitySet, payload);
    return ok({
      dryRun: true,
      database: conn.cfg.name,
      writableBase: conn.cfg.writable,
      willCreate: entitySet,
      ...(ref ? { ref } : {}),
      ...(await tryPreviewView(conn, entitySet, payload)),
      payload,
      ...extra,
      note: conn.cfg.writable
        ? "Предпросмотр. Чтобы создать запись, повторите вызов с confirm=true."
        : `Предпросмотр. ВНИМАНИЕ: запись в базу "${conn.cfg.name}" сейчас запрещена — включите ${writableHint(conn.cfg)} (и READ_ONLY=false).`,
    });
  }
  let created: ODataEntity;
  try {
    created = await conn.client.create<ODataEntity>(entitySet, payload);
  } catch (e) {
    throw await withEnumValues(conn, e);
  }
  const warning = check(created, payload);
  if (warning) allNotes.push(warning);
  const createdExtra = allNotes.length ? { notes: allNotes } : {};
  return ok({
    created: true,
    ...replayNote(created),
    database: conn.cfg.name,
    entitySet,
    ref: created["Ref_Key"],
    code: created["Code"],
    description: created["Description"],
    ...createdExtra,
  });
}

async function hasField(conn: Connection, set: string, field: string): Promise<boolean> {
  return !!(await conn.getMetadata()).entities.get(set)?.properties.some((p) => p.name === field);
}

/** Скалярные поля шапки из fields, опубликованные у объекта, с их типами из $metadata. */
async function scalarFields(
  conn: Connection,
  entitySet: string,
  fields: Record<string, unknown>,
): Promise<Map<string, string>> {
  const types = new Map(
    ((await conn.getMetadata()).entities.get(entitySet)?.properties ?? []).map((p) => [p.name, p.type]),
  );
  return new Map(
    Object.keys(fields)
      .filter((k) => !Array.isArray(fields[k]) && types.has(k))
      .map((k) => [k, types.get(k)!]),
  );
}

/** Читает из 1С текущие значения полей (и *_Type составных ссылок). Бросает при сбое чтения. */
async function readFields(
  conn: Connection,
  entitySet: string,
  guid: string,
  keys: string[],
): Promise<Record<string, unknown>> {
  const props = new Set(
    ((await conn.getMetadata()).entities.get(entitySet)?.properties ?? []).map((p) => p.name),
  );
  const select = [...keys, ...keys.map((k) => `${k.replace(/_Key$/, "")}_Type`).filter((k) => props.has(k))];
  return conn.client.getEntity(`${entitySet}(guid'${guid}')${buildQuery({ select })}`);
}

/**
 * Текущие значения изменяемых полей шапки — для «было → станет» в предпросмотре. Не прочитались —
 * предпросмотр без изменений, а не отказ.
 */
async function currentValues(
  conn: Connection,
  entitySet: string,
  guid: string,
  fields: Record<string, unknown>,
  /** Поля, которые нужны сверх меняемых. */
  also: string[] = [],
): Promise<Record<string, unknown> | undefined> {
  const keys = [...(await scalarFields(conn, entitySet, fields)).keys(), ...also];
  if (keys.length === 0) return undefined;
  return readFields(conn, entitySet, guid, keys).catch(() => undefined);
}

/**
 * Совпадает ли сохранённое значение с отправленным — с учётом того, как 1С возвращает типы:
 * GUID в любом регистре, дата без времени — как полночь, пустая ссылка и строка — как null.
 */
export function sameStoredValue(sent: unknown, stored: unknown, type: string): boolean {
  const empty = (v: unknown) => v === null || v === undefined || v === "" || v === EMPTY_REF;
  if (empty(sent) || empty(stored)) return empty(sent) && empty(stored);
  if (type === "Edm.Guid") return String(sent).toLowerCase() === String(stored).toLowerCase();
  if (type === "Edm.Boolean") return sent === stored;
  if (/^Edm\.(Double|Decimal|Int16|Int32|Int64|Single|Byte)$/.test(type))
    return Math.abs(Number(sent) - Number(stored)) < 1e-9;
  if (type === "Edm.DateTime") {
    // Одни и те же часы в разной записи: «2026-12-01», «…T00:00:00», «…T00:00:00.000», «…T00:00:00Z». Часы
    // сравниваются как есть: сдвиг пояса 1С дала бы другими часами, и сверка его не скроет.
    const d = (v: unknown) => {
      const t = String(v)
        .replace(/(?:\.0+)?(?:Z|[+-]00:00)$/, "")
        .replace(/\.0+$/, "");
      return /^\d{4}-\d{2}-\d{2}$/.test(t) ? `${t}T00:00:00` : t;
    };
    return d(sent) === d(stored);
  }
  return String(sent).trimEnd() === String(stored).trimEnd();
}

/**
 * Расчётные реквизиты банковского документа: договор и счета расчётов/авансов живут и в шапке, и в
 * строках «Расшифровки платежа», а 1С при записи берёт шапку из строк. Общий PATCH шапки даёт
 * частичную правку без согласования со строками и проводками (#60), поэтому он запрещён — и для
 * проведённого, и для непроведённого документа. Поддержанный путь — apply_bank_settlement_settings.
 */
const BANK_SETTLEMENT_FIELDS = /^(ДоговорКонтрагента_Key|СчетУчетаРасчетов[\wА-Яа-яЁё]*_Key)$/;
const BANK_DOCUMENTS = new Set<string>([...WRITE_DOCUMENTS.bankIn, ...WRITE_DOCUMENTS.bankOut]);

function bankSettlementPatchRefusal(entitySet: string, fields: Record<string, unknown>): string | undefined {
  if (!BANK_DOCUMENTS.has(entitySet)) return undefined;
  const blocked = Object.keys(fields).filter((k) => BANK_SETTLEMENT_FIELDS.test(k));
  if (!blocked.length) return undefined;
  return (
    `Изменение не отправлено: ${blocked.join(", ")} банковского документа общим инструментом не меняются — ` +
    "1С берёт их из строк «Расшифровки платежа», и правка шапки была бы частичной. Порядок: если документ " +
    "проведён — отмените проведение (write.document.post_document с post=false); затем договор и счета — " +
    "write.document.apply_bank_settlement_settings (шапка и строка согласованно, с проверкой результата); " +
    "затем проведите отдельным вызовом."
  );
}

/**
 * Служебные поля свободными fields (update_entity, copy_document) не меняются: проведение и пометка удаления — отдельными инструментами с их
 * проверками (версия документа и журнал у проведения, запрет пометить проведённую установку цен), а ссылка и версия
 * объекта — не реквизиты. Иначе {"DeletionMark": true} обходил бы отказ mark_for_deletion (аудит 25.11).
 */
const SERVICE_FIELDS: Record<string, string> = {
  Posted: "проведение и его отмена — write.document.post_document",
  DeletionMark: "пометка удаления и её снятие — write.entity.mark_for_deletion",
  Ref_Key: "ссылка объекта не меняется",
  DataVersion: "версию объекта 1С меняет сама при записи",
};

export function serviceFieldRefusal(fields: Record<string, unknown>): string | undefined {
  const hit = Object.keys(fields).filter((k) => Object.hasOwn(SERVICE_FIELDS, k));
  if (!hit.length) return undefined;
  return `Не отправлено: ${hit.map((k) => `${k} — ${SERVICE_FIELDS[k]}`).join("; ")}.`;
}

/** Справочники своей организации: их создают инструменты ядра, а общая правка не должна обходить их проверки. */
const OWN_CATALOGS = new Set([
  "Catalog_Организации",
  "Catalog_РегистрацииВНалоговомОргане",
  "Catalog_БанковскиеСчетаОрганизаций",
  "Catalog_ОтветственныеЛицаОрганизаций",
  "Catalog_ФизическиеЛица",
  "Catalog_Склады",
  "Catalog_Кассы",
  "Catalog_ВидыНоменклатуры",
]);
/** После этих объектов инструмент пишет ещё и связанные: сам объект в 1С не значит, что операция закончена. */
const WITH_LINKED_RECORDS = new Set([
  "Catalog_Организации",
  "Catalog_БанковскиеСчетаОрганизаций",
  "Catalog_ОтветственныеЛицаОрганизаций",
]);
/** Поля с проверкой дубля и контрольных разрядов — только своими инструментами. Действует в УТ, КА и ERP. */
const CHECKED_FIELDS: Record<string, readonly [readonly string[], string]> = {
  Catalog_Организации: [
    ["ИНН", "КПП", "ОГРН", "РегистрацияВНалоговомОргане_Key"],
    "write.organization.update_organization",
  ],
  Catalog_РегистрацииВНалоговомОргане: [
    ["Code", "КПП", "КодПоОКТМО", "КодПоОКАТО"],
    "write.organization.update_organization (только основную регистрацию организации; у обособленных подразделений — в 1С)",
  ],
  Catalog_ФизическиеЛица: [["ИНН", "СтраховойНомерПФР"], "write.catalog.update_person"],
  Catalog_БанковскиеСчетаОрганизаций: [
    ["НомерСчета", "Банк_Key", "БИКБанка", "РучноеИзменениеРеквизитовБанка"],
    "write.organization.update_bank_account (другой номер — это новый счёт, create_bank_account)",
  ],
};

async function ownCatalogRefusal(
  conn: Connection,
  entitySet: string,
  fields: Record<string, unknown>,
): Promise<string | undefined> {
  if (!(await tradeBase(conn))) return undefined;
  if (
    entitySet.startsWith("Catalog_") &&
    ("Owner_Key" in fields || "Predefined" in fields || "IsFolder" in fields)
  )
    return "Владельца, признак группы и предопределённого элемента у справочника не меняют: создайте новый элемент. Ничего не записано.";
  const rule = CHECKED_FIELDS[entitySet];
  const hit = rule?.[0].filter((f) => f in fields) ?? [];
  return rule && hit.length
    ? `Не отправлено: ${hit.join(", ")} — меняет ${rule[1]}, там проверяются контрольные разряды и повторы.`
    : undefined;
}

/** Общий путь изменения (PATCH): dry-run при confirm=false, иначе применяет. */
/**
 * Управление торговлей 11.5 (копия рабочей базы, 20.11.2026): любое изменение существующей номенклатуры через OData —
 * правку, перемещение в папку, пометку удаления — 1С отвергает ответом 500 «Не удалось записать …» без причины, и у
 * позиции, созданной в 1С, и у созданной коннектором; создание проходит. Причину 1С показывает только в своём
 * интерфейсе. Отказ до записи не ставится: в другой базе изменение может работать.
 */
async function nomenclatureChangeRefused(
  conn: Connection,
  e: unknown,
  entitySet: string,
): Promise<string | undefined> {
  // Только этот ответ и только в схеме УТ: 502/503/504 и другие 500 (блокировка, сбой) — исход неизвестен или
  // причина другая, их нельзя выдавать за особенность базы (ревью).
  if (
    entitySet !== "Catalog_Номенклатура" ||
    !(e instanceof ODataError) ||
    e.status !== 500 ||
    !e.message.includes("Не удалось записать") ||
    !(await tradeNomenclatureSchema(conn, entitySet))
  )
    return undefined;
  return (
    `1С не записала изменение номенклатуры (${e.message}). Ничего не изменено. В Управлении торговлей так ` +
    "отказывает изменение существующей номенклатуры через OData — любой позиции, не только созданной коннектором; " +
    "причину 1С показывает в своём интерфейсе. Измените позицию в 1С."
  );
}

const changedSince = (now: unknown): string =>
  `Объект изменили после предпросмотра: версия сейчас ${now === undefined ? "не прочиталась" : `«${String(now)}»`}. ` +
  "Сделайте новый предпросмотр и сверьте значения. Ничего не записано.";

export async function patchOrPreview(
  conn: Connection,
  entitySet: string,
  ref: string,
  fields: Record<string, unknown>,
  confirm: boolean,
  notes?: string[],
) {
  const guid = ref.replace(/[{}']/g, "");
  const extra = notes?.length ? { notes } : {};
  // Проверка не зависит от состояния документа — одинаково в предпросмотре и при подтверждении.
  const refusal = bankSettlementPatchRefusal(entitySet, fields);
  if (refusal) return fail(refusal);
  const version = versionCheck();
  const versioned = version ? await hasField(conn, entitySet, "DataVersion") : false;
  if (version?.expected && !versioned)
    throw new InputError(`У ${entitySet} нет DataVersion: уберите expectedDataVersion. Ничего не записано.`);
  if (!confirm) {
    const before = await currentValues(conn, entitySet, guid, fields, versioned ? ["DataVersion"] : []);
    const { DataVersion: dataVersion, ...current } = before ?? {};
    if (version?.expected && dataVersion !== version.expected) return fail(changedSince(dataVersion));
    return ok({
      dryRun: true,
      database: conn.cfg.name,
      willPatch: `${entitySet}(${guid})`,
      ...(typeof dataVersion === "string" ? { dataVersion } : {}),
      ...(await tryPreviewView(conn, entitySet, fields, before ? current : undefined)),
      fields,
      ...extra,
      note: conn.cfg.writable
        ? "Предпросмотр изменения. Чтобы применить, повторите с confirm=true и operationId из этого ответа."
        : `Предпросмотр. ВНИМАНИЕ: запись в базу "${conn.cfg.name}" запрещена — включите ${writableHint(conn.cfg)} (и READ_ONLY=false).`,
    });
  }
  if (version?.expected) {
    const { DataVersion: now } = await readFields(conn, entitySet, guid, ["DataVersion"]);
    if (now !== version.expected) return fail(changedSince(now));
  }
  let updated: ODataEntity;
  try {
    updated = await conn.client.patch<ODataEntity>(`${entitySet}(guid'${guid}')?$format=json`, fields);
  } catch (e) {
    const refusal = await nomenclatureChangeRefused(conn, e, entitySet);
    if (refusal) return fail(refusal);
    throw e;
  }
  // Успех — только по фактически сохранённым значениям (#60): 1С может принять PATCH и при записи
  // объекта перезаполнить часть полей сама.
  const types = await scalarFields(conn, entitySet, fields);
  let stored: Record<string, unknown>;
  try {
    stored = types.size ? await readFields(conn, entitySet, guid, [...types.keys()]) : {};
  } catch (e) {
    return fail(
      `1С приняла изменение, но перечитать объект не удалось (${e instanceof Error ? e.message : String(e)}). ` +
        "Сверьте поля в 1С, прежде чем повторять.",
    );
  }
  const unconfirmed = [...types]
    .filter(([k, t]) => !sameStoredValue(fields[k], stored[k], t))
    .map(([k]) => k);
  if (unconfirmed.length) {
    return fail(
      `1С приняла изменение, но сохранила не всё: не совпали поля ${unconfirmed.join(", ")}` +
        `${unconfirmed.length < types.size ? " (остальные сохранены)" : ""}. ` +
        "Скорее всего, 1С перезаполнила их при записи объекта; повтор того же изменения даст тот же результат.",
    );
  }
  // verified — только когда сверено всё отправленное; табличные части этим путём не сверяются.
  const skipped = Object.keys(fields).filter((k) => !types.has(k));
  return ok({
    updated: true,
    verified: skipped.length === 0,
    database: conn.cfg.name,
    entitySet,
    ref: updated["Ref_Key"] ?? guid,
    description: updated["Description"],
    ...extra,
    ...(skipped.length ? { readbackNote: `Не сверялись (табличные части): ${skipped.join(", ")}.` } : {}),
  });
}

/**
 * Правка строк документа, которую нельзя слепо повторять (добавление/удаление строки:
 * инструмент заново читает документ, и повтор добавил бы ещё одну строку или удалил соседнюю).
 * Подтверждение идёт через журнал операций; для сверки после таймаута в журнал пишется число
 * строк до записи и ожидаемое после.
 */
export async function patchLinesOrPreview(
  conn: Connection,
  entitySet: string,
  ref: string,
  fields: Record<string, unknown>,
  confirm: boolean,
  check: { section: string; before: number; expected: number },
) {
  const guid = ref.replace(/[{}']/g, "");
  const key = { ref: guid };
  if (!confirm) {
    await conn.client.prepareCreate(entitySet, key, { withRefKey: false });
    return patchOrPreview(conn, entitySet, ref, fields, false);
  }
  const updated = await conn.client.patchOnce<ODataEntity>(
    `${entitySet}(guid'${guid}')?$format=json`,
    fields,
    entitySet,
    key,
    { kind: "lineCount", ref: guid, ...check },
  );
  return ok({
    updated: true,
    ...(updated["_operation_replayed"] === true
      ? {
          replayed: true,
          note: "Эта правка уже была применена с данным operationId; повторный PATCH не выполнялся.",
        }
      : {}),
    database: conn.cfg.name,
    entitySet,
    ref: updated["Ref_Key"] ?? guid,
    description: updated["Description"],
  });
}

/**
 * Создаёт подчинённый объект (банковский счёт / контактное лицо) и, при makeMain,
 * проставляет его основным у владельца. dry-run при confirm=false.
 */
async function createSubordinate(
  conn: Connection,
  set: string,
  payload: Record<string, unknown>,
  confirm: boolean,
  main?: { ownerSet: string; ownerRef: string; field: string },
  notes: string[] = [],
) {
  if (!confirm) return createOrPreview(conn, set, payload, false, notes);
  // Метка операции в комментарии — как в предпросмотре (createCore): без неё тело не совпадало с предпросмотром у
  // справочника с комментарием (контактное лицо Розницы, живая rtl, 17.12.2026).
  const created = await conn.client.create<ODataEntity>(set, await withOperationMarker(conn, set, payload));
  const ref = String(created["Ref_Key"] ?? "");
  // Найденный по ссылке объект помечен на удаление — основным его не ставим (ревью 1.1).
  if (main && ref && created["DeletionMark"] !== true) {
    const g = main.ownerRef.replace(/[{}']/g, "");
    try {
      await conn.client.patch(`${main.ownerSet}(guid'${g}')?$format=json`, { [main.field]: ref });
    } catch (e) {
      // Объект уже создан: без этого текста агент сделал бы новый предпросмотр и второй объект (ревью 1.1).
      const why = e instanceof Error ? e.message : String(e);
      throw new ODataError({
        kind: e instanceof ODataError ? e.kind : "unknown",
        message:
          `Объект создан (${set}, ${ref}), но основным у владельца не стал: ${why}. Повторите подтверждение с тем же ` +
          "operationId и аргументами — объект не задвоится, а владельцу поставится эта ссылка. Новый предпросмотр не делайте.",
      });
    }
  }
  return ok({
    created: true,
    ...replayNote(created),
    database: conn.cfg.name,
    entitySet: set,
    ref,
    description: created["Description"],
    ...(main ? { setAsMain: created["DeletionMark"] !== true } : {}),
    ...(notes.length ? { notes } : {}),
  });
}
// Повтор с makeMain приходит сюда же (обёртка сервера не отвечает из журнала): create() отдаёт сохранённый или
// найденный по ссылке объект, а PATCH владельца — та же ссылка в том же поле, повторять его безопасно.

/** Раньше этого срока после попытки операцию нельзя закрыть как неприменённую даже вручную. */
const NOT_APPLIED_MIN_AGE_SEC = 120;

/**
 * Сверка движений после проведения: первая проверка, которой документ знаком. Одна на оба пути post_document — раньше у
 * пути с expectedDataVersion проверок было вдвое меньше. undefined — документ проводит проводки.
 */
async function verifyMovements(conn: Connection, entitySet: string, guid: string, post: boolean) {
  return (
    (await verifyPriceMovements(conn, entitySet, guid, post)) ??
    (await verifyStockMovements(conn, entitySet, guid, post)) ??
    (await verifyMoneyMovements(conn, entitySet, guid, post)) ??
    (await verifySalesMovements(conn, entitySet, guid, post)) ??
    (await verifyTradeAdvance(conn, entitySet, guid, post)) ??
    (await verifyTradeReport(conn, entitySet, guid, post)) ??
    (await verifyTradeCorrection(conn, entitySet, guid, post)) ??
    (await verifyAccountingCorrection(conn, entitySet, guid, post)) ??
    (await verifyUnfGoodsMovements(conn, entitySet, guid, post)) ??
    (await verifyUnfMoneyMovements(conn, entitySet, guid, post)) ??
    (await verifyUnfStockMovements(conn, entitySet, guid, post)) ??
    (await verifyUnfAssemblyMovements(conn, entitySet, guid, post)) ??
    (await verifyTradeAssemblyMovements(conn, entitySet, guid, post)) ??
    (await verifyDebtAdjustmentMovements(conn, entitySet, guid, post)) ??
    (await verifyUnfDocMovements(conn, entitySet, guid, post))
  );
}

export function registerWriteTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.operation.status",
    {
      title: "Статус операции записи",
      description:
        "Состояние операции записи по operationId из предпросмотра. После потери ответа созданный объект " +
        "сверяется по назначенной ссылке (старые операции — по метке), строки документа — по числу строк, " +
        "настройка регистра — по точному составному ключу и отпечатку проверяемых полей. Совпадение фиксирует " +
        "успех без повторной отправки. Для изменения группы, Post/Unpost и неподтверждённого результата " +
        "регистра ответ unverifiable удерживает повтор и требует ручной сверки. Отсутствие объекта само по " +
        "себе не разрешает новый запрос: 1С могла ещё выполнять его, сколько бы времени ни прошло, — ответ " +
        "not_found. Закрыть операцию как not_applied можно только с markNotApplied=true после того, как " +
        "человек сам сверил базу. Новый предпросмотр допустим после not_applied либо rejected с устранённой " +
        "причиной. Ничего не записывает в 1С.",
      inputSchema: z.object({
        database: databaseField,
        operationId: z.string().uuid().describe("operationId из предпросмотра создания"),
        markNotApplied: z
          .boolean()
          .optional()
          .describe(
            "Только по явному решению человека, который сам сверил базу 1С и убедился, что записи нет. " +
              "Сверка всё равно выполняется: найденный объект фиксируется как успех. Не раньше чем через " +
              `${NOT_APPLIED_MIN_AGE_SEC} с после попытки.`,
          ),
      }),
      outputSchema: operationStatusSchema,
    },
    ({ database, operationId, markNotApplied }) =>
      guard("write.operation.status", async () => {
        const conn = ctx.db(database);
        const base = { operationId, database: conn.cfg.name };
        const entry = await conn.client.operationEntry(operationId);
        if (!entry) {
          return ok({
            ...base,
            status: "not_in_journal",
            note: "Операция не найдена в локальном журнале этой базы: подтверждение не выполнялось.",
          });
        }
        const common = {
          ...base,
          entitySet: entry.entitySet,
          // Причина неизвестного исхода или отказа — текст 1С из журнала (#55).
          ...(entry.errorMessage && entry.state !== "succeeded" ? { lastError: entry.errorMessage } : {}),
        };
        if (entry.state === "succeeded") {
          return ok({
            ...common,
            status: "succeeded",
            ref: entry.result?.["Ref_Key"],
            number: entry.result?.["Number"],
            ...(entry.result?.["RecordPath"] ? { recordPath: entry.result["RecordPath"] } : {}),
          });
        }
        if (entry.state === "prepared" && entry.edit?.attempted)
          return ok({
            ...common,
            status: "unverifiable",
            retrySafe: true,
            note:
              "Подтверждение правки отправляли, но успеха журнал не записал. Прочитайте объект: если изменения нет, " +
              "повторите подтверждение с тем же operationId и аргументами — значения пишутся целиком, повтор безопасен.",
          });
        if (entry.state === "prepared") {
          return ok({
            ...common,
            status: "prepared",
            note: "Предпросмотр был, подтверждение не отправлялось.",
          });
        }
        if (entry.state === "rejected") {
          return ok({
            ...common,
            status: "rejected",
            note: "1С отклонила запись. Нужен новый предпросмотр после устранения причины отказа.",
          });
        }
        if (entry.check?.kind === "manual")
          return ok({
            ...common,
            status: "unverifiable",
            note: "Исход изменения группы контрагента неизвестен. Сверьте Parent_Key и версию в 1С; повторная отправка удерживается.",
          });
        if (entry.check?.kind === "registerValues") {
          const check = entry.check;
          try {
            const record = await conn.client.getEntity(`${check.recordPath}?$format=json`);
            if (fingerprintRecordFields(record, check.fields) === check.expectedHash) {
              await conn.client.reconcileOperation(operationId, { RecordPath: check.recordPath });
              return ok({
                ...common,
                status: "found_reconciled",
                recordPath: check.recordPath,
                note: "Точная запись регистра и проверяемые ресурсы совпали с ожидаемыми; результат зафиксирован без повторной отправки.",
              });
            }
          } catch {
            // Missing records and failed reads cannot prove non-application of a delayed request.
          }
          return ok({
            ...common,
            status: "unverifiable",
            recordPath: check.recordPath,
            note: "Точная запись регистра отсутствует, отличается или не прочитана. Требуется ручная сверка; повторная отправка удерживается.",
          });
        }
        if (entry.check?.kind === "createdRef") {
          try {
            const actual = await conn.client.getEntity(
              `${entry.entitySet}(${odataGuid(entry.check.ref)})?$format=json`,
            );
            if (String(actual.Ref_Key).toLowerCase() !== entry.check.ref.toLowerCase())
              return ok({
                ...common,
                status: "unverifiable",
                note: "Прочитана другая ссылка; повтор удерживается.",
              });
            await conn.client.reconcileOperation(operationId, { Ref_Key: entry.check.ref });
            return ok({ ...common, status: "found_reconciled", ref: entry.check.ref });
          } catch (error) {
            if (!(error instanceof ODataError && error.kind === "not_found")) throw error;
            return ok({
              ...common,
              status: "unverifiable",
              note: "Группа по назначенной ссылке пока не найдена; запрос мог ещё выполняться. Повторная запись удерживается.",
            });
          }
        }
        if (entry.check?.kind === "documentState")
          return ok({
            ...common,
            status: "unverifiable",
            note: "Исход изменения документа неизвестен. Нужна ручная сверка версии, полей и состояния; повторная запись удерживается.",
          });
        if (entry.entitySet.startsWith("InformationRegister_"))
          return ok({
            ...common,
            status: "unverifiable",
            note: "Исход записи настройки неизвестен. Сверьте точный составной ключ и ресурсы вручную; повторная отправка заблокирована.",
          });
        const ageSec = Math.round((Date.now() - Date.parse(entry.updatedAt)) / 1000);
        // Отсутствие следа записи не доказывает, что запрос не применился: клиент обрывает ожидание по
        // таймауту, а 1С может закончить запись позже. Поэтому операция закрывается как not_applied только
        // по явному решению человека после ручной сверки (issue #52), и не сразу после попытки.
        const absent = async (what: string, ref?: string) => {
          if (markNotApplied && ageSec >= NOT_APPLIED_MIN_AGE_SEC) {
            await conn.client.markOperationNotApplied(operationId);
            return ok({
              ...common,
              status: "not_applied",
              ...(ref ? { ref } : {}),
              note: `${what} Операция закрыта как неприменённая по ручному подтверждению; для новой записи выполните новый предпросмотр.`,
            });
          }
          return ok({
            ...common,
            status: "not_found",
            ...(ref ? { ref } : {}),
            note:
              `${what} С последней попытки ${ageSec} с. ` +
              (markNotApplied
                ? `Закрыть как неприменённую можно не раньше чем через ${NOT_APPLIED_MIN_AGE_SEC} с — повторите позже. `
                : "Это не доказывает, что запись не дошла: 1С могла ещё выполнять запрос. Не создавайте запись заново. ") +
              "Сверьте базу 1С вручную; если записи точно нет, вызовите write.operation.status с markNotApplied=true.",
          });
        };
        // Правка строк документа — сверяем по числу строк до/после записи.
        if (entry.check?.kind === "lineCount") {
          const { ref, before, expected } = entry.check;
          const count = (await getDocInfo(conn, entry.entitySet, ref)).lines.length;
          if (count === expected && count !== before) {
            await conn.client.reconcileOperation(operationId, { Ref_Key: ref });
            return ok({
              ...common,
              status: "found_reconciled",
              ref,
              note: `В документе ${count} строк(и), как и ожидалось после правки: операция зафиксирована как успешная.`,
            });
          }
          if (count === before)
            return absent(`Правка не видна: в документе по-прежнему ${count} строк(и).`, ref);
          return ok({
            ...common,
            status: "unverifiable",
            ref,
            note: `Число строк ${count} не совпадает ни с исходным (${before}), ни с ожидаемым (${expected}): документ меняли. Проверьте его в 1С вручную.`,
          });
        }
        // Создание с назначенным Ref_Key — сверка простым GET по ссылке (справочники тоже).
        if (entry.refKey) {
          let exists: boolean;
          try {
            await conn.client.getEntity(
              `${entry.entitySet}(guid'${entry.refKey}')?$format=json&$select=Ref_Key`,
            );
            exists = true;
          } catch (e) {
            if (!(e instanceof ODataError && e.kind === "not_found")) throw e;
            exists = false;
          }
          if (exists) {
            await conn.client.reconcileOperation(operationId, { Ref_Key: entry.refKey });
            return ok({
              ...common,
              status: "found_reconciled",
              ref: entry.refKey,
              note:
                "Объект с назначенной ссылкой есть в 1С; операция зафиксирована как успешная. Повторное подтверждение вернёт эту ссылку." +
                (WITH_LINKED_RECORDS.has(entry.entitySet)
                  ? " Связанные записи (регистрация в налоговой, признак основного счёта, окончание у прежнего ответственного) " +
                    "могли не дойти: повторите подтверждение с тем же operationId и аргументами, оно их допишет."
                  : ""),
            });
          }
          // 1.1: повтор подтверждения безопасен — второй объект с этой ссылкой 1С не создаст; закрывать операцию
          // вручную не нужно. Пока этот процесс ждёт ответа на запрос — «ещё идёт».
          if (conn.client.isOperationLive(operationId))
            return ok({
              ...common,
              status: "not_found",
              inProgress: true,
              retrySafe: false,
              note: "Объекта с назначенной ссылкой в 1С пока нет, а запрос записи ещё выполняется. Подождите и спросите снова.",
            });
          if (!markNotApplied)
            return ok({
              ...common,
              status: "not_found",
              retrySafe: true,
              ref: entry.refKey,
              note:
                "Объекта с назначенной ссылкой в 1С нет, запроса записи в этом процессе нет. Повторите подтверждение с тем же " +
                "operationId и теми же аргументами: повтор сначала проверит ссылку, второго объекта 1С не создаст. " +
                "Закрыть операцию вручную (markNotApplied=true) можно, но не нужно.",
            });
          return absent("Объекта с назначенной ссылкой в 1С нет.");
        }
        // executing | outcome_unknown, старые операции без Ref_Key — сверяем с 1С по метке
        if (!(await entityHasComment(conn, entry.entitySet))) {
          return ok({
            ...common,
            status: "unverifiable",
            note: "У этого объекта нет «Комментария», метку не поставить. Проверьте в 1С вручную (по наименованию/номеру).",
          });
        }
        // Ищем по «op:<id>» без квадратных скобок метки: в substringof это класс символов (UUID — только hex и «-»).
        // Number есть только у документов; у справочников — Code (иначе 1С отвечает 400).
        const numberField = entry.entitySet.startsWith("Document_") ? "Number" : "Code";
        const found = await conn.client.getCollection<ODataEntity>(
          `${entry.entitySet}?$format=json&$top=2&$select=Ref_Key,${numberField}&$filter=${encodeURIComponent(
            `substringof('op:${operationId}',Комментарий)`,
          )}`,
        );
        const hit = found.value[0];
        if (hit) {
          await conn.client.reconcileOperation(operationId, hit);
          return ok({
            ...common,
            status: "found_reconciled",
            ref: hit["Ref_Key"],
            number: hit[numberField],
            note: "Объект найден по метке; операция зафиксирована как успешная. Повторное подтверждение вернёт эту ссылку.",
          });
        }
        return absent("По метке объект не найден.");
      }),
  );

  server.registerTool(
    "write.counterparty.create_counterparty",
    {
      title: "Создать контрагента",
      description:
        "Создаёт нового контрагента в справочнике. ПО УМОЛЧАНИЮ это предпросмотр (dry-run) — " +
        "сначала покажите пользователю, что будет создано, и только после явного согласия " +
        "вызовите повторно с confirm=true. Запись идёт в боевую базу, поэтому без подтверждения не создавайте." +
        " " +
        "Сначала поищите его через read.counterparty.find_counterparty. Если контрагент с тем же ИНН уже есть, будет отказ со ссылкой на него (обособленное подразделение с другим КПП разрешено).",
      inputSchema: z.object({
        database: databaseField,
        name: z.string().min(1).describe("Наименование контрагента (Description)"),
        inn: z.string().optional().describe("ИНН"),
        kpp: z.string().optional().describe("КПП"),
        fullName: z.string().optional().describe("Полное наименование"),
        legalType: z
          .enum(["ЮридическоеЛицо", "ФизическоеЛицо", "ИндивидуальныйПредприниматель"])
          .optional()
          .describe(
            "Юридическое лицо, физическое лицо или ИП. В Бухгалтерии ИП записывается как физическое лицо. В Управлении " +
              "торговлей без legalType — юрлицо при ИНН из 10 цифр, иначе отказ с просьбой указать.",
          ),
        phone: z.string().optional().describe("Телефон (в контактную информацию)"),
        email: z.string().optional().describe("Email (в контактную информацию)"),
        address: z.string().optional().describe("Адрес текстом (в контактную информацию, юр. адрес)"),
        ogrn: z.string().optional().describe("ОГРН (пишется, если в базе настроен доп.реквизит «ОГРН»)"),
        partnerRef: z
          .string()
          .trim()
          .regex(GUID_RE, "Ref_Key (GUID)")
          .optional()
          .describe(
            "Управление торговлей, обязательно: Ref_Key партнёра (Catalog_Партнеры), которому принадлежит контрагент. " +
              "Нового партнёра сначала создайте write.counterparty.create_partner.",
          ),
        relations: z
          .array(z.enum(["client", "supplier", "other"]))
          .optional()
          .describe(
            "Розница и УНФ, обязательно: роли контрагента — client (покупатель), supplier (поставщик), other (прочие " +
              "отношения); не выбирайте сами, уточните у пользователя. По роли 1С создаёт договор.",
          ),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      name,
      inn,
      kpp,
      fullName,
      legalType,
      phone,
      email,
      address,
      ogrn,
      partnerRef,
      relations,
      confirm,
    }) =>
      guard("write.counterparty.create_counterparty", async () => {
        const conn = ctx.db(database);
        const set = await resolveSet(conn, CATALOGS.counterparties, "Контрагенты");
        if (await partnerFieldWithoutCatalog(conn, set))
          return fail(
            "У контрагента в этой базе есть партнёр, а справочник «Партнеры» (Catalog_Партнеры) не опубликован в " +
              "OData: контрагент без партнёра в документах не выбирается. Опубликуйте справочник. Ничего не создано.",
          );
        const duplicate = await checkDuplicateInn(conn, set, inn, kpp);
        if (duplicate.refusal) return fail(duplicate.refusal);
        const { fields, notes } = await counterpartyExtras(conn, { phone, email, address, ogrn });
        if (duplicate.note) notes.push(duplicate.note);
        if (await unfRetail(conn)) {
          if (partnerRef) notes.push("partnerRef не применён: в Рознице и УНФ партнёров нет.");
          return createUnfCounterparty(
            conn,
            set,
            { name, inn, kpp, fullName, legalType, relations },
            fields,
            confirm,
            notes,
          );
        }
        if (relations?.length)
          notes.push(
            "relations не применён: роли контрагента задаются в Рознице и УНФ (в Управлении торговлей — у партнёра).",
          );
        if (await tradeCounterpartySchema(conn, set))
          return createTradeCounterparty(
            conn,
            set,
            { name, inn, kpp, fullName, legalType, partnerRef },
            fields,
            confirm,
            notes,
          );
        if (partnerRef) notes.push("partnerRef не применён: в этой базе у контрагента нет партнёра.");
        const payload = clean({
          Description: name,
          ИНН: inn,
          КПП: kpp,
          НаименованиеПолное: fullName,
          ЮридическоеФизическоеЛицо:
            legalType === "ИндивидуальныйПредприниматель" ? "ФизическоеЛицо" : legalType,
          ...fields,
        });
        return createOrPreview(conn, set, payload, confirm, notes);
      }),
  );

  server.registerTool(
    "write.counterparty.create_partner",
    {
      title: "Создать партнёра (УТ 11, КА 2, ERP 2)",
      description:
        "Партнёр — бизнес-сущность Управления торговлей, КА и ERP, которой принадлежат контрагенты (юрлица), договоры, " +
        "соглашения и контактные лица; в Бухгалтерии партнёров нет. Отношения (relations) НЕ выбирайте сами — уточните " +
        "у пользователя. После создания заведите юрлицо: write.counterparty.create_counterparty с partnerRef. По " +
        "умолчанию предпросмотр (dry-run); создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        name: z.string().min(1).describe("Наименование партнёра"),
        fullName: z.string().optional().describe("Полное наименование (по умолчанию — наименование)"),
        privatePerson: z
          .boolean()
          .default(false)
          .describe("true — частное лицо (физлицо без ИП), false — компания (юрлицо или ИП)"),
        relations: z
          .array(z.enum(["client", "supplier", "other"]))
          .min(1)
          .describe("Отношения: client — клиент, supplier — поставщик, other — прочие"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, name, fullName, privatePerson, relations, confirm }) =>
      guard("write.counterparty.create_partner", async () => {
        const conn = ctx.db(database);
        if (await unfRetail(conn)) return fail(UNF_NO_PARTNER);
        return createPartner(conn, { name, fullName, privatePerson, relations }, confirm);
      }),
  );

  server.registerTool(
    "write.entity.mark_for_deletion",
    {
      title: "Пометить на удаление",
      description:
        "Ставит/снимает пометку на удаление у объекта (как в 1С) — мягкое удаление, " +
        "физически данные не стираются. По умолчанию предпросмотр (dry-run); для применения " +
        "повторите с confirm=true и operationId из этого ответа. Полезно, чтобы убрать ошибочно созданную запись." +
        " " +
        "Снять пометку — тот же вызов с mark=false. Проведённый документ установки цен сначала отмените (post_document с post=false). Для проведения и его отмены этот инструмент не нужен — post_document.",
      inputSchema: z.object({
        database: databaseField,
        entitySet: z.string().describe("Имя объекта, напр. Catalog_Контрагенты"),
        // Только GUID: иначе «guid/../Другой_Набор(...)» уводил PATCH к другому объекту в обход защиты (ревью).
        ref: z.string().trim().regex(GUID_RE, "Ref_Key (GUID)").describe("Ref_Key объекта (GUID)"),
        mark: z.boolean().default(true).describe("true — пометить на удаление, false — снять пометку"),
        confirm: confirmField,
      }),
      outputSchema: markForDeletionResultSchema,
    },
    ({ database, entitySet, ref, mark, confirm }) =>
      guard("write.entity.mark_for_deletion", async () => {
        const conn = ctx.db(database);
        await requirePublished(conn, entitySet);
        const guid = ref.replace(/[{}']/g, "");
        const path = `${entitySet}(guid'${guid}')?$format=json`;
        // Проведённый документ цен с пометкой продолжал бы действовать: его записи регистра цен остаются.
        // Только там, где опубликована схема цен (УТ или Бухгалтерия): без регистра цен проверять нечего.
        if (mark && entitySet === PRICE_DOC && (await priceMechanisms(conn)).length) {
          const doc = await conn.client.getEntity<ODataEntity>(
            `${entitySet}(guid'${guid}')?$format=json&$select=Posted`,
          );
          if (doc["Posted"] === true)
            return fail(
              "Документ цен проведён: с пометкой удаления его цены продолжали бы действовать. Сначала отмените " +
                "проведение (write.document.post_document с post=false), затем пометьте. Ничего не изменено.",
            );
        }
        // Предопределённые элементы нужны самой конфигурации («Управленческая организация»). Только в УТ, КА и ERP:
        // в Бухгалтерии и Рознице пометка работает как раньше.
        if (mark && OWN_CATALOGS.has(entitySet) && (await tradeBase(conn))) {
          const element = await conn.client.getEntity<ODataEntity>(
            `${entitySet}(guid'${guid}')?$format=json&$select=Predefined,Description`,
          );
          if (element["Predefined"] === true)
            return fail(
              `«${String(element["Description"])}» — предопределённый элемент 1С, его не помечают на удаление. Ничего не изменено.`,
            );
        }
        if (!confirm) {
          return ok({
            dryRun: true,
            database: conn.cfg.name,
            willPatch: `${entitySet}(${guid})`,
            payload: { DeletionMark: mark },
            note: "Предпросмотр. Чтобы применить пометку, повторите с confirm=true и operationId из этого ответа.",
          });
        }
        let updated: ODataEntity;
        try {
          updated = await conn.client.patch<ODataEntity>(path, { DeletionMark: mark });
        } catch (e) {
          const refusal = await nomenclatureChangeRefused(conn, e, entitySet);
          if (refusal) return fail(refusal);
          throw e;
        }
        return ok({
          updated: true,
          database: conn.cfg.name,
          ref: updated["Ref_Key"] ?? guid,
          deletionMark: updated["DeletionMark"] ?? mark,
        });
      }),
  );

  server.registerTool(
    "write.catalog.create_nomenclature",
    {
      title: "Создать номенклатуру",
      description:
        "Создаёт новую позицию номенклатуры (товар/услуга). ПО УМОЛЧАНИЮ предпросмотр (dry-run): " +
        "покажите пользователю payload и только после согласия повторите с confirm=true и operationId из этого ответа. " +
        "Можно указать артикул, папку (folder — имя группы или Ref_Key) и пометить услугой (isService). " +
        "Запись идёт в боевую базу.",
      inputSchema: z.object({
        database: databaseField,
        name: z.string().min(1).describe("Наименование номенклатуры (Description)"),
        fullName: z.string().optional().describe("Полное наименование"),
        article: z.string().optional().describe("Артикул"),
        folder: z.string().optional().describe("Папка/группа — имя или Ref_Key (для размещения в группе)"),
        isService: z
          .boolean()
          .default(false)
          .describe("true — услуга (Услуга=true, вид «Услуга»), false — товар"),
        kind: z
          .string()
          .optional()
          .describe(
            "Управление торговлей, обязательно: вид номенклатуры — название или Ref_Key. От вида зависят тип, " +
              "серии, характеристики, упаковки; НЕ выбирайте сами — уточните у пользователя.",
          ),
        unit: z
          .string()
          .optional()
          .describe(
            "Управление торговлей: единица измерения — название, код ОКЕИ или Ref_Key (по умолчанию «шт»)",
          ),
        vatRate: z
          .string()
          .optional()
          .describe(
            "Управление торговлей: ставка НДС — название («22%», «Без НДС») или Ref_Key (по умолчанию основная действующая)",
          ),
        accountsFromRef: z
          .string()
          .trim()
          .regex(GUID_RE, "Ref_Key (GUID)")
          .optional()
          .describe(
            "Розница и УНФ: Ref_Key товара или услуги, с которой взять счета учёта (без него — из папки folder, если у " +
              "всех позиций того же типа там одни счета; иначе отказ)",
          ),
        principalRef: z
          .string()
          .trim()
          .regex(GUID_RE, "Ref_Key (GUID)")
          .optional()
          .describe(
            "Управление торговлей, КА, ERP: Ref_Key контрагента-принципала — услуга продаётся по агентской схеме; вид номенклатуры (kind) должен быть для таких услуг",
          ),
        barcode: barcodeField.describe(
          "Розница и Управление торговлей: штрихкод позиции — после создания пишется в регистр «Штрихкоды номенклатуры». " +
            "Штрихкод у другой позиции — отказ до записи",
        ),
        uniqueArticle: z
          .boolean()
          .optional()
          .describe(
            "true — отказ, если позиция с таким артикулом (article) уже есть; без него дубль артикула не проверяется",
          ),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      name,
      fullName,
      article,
      folder,
      isService,
      kind,
      unit,
      vatRate,
      accountsFromRef,
      principalRef,
      barcode,
      uniqueArticle,
      confirm,
      ...rest
    }) =>
      guard("write.catalog.create_nomenclature", async () => {
        const conn = ctx.db(database);
        const set = await resolveSet(conn, CATALOGS.nomenclature, "Номенклатура");
        // Повтор подтверждения: позиция, которой предпросмотр назначил ссылку, уже создана — это она же, не двойник.
        const opId = (rest as { operationId?: unknown }).operationId;
        const own =
          (uniqueArticle || barcode) && confirm && typeof opId === "string"
            ? (await conn.client.operationEntry(opId))?.refKey
            : undefined;
        if (uniqueArticle && article?.trim()) {
          const twin = await articleTwin(conn, set, article.trim(), own);
          if (twin) return fail(twin);
        }
        if (barcode) {
          const refusal = await barcodeRefusal(conn, barcode, own);
          if (refusal) return fail(refusal);
        }
        const created = await createNomenclatureCore();
        if (!barcode || created.isError) return created;
        const sc = created.structuredContent as Record<string, unknown>;
        const notes = (sc["notes"] as string[] | undefined) ?? [];
        if (!confirm)
          return withContent(created, {
            ...sc,
            notes: [
              ...notes,
              `После создания позиции штрихкод ${barcode} запишется в регистр «Штрихкоды номенклатуры».`,
            ],
          });
        const ref = String(sc["ref"] ?? "");
        try {
          const state = await writeBarcode(conn, barcode, ref);
          return withContent(created, {
            ...sc,
            notes: [
              ...notes,
              state === "written" ? `Штрихкод ${barcode} записан.` : `Штрихкод ${barcode} у позиции уже был.`,
            ],
          });
        } catch (e) {
          // Позиция уже создана: без этого текста агент сделал бы новый предпросмотр и вторую позицию.
          throw new ODataError({
            kind: e instanceof ODataError ? e.kind : "unknown",
            message:
              `Номенклатура создана (${ref}), но штрихкод ${barcode} не записан: ${e instanceof Error ? e.message : String(e)}. ` +
              "Повторите подтверждение с тем же operationId и аргументами — позиция не задвоится, а штрихкод запишется. " +
              "Новый предпросмотр не делайте.",
          });
        }
        async function createNomenclatureCore() {
          const parentRef = await folderRefOf(conn, set, folder);
          if (principalRef && !(await tradeNomenclatureSchema(conn, set)))
            return fail(
              "principalRef — только для Управления торговлей, КА и ERP. В Бухгалтерии комитент указывается в строке акта (write.sales.create_act, lines[].principalRef). Ничего не создано.",
            );
          if (await unfRetail(conn))
            return createUnfNomenclature(
              conn,
              set,
              { name, fullName, article, parentRef, isService, kind, unit, vatRate, accountsFromRef },
              confirm,
            );
          if (accountsFromRef)
            return fail(
              "accountsFromRef — только для Розницы и УНФ: здесь счета учёта ставит сама 1С. Ничего не создано.",
            );
          if (await tradeNomenclatureSchema(conn, set))
            return createTradeNomenclature(
              conn,
              set,
              { name, fullName, article, parentRef, isService, kind, unit, vatRate, principalRef },
              confirm,
            );
          const payload = clean({
            Description: name,
            НаименованиеПолное: fullName,
            Артикул: article,
            Parent_Key: parentRef,
            ...(isService ? { Услуга: true } : {}),
          });
          return createOrPreview(conn, set, payload, confirm);
        }
      }),
  );

  server.registerTool(
    "write.catalog.create_contract",
    {
      title: "Создать договор",
      description:
        "Заводит договор контрагента (подчинённый справочник): владелец — контрагент, " +
        "организация, ВИД договора, номер/дата, валюта/тип цен и (опц.) руководитель/подписант. " +
        "ВАЖНО: вид договора (kind) обязателен и его НЕЛЬЗЯ выбирать самостоятельно — " +
        "уточните у пользователя, т.к. один контрагент может быть и покупателем, и поставщиком. " +
        "Номер по умолчанию «б/н», дата — момент предпросмотра. По умолчанию предпросмотр (dry-run); создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        counterpartyRef: z.string().describe("Ref_Key контрагента (владелец договора)"),
        kind: z
          .enum(CONTRACT_KINDS)
          .describe("Вид договора — ОБЯЗАТЕЛЬНО спросить у пользователя, не выбирать самому"),
        number: z.string().optional().describe("Номер договора (по умолчанию «б/н»)"),
        date: z
          .string()
          .optional()
          .describe("Дата договора YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        name: z.string().optional().describe("Наименование договора (по умолчанию «Договор <номер>»)"),
        currency: z
          .string()
          .optional()
          .describe("Валюта взаиморасчётов — код (напр. 643/840) или название (RUB/USD)"),
        priceType: z
          .string()
          .optional()
          .describe("Тип цен — название или код (из справочника Типы цен номенклатуры)"),
        headName: z
          .string()
          .optional()
          .describe("ФИО руководителя/подписанта контрагента (реквизит договора)"),
        headPosition: z
          .string()
          .optional()
          .describe("Должность руководителя контрагента (напр. «Генеральный директор»)"),
        settlementOrder: z
          .enum(["contracts", "invoices", "orders"])
          .optional()
          .describe(
            "Только Управление торговлей: порядок расчётов — по договорам (по умолчанию), по накладным, по заказам.",
          ),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      counterpartyRef,
      kind,
      number,
      date,
      name,
      currency,
      priceType,
      headName,
      headPosition,
      settlementOrder,
      confirm,
    }) =>
      guard("write.catalog.create_contract", async () => {
        const conn = ctx.db(database);
        const set = await resolveSet(conn, CATALOGS.contracts, "Договоры контрагентов");
        if (await unfRetail(conn))
          return createUnfContract(
            conn,
            set,
            {
              organization,
              counterpartyRef,
              kind,
              number,
              date,
              name,
              currency,
              priceType,
              ignored: [
                ...(headName ? ["headName"] : []),
                ...(headPosition ? ["headPosition"] : []),
                ...(settlementOrder ? ["settlementOrder"] : []),
              ],
            },
            confirm,
          );
        if (await tradeCounterpartySchema(conn))
          return createTradeContract(
            conn,
            set,
            {
              organization,
              counterpartyRef,
              kind,
              number,
              date,
              name,
              currency,
              settlementOrder,
              ignored: [
                ...(priceType ? ["priceType"] : []),
                ...(headName ? ["headName"] : []),
                ...(headPosition ? ["headPosition"] : []),
              ],
            },
            confirm,
          );
        const org = await resolveOrg(conn, organization);

        let cur: { ref: string; code?: string } | undefined;
        if (currency)
          cur = await resolveCatalogItem(conn, CATALOGS.currencies, "Справочник «Валюты»", currency);
        const pt = priceType
          ? await resolveCatalogItem(
              conn,
              CATALOGS.priceTypes,
              "Справочник «Типы цен номенклатуры»",
              priceType,
            )
          : undefined;
        if (cur && !cur.code?.trim())
          throw new InputError("Код выбранной валюты неизвестен: нельзя определить валютность договора.");
        const foreign = cur ? cur.code!.trim() !== (conn.behavior.regulatedCurrencyCode ?? "643") : undefined;
        const num = number ?? "б/н";

        const payload = clean({
          Description: name ?? `Договор ${num}`,
          Номер: num,
          Дата: await docDate(conn, date),
          Owner_Key: counterpartyRef,
          ВидДоговора: kind,
          Организация_Key: org.key,
          ВалютаВзаиморасчетов_Key: cur?.ref,
          ТипЦен_Key: pt?.ref,
          РуководительКонтрагента: headName,
          ДолжностьРуководителяКонтрагента: headPosition,
          ...(foreign !== undefined ? { Валютный: foreign } : {}),
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  server.registerTool(
    "write.catalog.create_agreement",
    {
      title: "Создать соглашение (УТ 11, КА 2, ERP 2)",
      description:
        "Соглашение с клиентом или поставщиком — условия продаж и закупок в Управлении торговлей, КА и ERP (в " +
        "Бухгалтерии соглашений нет). Партнёр берётся из контрагента. Сторону (side) НЕ выбирайте сами — уточните у " +
        "пользователя. По умолчанию предпросмотр (dry-run); создание — при confirm=true." +
        " " +
        "priceKindRef задаётся только для side=client. В Бухгалтерии вместо соглашения нужен договор — create_contract.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        side: z
          .enum(["client", "supplier"])
          .describe("С клиентом или с поставщиком — спросить у пользователя"),
        counterpartyRef: z.string().trim().regex(GUID_RE, "Ref_Key (GUID)").describe("Ref_Key контрагента"),
        name: z.string().min(1).describe("Наименование соглашения"),
        number: z.string().optional().describe("Номер (необязательно)"),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — день предпросмотра)"),
        currency: z.string().optional().describe("Валюта — код или название (по умолчанию рубль)"),
        priceKindRef: z
          .string()
          .trim()
          .regex(GUID_RE, "Ref_Key (GUID)")
          .optional()
          .describe("Только с клиентом: Ref_Key вида цен продажи (цены в документах — по нему)"),
        pricesIncludeVat: z.boolean().optional().describe("Цена включает НДС (по умолчанию нет)"),
        useContracts: z
          .boolean()
          .optional()
          .describe("Расчёты по договорам контрагентов (по умолчанию да — так почти у всех соглашений)"),
        agency: z
          .boolean()
          .optional()
          .describe(
            "true — агентское соглашение с принципалом (side=supplier): мы продаём его услуги. date обязательна и не позже первой продажи",
          ),
        rewardPercent: z
          .number()
          .min(0)
          .max(100)
          .optional()
          .describe("Агентское соглашение: вознаграждение, % от продаж"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (args) =>
      guard("write.catalog.create_agreement", async () => {
        const conn = ctx.db(args.database);
        if (await unfRetail(conn)) return fail(UNF_NO_AGREEMENT);
        return createAgreement(conn, args, args.confirm);
      }),
  );

  const BP_ORDER_REF =
    "orderRef — только для Управления торговлей: в Бухгалтерии реализация связывается со счётом покупателю (invoiceRef), в КА и ERP коннектор реализацию пока не создаёт. Ничего не записано.";
  const TRADE_INVOICE_REF =
    "invoiceRef — только для Бухгалтерии: в Управлении торговлей реализация связывается не со счётом, а с заказом клиента. Ничего не записано.";
  /** Поля продаж и закупок Управления торговлей; в Бухгалтерии — отказ, а не молчаливый пропуск. */
  const tradeSalesFields = {
    agreementRef: z
      .string()
      .optional()
      .describe(
        "Управление торговлей: Ref_Key соглашения с клиентом или поставщиком (одно у партнёра — само)",
      ),
    vatTaxation: z
      .string()
      .optional()
      .describe(
        "Управление торговлей: налогообложение НДС (ПродажаОблагаетсяНДС, ПродажаНеОблагаетсяНДС, …); по умолчанию — как в последнем документе организации",
      ),
    paymentDueDate: z
      .string()
      .optional()
      .describe("Управление торговлей: дата оплаты YYYY-MM-DD (по умолчанию — дата документа)"),
    basisRef: z
      .string()
      .optional()
      .describe(
        "Управление торговлей: документ-основание — реализация (возврат клиента, счёт) или приобретение (возврат поставщику)",
      ),
    comment: z.string().optional().describe("Управление торговлей: комментарий"),
  };
  type TradeSalesArgs = { [K in keyof typeof tradeSalesFields]?: unknown } & {
    operationKind?: unknown;
    status?: unknown;
    incomingNumber?: unknown;
    baseDocumentEntity?: unknown;
  };
  const noTradeSales = (a: TradeSalesArgs) => {
    const used = [
      ...Object.keys(tradeSalesFields),
      "dealRef",
      "status",
      "incomingNumber",
      "baseDocumentEntity",
    ].filter((k) => (a as Record<string, unknown>)[k] !== undefined);
    if (used.length)
      throw new InputError(
        `Параметры ${used.join(", ")} — только для Управления торговлей. Ничего не записано.`,
      );
  };
  /** Документ продаж или закупок УТ: сборщик trade-sales; undefined — Бухгалтерия, как раньше. */
  /** Розница и УНФ: складские документы (unf-sales.ts); параметры БП и УТ, которых там нет, — отказ. */
  const unfStock = async (
    conn: Connection,
    kind: UnfStockKind,
    input: UnfStockInput,
    unsupported: Record<string, unknown>,
    confirm: boolean,
  ) => {
    if (!(await unfRetail(conn))) return undefined;
    const used = Object.entries(unsupported)
      .filter(([, v]) => v !== undefined)
      .map(([k]) => k);
    if (namesCharacteristic(input.lines)) return fail(NO_CHARACTERISTICS_RETAIL);
    if (input.lines.some((l) => (l as { seriesRef?: unknown }).seriesRef)) used.push("lines[].seriesRef");
    if (used.length)
      return fail(
        `В Рознице и УНФ у складского документа нет того, что задают параметры ${used.join(", ")}: уберите их. Ничего не записано.`,
      );
    return createUnfStock(conn, kind, input, confirm);
  };

  /**
   * Розница и УНФ: деньги — касса и банк по расчётам с покупателями и поставщиками (unf-money.ts). Параметры
   * Бухгалтерии и УТ, которых у документа Розницы нет, — отказ; settlementDocRef вне Розницы — отказ.
   */
  const UNF_MONEY_KEYS = new Set([
    "database",
    "organization",
    "operationKind",
    "amount",
    "counterpartyRef",
    "contractRef",
    "settlementDocRef",
    "cashRef",
    "cashflowItemRef",
    "purposeText",
    "basis",
    "date",
    "comment",
    "confirm",
    "operationId",
    "responsibleRef",
  ]);
  const unfMoney = async (conn: Connection, kind: UnfMoneyKind, a: Record<string, unknown>) => {
    if (!(await unfRetail(conn))) {
      if (a["settlementDocRef"] !== undefined)
        return fail(
          "settlementDocRef — только для Розницы и УНФ (здесь расчёты — по договору или settlementLines). Ничего не записано.",
        );
      return undefined;
    }
    const used = Object.entries(a)
      .filter(([k, v]) => v !== undefined && !UNF_MONEY_KEYS.has(k))
      .map(([k]) => k);
    if (used.length)
      return fail(
        `В Рознице и УНФ у денежного документа нет того, что задают параметры ${used.join(", ")}: уберите их. Ничего не записано.`,
      );
    const str = (k: string) => (typeof a[k] === "string" ? (a[k] as string) : undefined);
    return createUnfMoney(
      conn,
      kind,
      {
        organization: str("organization"),
        operationKind: str("operationKind"),
        amount: Number(a["amount"]),
        counterpartyRef: str("counterpartyRef"),
        contractRef: str("contractRef"),
        settlementDocRef: str("settlementDocRef"),
        cashRef: str("cashRef"),
        cashflowItemRef: str("cashflowItemRef"),
        purposeText: str("purposeText"),
        basis: str("basis"),
        date: str("date"),
        comment: str("comment"),
      },
      a["confirm"] === true,
    );
  };

  /**
   * Розница и УНФ: приходная и расходная накладные (unf-sales.ts). Параметры Бухгалтерии и УТ, которых у накладной
   * Розницы нет, — отказ, а не тихая потеря; comment — в комментарий документа.
   */
  const unfGoods = async (
    conn: Connection,
    kind: UnfGoodsKind,
    a: {
      organization?: string | undefined;
      counterpartyRef: string;
      contractRef?: string | undefined;
      warehouse?: string | undefined;
      date?: string | undefined;
      sumIncludesVat?: boolean | undefined;
      lines: Array<Record<string, unknown>>;
      confirm: boolean;
    },
    other: Record<string, unknown>,
  ) => {
    if (!(await unfRetail(conn))) return undefined;
    // operationId и responsibleRef — параметры обёртки сервера, не документа; basisRef — основание возврата.
    const { comment, basisRef, operationId: _op, responsibleRef: _resp, ...rest } = other;
    const used = Object.entries(rest)
      .filter(([, v]) => v !== undefined)
      .map(([k]) => k);
    const lineFields = [
      ...new Set(
        a.lines.flatMap((l) => ["incomeAccount", "expenseAccount"].filter((k) => l[k] !== undefined)),
      ),
    ];
    if (used.length || lineFields.length)
      return fail(
        `В Рознице и УНФ у накладной нет того, что задают параметры ${[...used, ...lineFields.map((f) => `lines[].${f}`)].join(", ")}: ` +
          "уберите их. Ничего не записано.",
      );
    return createUnfGoods(
      conn,
      kind,
      {
        organization: a.organization,
        counterpartyRef: a.counterpartyRef,
        contractRef: a.contractRef,
        warehouse: a.warehouse,
        date: a.date,
        sumIncludesVat: a.sumIncludesVat ?? true,
        lines: a.lines as unknown as UnfGoodsLine[],
        comment: typeof comment === "string" ? comment : undefined,
        basisRef: typeof basisRef === "string" ? basisRef : undefined,
      },
      a.confirm,
    );
  };

  const tradeSales = async (
    conn: Connection,
    kind: SalesKind,
    a: Record<string, unknown> & { confirm: boolean },
    opts: { services?: boolean } = {},
  ) => {
    if (!(await tradeSalesSet(conn, kind))) return undefined;
    const s = (k: string) => (typeof a[k] === "string" ? (a[k] as string) : undefined);
    const goods = !opts.services && !["issuedInvoice", "receivedInvoice", "invoice"].includes(kind);
    const input: SalesInput = {
      organization: s("organization"),
      operationKind: s("operationKind"),
      counterpartyRef: s("counterpartyRef"),
      contractRef: s("contractRef"),
      agreementRef: s("agreementRef"),
      warehouse: goods ? await tradeWarehouse(conn, s("warehouse")) : undefined,
      lines: a["lines"] as SalesInput["lines"],
      priceIncludesVat:
        typeof a["sumIncludesVat"] === "boolean" ? (a["sumIncludesVat"] as boolean) : undefined,
      vatTaxation: s("vatTaxation"),
      paymentDueDate: s("paymentDueDate"),
      status: s("status"),
      arrivalDate: s("arrivalDate"),
      basisRef: s("basisRef") ?? s("baseDocumentRef"),
      orderRef: s("orderRef"),
      dealRef: s("dealRef"),
      shipDate: s("shipDate"),
      basisSet: s("baseDocumentEntity"),
      services: opts.services,
      incomingNumber: s("incomingNumber"),
      incomingDate: s("incomingDate"),
      operationCode: s("operationCode"),
      date: s("date"),
      comment: s("comment"),
    };
    return createTradeSales(conn, kind, input, a.confirm);
  };

  server.registerTool(
    "write.sales.create_invoice",
    {
      title: "Создать счёт покупателю",
      description:
        "Создаёт счёт на оплату покупателю (документ) с табличной частью «Товары». " +
        "Документ создаётся НЕПРОВЕДЁННЫМ (черновик) — провести можно вручную в 1С или инструментом post_document. " +
        "Для услуг задавайте content в строке — это «Содержание», именно оно печатается в счёте. " +
        "По умолчанию предпросмотр (dry-run); создание — при confirm=true. " +
        "Контрагент и (опц.) договор — по Ref_Key; позиции — по Ref_Key номенклатуры. " +
        "В Управлении торговлей, КА и ERP — «Счёт на оплату клиенту»: сумма по строкам и график оплаты, без строк товаров; " +
        "основание — basisRef (реализация или, с baseDocumentEntity, заказ клиента).",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        counterpartyRef: z.string().describe("Ref_Key контрагента-покупателя"),
        contractRef: z
          .string()
          .optional()
          .describe("Ref_Key договора (необязательно) — из read.counterparty.list_contracts"),
        date: z
          .string()
          .optional()
          .describe("Дата документа YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        sumIncludesVat: z.boolean().default(true).describe("Сумма включает НДС"),
        orgBankAccount: orgBankAccountField,
        // Счёт на оплату проводок не делает — счета учёта в его строках не нужны.
        lines: z.array(purchaseLine).min(1).describe("Позиции счёта"),
        ...tradeSalesFields,
        baseDocumentEntity: z
          .enum(["Document_РеализацияТоваровУслуг", "Document_ЗаказКлиента"])
          .optional()
          .describe(
            "Управление торговлей, КА, ERP: вид документа-основания basisRef — реализация (по умолчанию) или заказ клиента",
          ),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      counterpartyRef,
      contractRef,
      date,
      sumIncludesVat,
      orgBankAccount,
      lines,
      confirm,
      ...ut
    }) =>
      guard("write.sales.create_invoice", async () => {
        const conn = ctx.db(database);
        const unf = await unfGoods(
          conn,
          "invoice",
          { organization, counterpartyRef, contractRef, date, sumIncludesVat, lines, confirm },
          { ...ut, orgBankAccount },
        );
        if (unf) return unf;
        const trade = await tradeSales(conn, "invoice", {
          ...ut,
          organization,
          counterpartyRef,
          contractRef,
          date,
          sumIncludesVat,
          orgBankAccount,
          lines,
          confirm,
        });
        if (trade) return trade;
        noTradeSales(ut);
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.customerInvoice,
          "Документ «Счёт на оплату покупателю»",
        );
        const org = await resolveOrg(conn, organization);
        const bank = await resolveOrgBankAccount(conn, org.key, orgBankAccount);
        const rows = withVat(buildInvoiceRows(lines), sumIncludesVat);
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          Организация_Key: org.key,
          Контрагент_Key: counterpartyRef,
          ДоговорКонтрагента_Key: contractRef,
          // У счёта на оплату банковский счёт организации зовётся «Структурная единица».
          СтруктурнаяЕдиница_Key: bank,
          СуммаВключаетНДС: sumIncludesVat,
          СуммаДокумента: documentTotal(rows, sumIncludesVat),
          Товары: rows,
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  server.registerTool(
    "write.document.post_document",
    {
      title: "Провести / отменить проведение документа",
      description:
        "Проводит документ (влияет на учёт) или отменяет проведение. По умолчанию предпросмотр (dry-run); " +
        "применение — при confirm=true. Для повторного проведения Posted=true задайте repost=true, post=true и " +
        "expectedDataVersion. Версионный Post использует PostingModeOperational=false без Unpost; проверяет состояние " +
        "документа, не проводки. ВНИМАНИЕ: проведение меняет учётные данные — используйте осознанно.",
      inputSchema: z.object({
        database: databaseField,
        entitySet: z.string().describe("Имя документа, напр. Document_СчетНаОплатуПокупателю"),
        ref: z.string().trim().regex(GUID_RE, "Ref_Key (GUID)").describe("Ref_Key документа (GUID)"),
        expectedDataVersion: expectedDocumentVersion
          .optional()
          .describe(
            "DataVersion документа сейчас — из read.audit.get_document_history (dataVersion) или read.document.get_document. С ней предпросмотр, проведение и проверка после него идут через журнал; если версия документа уже другая — отказ. Post и Unpost — отдельные действия 1С, атомарность не гарантирована.",
          ),
        post: z.boolean().default(true).describe("true — провести, false — отменить проведение"),
        repost: z
          .boolean()
          .optional()
          .describe(
            "Явно разрешить повторный Post уже проведённого документа; требует post=true и expectedDataVersion",
          ),
        confirm: confirmField,
      }),
      outputSchema: postDocumentResultSchema,
    },
    ({ database, entitySet, ref, post, repost, confirm, expectedDataVersion }) =>
      guard("write.document.post_document", async () => {
        if (repost && (!post || expectedDataVersion === undefined))
          throw new InputError("repost=true требует post=true и точную expectedDataVersion.");
        const conn = ctx.db(database);
        await requirePublished(conn, entitySet);
        // Суммы расшифровки банковского документа — и в предпросмотре: ошибку видно до подтверждения (#61).
        if (post) {
          const blocker = await bankPostingBlocker(conn, entitySet, ref.replace(/[{}']/g, ""));
          if (blocker) return fail(blocker);
        }
        if (expectedDataVersion !== undefined) {
          if (post && confirm) {
            const missing = await missingContract(conn, entitySet, ref);
            if (missing) return fail(missing);
          }
          const run = () =>
            guardedDocumentAction(conn, { entitySet, ref, post, repost, expectedDataVersion }, confirm);
          const result = await (post && confirm ? explainOrderRefusal(conn, entitySet, ref, run) : run());
          // Документ цен: проверка — по движениям регистра цен, а не только по состоянию документа.
          const movements =
            confirm && result["done"] === true
              ? await verifyMovements(conn, entitySet, ref, post)
              : undefined;
          return ok({ ...result, ...movements });
        }
        const guid = ref.replace(/[{}']/g, "");
        const action = post ? "Post" : "Unpost";
        const path = `${entitySet}(guid'${guid}')/${action}?$format=json`;
        if (!confirm) {
          return ok({
            dryRun: true,
            database: conn.cfg.name,
            willCall: `${entitySet}(${guid})/${action}`,
            note: "Предпросмотр. Чтобы применить, повторите с confirm=true и operationId из этого ответа.",
          });
        }
        if (post) {
          const missing = await missingContract(conn, entitySet, guid);
          if (missing) return fail(missing);
        }
        // Успех — только по состоянию документа: 1С может ответить 200 и не провести (ошибка в
        // обработке проведения). Повторный Post проведённого документа подтверждает смена DataVersion.
        const statePath = `${entitySet}(guid'${guid}')?$format=json&$select=Posted,DataVersion`;
        const state = () => conn.client.getEntity<{ Posted?: boolean; DataVersion?: string }>(statePath);
        const before = await state();
        const send = () => conn.client.action(path);
        const response: unknown = await (post ? explainOrderRefusal(conn, entitySet, guid, send) : send());
        let after: Awaited<ReturnType<typeof state>>;
        try {
          after = await state();
        } catch (e) {
          return fail(
            `1С приняла ${action}, но перечитать документ не удалось (${e instanceof Error ? e.message : String(e)}). ` +
              "Проверьте в 1С, проведён ли документ, прежде чем повторять.",
          );
        }
        const applied = post
          ? after.Posted === true && (before.Posted !== true || after.DataVersion !== before.DataVersion)
          : after.Posted === false;
        if (!applied) {
          const body = response === undefined ? "" : JSON.stringify(response).slice(0, 500);
          const why = post ? await orderPostingReason(conn, entitySet, guid) : undefined;
          return fail(
            `1С ответила на ${action} без ошибки, но документ ${post ? "не проведён" : "остался проведённым"} ` +
              `(Posted=${String(after.Posted)}${post && before.Posted === true ? ", версия не изменилась" : ""}). ` +
              "Причину покажет проведение документа в самой 1С." +
              (why ? ` ${why}` : "") +
              (body ? ` Ответ 1С: ${body}` : ""),
          );
        }
        // Документ цен проводит не проводки, а записи регистра цен: их и сверяем.
        const movements = await verifyMovements(conn, entitySet, guid, post);
        // Что провёл документ — сразу в ответе: проводки по регистру Хозрасчетный.
        // Сбой чтения проводок не отменяет проведения, только поясняется.
        let postings: Record<string, unknown> = {};
        if (post && (await tradeWithAccounting(conn))) {
          // КА 2 и ERP 2: проводок сразу после проведения нет, это не ошибка.
          postings = {
            postingsNote:
              "Проводки по бухгалтерскому учёту в КА и ERP формируются отдельно — при отражении документов в " +
              "регламентированном учёте. Проверить позже — read.accounting.get_document_postings.",
          };
        } else if (post && !movements) {
          try {
            const p = await getDocumentPostings(conn, entitySet, guid);
            postings = {
              postings: {
                count: p.postingsCount,
                debitTotal: p.debitTotal,
                creditTotal: p.creditTotal,
                byCorrespondence: p.byCorrespondence.slice(0, 20),
              },
              ...(p.postingsCount === 0
                ? { postingsNote: "Документ проведён, но проводок по бухгалтерскому учёту не сформировал." }
                : {}),
            };
          } catch (e) {
            postings = {
              postingsNote: `Проведено; проводки прочитать не удалось: ${e instanceof Error ? e.message : String(e)}`,
            };
          }
        }
        return ok({
          done: true,
          verified: true,
          verificationScope: "document_state",
          database: conn.cfg.name,
          ref: guid,
          action,
          ...postings,
          ...movements,
        });
      }),
  );

  server.registerTool(
    "write.entity.update_entity",
    {
      title: "Изменить объект (общий)",
      description:
        "Изменяет произвольные поля объекта 1С через PATCH по Ref_Key. Имена полей — технические " +
        '(узнать через describe_entity), напр. {"ИНН":"7701234567"}. По умолчанию предпросмотр (dry-run); ' +
        "применение — при confirm=true. Мощный инструмент: меняйте только те поля, что указали. " +
        "После записи поля перечитываются: успех — только если 1С сохранила всё. Договор и счета расчётов " +
        "банковских документов этим инструментом не меняются — write.document.apply_bank_settlement_settings; проведение — " +
        "write.document.post_document, пометка удаления — write.entity.mark_for_deletion.",
      inputSchema: z.object({
        database: databaseField,
        entitySet: z.string().describe("Имя объекта, напр. Catalog_Контрагенты"),
        ref: z.string().describe("Ref_Key объекта (GUID)"),
        fields: z
          .record(z.string(), z.union([z.string(), z.number(), z.boolean(), z.null()]))
          .describe("Поля для изменения: { техническоеИмя: значение }"),
        expectedDataVersion: editVersionField,
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, entitySet, ref, fields, confirm }) =>
      guard("write.entity.update_entity", async () => {
        const conn = ctx.db(database);
        await requirePublished(conn, entitySet);
        if (Object.keys(fields).length === 0) return fail("Не заданы поля для изменения.");
        const service = serviceFieldRefusal(fields);
        if (service) return fail(service);
        // Общий инструмент не обходит проверки частных: цикл и негодный родитель, дубль ИНН контрагента.
        if ("Parent_Key" in fields) {
          const refusal = await parentMoveRefusal(conn, entitySet, ref, fields["Parent_Key"]);
          if (refusal) return fail(refusal);
        }
        const elsewhere = await ownCatalogRefusal(conn, entitySet, fields);
        if (elsewhere) return fail(elsewhere);
        const duplicate = await genericInnCheck(conn, entitySet, ref, fields);
        if (duplicate.refusal) return fail(duplicate.refusal);
        const ka = await stockInAccountingBaseRefusal(conn, entitySet);
        if (ka) return fail(ka);
        const unfEdit = await unfEditTarget(conn, entitySet);
        if (unfEdit) return updateUnfFields(conn, entitySet, unfEdit, ref, fields, confirm);
        const trade = await tradeEditKind(conn, entitySet);
        if (trade) return updateTradeFields(conn, entitySet, trade, ref, fields, confirm);
        if (await tradeSalesEditKind(conn, entitySet)) {
          const refusal = salesWhitelistRefusal(fields) ?? (await salesPostedRefusal(conn, entitySet, ref));
          if (refusal) return fail(refusal);
          return patchOrPreview(conn, entitySet, ref, fields, confirm);
        }
        if (await tradeMoneyEditKind(conn, entitySet))
          return updateTradeMoney(conn, entitySet, ref, fields, confirm, (f) =>
            patchOrPreview(conn, entitySet, ref, f, confirm),
          );
        const refusedKind = await writeoffKindRefusal(conn, entitySet, fields, ref);
        if (refusedKind) return fail(refusedKind);
        return patchOrPreview(conn, entitySet, ref, fields, confirm, duplicate.note ? [duplicate.note] : []);
      }),
  );

  server.registerTool(
    "write.counterparty.update_counterparty",
    {
      title: "Изменить контрагента",
      description:
        "Изменяет реквизиты контрагента по Ref_Key (наименование/ИНН/КПП/полное имя). " +
        "По умолчанию предпросмотр (dry-run); применение — при confirm=true. Указывайте только меняемые поля." +
        " " +
        "Непереданные простые реквизиты не меняются. phone, email и address заменяют только контакт того же вида (address — юридический адрес; нет такого вида — первый найденный вид адреса; несколько строк этого вида заменяются одной); остальные, включая фактический и почтовый адреса, остаются. ogrn меняет только доп.реквизит «ОГРН», прочие доп.реквизиты сохраняются. Другой контрагент с тем же ИНН — отказ (кроме обособленного подразделения с другим КПП). После записи простые реквизиты перечитываются. Нового контрагента создаёт create_counterparty.",
      inputSchema: z.object({
        database: databaseField,
        ref: z.string().trim().regex(GUID_RE, "Ref_Key (GUID)").describe("Ref_Key контрагента"),
        name: z.string().optional().describe("Новое наименование (Description)"),
        inn: z.string().optional().describe("ИНН"),
        kpp: z.string().optional().describe("КПП"),
        fullName: z.string().optional().describe("Полное наименование"),
        phone: z.string().optional().describe("Телефон (контактная информация)"),
        email: z.string().optional().describe("Email (контактная информация)"),
        address: z.string().optional().describe("Адрес текстом (юр. адрес)"),
        ogrn: z.string().optional().describe("ОГРН (если в базе настроен доп.реквизит)"),
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, ref, name, inn, kpp, fullName, phone, email, address, ogrn, confirm }) =>
      guard("write.counterparty.update_counterparty", async () => {
        const conn = ctx.db(database);
        const set = await resolveSet(conn, CATALOGS.counterparties, "Справочник «Контрагенты»");
        const duplicate = await updatedInnCheck(conn, set, ref, inn, kpp);
        if (duplicate.refusal) return fail(duplicate.refusal);
        const fields: Record<string, unknown> = clean({
          Description: name,
          ИНН: inn,
          КПП: kpp,
          НаименованиеПолное: fullName,
        });
        const notes: string[] = [];
        // Табличные части 1С заменяет целиком, поэтому перед их записью читаются прежние строки — одним запросом.
        let current: Promise<Record<string, unknown>> | undefined;
        const currentRows = async (part: string) => {
          current ??= conn.client.getEntity(`${set}(guid'${ref.replace(/[{}']/g, "")}')${buildQuery({})}`);
          const rows = (await current)?.[part];
          // Нет таблицы в ответе — прежние строки не получены: запись стёрла бы их.
          if (!Array.isArray(rows))
            throw new InputError(
              `Не удалось прочитать прежние строки «${part}» контрагента. Ничего не записано.`,
            );
          return rows as Array<Record<string, unknown>>;
        };
        // Контакты — со слиянием: заменяются только строки того же вида (Вид_Key). По типу заменять нельзя:
        // юридический, фактический и почтовый адреса — один тип «Адрес».
        if (phone || email || address) {
          const kinds = await contactKindsForCounterparties(conn);
          const added = buildContactRows(kinds, { phone, email, address });
          notes.push(...missingContactKinds(kinds, { phone, email, address }));
          if (added.length) {
            const merged = replaceContactRows(await currentRows("КонтактнаяИнформация"), added);
            fields["КонтактнаяИнформация"] = merged.rows;
            notes.push(...merged.notes);
          }
        }
        if (ogrn) {
          const prop = await resolveAdditionalProperty(conn, "ОГРН");
          if (prop)
            fields["ДополнительныеРеквизиты"] = withAdditionalValue(
              await currentRows("ДополнительныеРеквизиты"),
              prop,
              ogrn,
            );
          else notes.push("ОГРН не записан: в базе нет доп.реквизита «ОГРН» для контрагентов.");
        }
        if (duplicate.note) notes.push(duplicate.note);
        if (Object.keys(fields).length === 0)
          return fail(["Не задано ни одного поля для изменения.", ...notes].join(" "));
        return patchOrPreview(conn, set, ref, fields, confirm, notes);
      }),
  );

  server.registerTool(
    "write.catalog.update_nomenclature",
    {
      title: "Изменить номенклатуру",
      description:
        "Изменяет реквизиты номенклатуры по Ref_Key (наименование/полное имя/артикул). " +
        "По умолчанию предпросмотр (dry-run); применение — при confirm=true. Указывайте только меняемые поля." +
        " " +
        "Непереданные реквизиты не меняются; переданные после записи перечитываются. УТ 11.5 через OData не даёт менять существующую позицию — при подтверждении инструмент вернёт отказ. Новая позиция — create_nomenclature.",
      inputSchema: z.object({
        database: databaseField,
        ref: z.string().trim().regex(GUID_RE, "Ref_Key (GUID)").describe("Ref_Key номенклатуры"),
        name: z.string().optional().describe("Новое наименование (Description)"),
        fullName: z.string().optional().describe("Полное наименование"),
        article: z.string().optional().describe("Артикул"),
        barcode: barcodeField.describe(
          "Розница и Управление торговлей: добавить позиции штрихкод (регистр «Штрихкоды номенклатуры»; прежние " +
            "штрихкоды остаются). Штрихкод у другой позиции — отказ; уже у этой — ничего не пишется",
        ),
        uniqueArticle: z
          .boolean()
          .optional()
          .describe(
            "true — отказ, если article уже у другой позиции; без него дубль артикула не проверяется",
          ),
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, ref, name, fullName, article, barcode, uniqueArticle, confirm }) =>
      guard("write.catalog.update_nomenclature", async () => {
        const conn = ctx.db(database);
        const set = await resolveSet(conn, CATALOGS.nomenclature, "Справочник «Номенклатура»");
        const fields = clean({ Description: name, НаименованиеПолное: fullName, Артикул: article });
        if (Object.keys(fields).length === 0 && !barcode)
          return fail("Не задано ни одного поля для изменения.");
        if (uniqueArticle && article?.trim()) {
          const twin = await articleTwin(conn, set, article.trim(), ref);
          if (twin) return fail(twin);
        }
        if (!barcode) return patchOrPreview(conn, set, ref, fields, confirm);
        const refusal = await barcodeRefusal(conn, barcode, refGuid(ref));
        if (refusal) return fail(refusal);
        const had = (await barcodeOwners(conn, barcode)).includes(refGuid(ref).toLowerCase());
        const barcodeNote = had
          ? `Штрихкод ${barcode} у позиции уже есть — не пишется.`
          : `Штрихкод ${barcode} ${confirm ? "записан" : "запишется"} в регистр «Штрихкоды номенклатуры».`;
        // Поля позиции — как раньше; штрихкод — отдельная запись регистра после них.
        const patched = Object.keys(fields).length
          ? await patchOrPreview(conn, set, ref, fields, confirm)
          : ok({
              ...(confirm ? { updated: true } : { dryRun: true }),
              database: conn.cfg.name,
              entitySet: set,
              ref: refGuid(ref),
            });
        if (patched.isError) return patched;
        if (confirm && !had)
          try {
            await writeBarcode(conn, barcode, refGuid(ref));
          } catch (e) {
            throw new ODataError({
              kind: e instanceof ODataError ? e.kind : "unknown",
              message:
                `${Object.keys(fields).length ? "Поля позиции изменены, но ш" : "Ш"}трихкод ${barcode} не записан: ` +
                `${e instanceof Error ? e.message : String(e)}. Повторите тот же вызов — изменённые поля останутся, штрихкод запишется.`,
            });
          }
        const sc = patched.structuredContent as Record<string, unknown>;
        return withContent(patched, {
          ...sc,
          notes: [...((sc["notes"] as string[] | undefined) ?? []), barcodeNote],
        });
      }),
  );

  // Общая схема входов для товарных документов (поступление/реализация).
  const goodsDocCommon = {
    database: databaseField,
    organization: organizationField,
    counterpartyRef: z.string().describe("Ref_Key контрагента"),
    contractRef: z
      .string()
      .optional()
      .describe("Ref_Key договора (необязательно) — из read.counterparty.list_contracts"),
    warehouse: z.string().optional().describe("Название, код или Ref_Key склада (если в базе несколько)"),
    date: z.string().optional().describe("Дата документа YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
    sumIncludesVat: z.boolean().default(true).describe("Сумма включает НДС"),
    operationKind: z
      .string()
      .optional()
      .describe(
        "Управление торговлей: хозяйственная операция (по умолчанию основная для документа; комиссия — явно)",
      ),
    ...tradeSalesFields,
  };

  /** Схема закупки: счета доходов/расходов не применяются (Дт 41/19 Кт 60). */
  const purchaseDocInput = {
    ...goodsDocCommon,
    lines: z.array(purchaseLine).min(1).describe("Позиции документа"),
    confirm: confirmField,
  };

  /** Схема продажи: счета доходов/расходов — на документ и (приоритетнее) на строку. */
  const salesDocInput = {
    ...goodsDocCommon,
    incomeAccount: incomeAccountField.describe(
      "Счёт доходов для ВСЕХ строк документа — код как в 1С (напр. «90.01.2») или Ref_Key. " +
        "Счёт, заданный в строке, важнее. Без указания — из регистра «Счета учёта номенклатуры», иначе 90.01.1.",
    ),
    expenseAccount: expenseAccountField.describe(
      "Счёт расходов для ВСЕХ строк документа — код как в 1С (напр. «90.02.2») или Ref_Key. " +
        "Счёт, заданный в строке, важнее. Без указания — из регистра «Счета учёта номенклатуры», иначе 90.02.1.",
    ),
    lines: z.array(saleLine).min(1).describe("Позиции документа"),
    confirm: confirmField,
  };

  /** Реализация: та же схема плюс банковский счёт организации (у возврата его нет). */
  const invoiceRefField = z
    .string()
    .optional()
    .describe(
      "Бухгалтерия: Ref_Key счёта покупателю, по которому эта реализация. Документ получит ссылку на счёт (шапка и " +
        "строки), и get_unpaid_invoices увидит счёт отгруженным. Строки передайте в lines (их можно взять из счёта через get_document)",
    );
  const orderRefField = z
    .string()
    .optional()
    .describe(
      "Управление торговлей: Ref_Key проведённого заказа клиента, который отгружает реализация. Строки " +
        "сопоставляются со строками заказа по номенклатуре; позиции вне заказа, количество сверх строки и закрытый заказ — " +
        "отказ. Соглашение, договор, порядок расчётов и сделка — из заказа",
    );
  const shipmentDealField = z
    .string()
    .optional()
    .describe(
      "Управление торговлей, КА, ERP: Ref_Key открытой сделки клиента для продажи без заказа; у продажи по orderRef сделка — из заказа",
    );
  const shipmentDocInput = {
    ...salesDocInput,
    orgBankAccount: orgBankAccountField,
    invoiceRef: invoiceRefField,
    orderRef: orderRefField,
    dealRef: shipmentDealField,
  };

  server.registerTool(
    "write.purchase.create_purchase",
    {
      title: "Создать поступление от поставщика",
      description:
        "Создаёт документ «Поступление товаров и услуг» (закупка у поставщика): товары — lines (табличная часть «Товары», Дт 41/19 Кт 60), " +
        "услуги в Бухгалтерии — services (аренда, связь, юристы: «Услуги», Дт счёт затрат Кт 60, счёт затрат expenseAccount и статья costItem обязательны). " +
        "Товары и услуги — отдельными документами. " +
        "Документ НЕПРОВЕДЁННЫЙ; провести — вручную в 1С или post_document (счёт расчётов — по настройке договора, источник виден в предпросмотре). " +
        "Позиции могут нести content (Содержание строки). " +
        "По умолчанию dry-run; создание — при confirm=true. Контрагент — поставщик, договор — вида «СПоставщиком».",
      inputSchema: z.object({
        ...purchaseDocInput,
        lines: z.array(receiptLine).min(1).optional().describe("Товары — позиции документа (или services)"),
        services: z
          .array(serviceLine)
          .min(1)
          .optional()
          .describe(
            "Бухгалтерия: услуги (аренда, связь, юристы…) — табличная часть «Услуги», вид операции «Услуги», " +
              "проводки Дт счёт затрат Кт 60. Вместо lines: товары и услуги — отдельными документами, как в 1С.",
          ),
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      counterpartyRef,
      contractRef,
      warehouse,
      date,
      sumIncludesVat,
      lines,
      services,
      confirm,
      ...ut
    }) =>
      guard("write.purchase.create_purchase", async () => {
        const conn = ctx.db(database);
        if (lines && services)
          return fail(
            "Товары (lines) и услуги (services) — отдельными документами: так их оформляет 1С (вид операции «Товары» или «Услуги»). Ничего не записано.",
          );
        if (!lines && !services)
          return fail("Укажите lines (товары) или services (услуги). Ничего не записано.");
        if (services && (await unfRetail(conn)))
          return fail(
            "services — только для Бухгалтерии. В Рознице и УНФ услугу передайте строкой lines с номенклатурой-услугой. Ничего не записано.",
          );
        if (services) {
          if (await tradeSalesSet(conn, "purchase"))
            return fail(
              "services — только для Бухгалтерии. В Управлении торговлей услугу передайте строкой lines с номенклатурой-услугой. Ничего не записано.",
            );
          noTradeSales(ut);
          return createServicesPurchase(conn, {
            organization,
            counterpartyRef,
            contractRef,
            warehouse,
            date,
            sumIncludesVat,
            services,
            confirm,
          });
        }
        if (!lines) return fail("Укажите lines. Ничего не записано.");
        const unf = await unfGoods(
          conn,
          "purchase",
          { organization, counterpartyRef, contractRef, warehouse, date, sumIncludesVat, lines, confirm },
          ut,
        );
        if (unf) return unf;
        const extras = [...new Set(lines.flatMap((l) => RECEIPT_EXTRAS.filter((k) => l[k] !== undefined)))];
        const tradeBase = extras.length > 0 && (await tradeSalesSet(conn, "purchase")) !== undefined;
        if (tradeBase) {
          // УТ: номер ГТД — поле строки приобретения (живая utm, 17.12.2026); страна — у самого номера ГТД.
          if (extras.includes("country"))
            return fail(
              "Параметр строки country в Управлении торговлей не поддержан: страна происхождения — у номера ГТД " +
                "(write.catalog.create_customs_declaration с country). Ничего не записано.",
            );
          const keyed = [];
          for (const [i, l] of lines.entries()) {
            const g = l.customsDeclaration
              ? await findCustomsDeclaration(conn, l.customsDeclaration)
              : undefined;
            if (g && typeof g !== "string") return fail(`Строка ${i + 1}: ${g.refusal}. Ничего не записано.`);
            keyed.push({ ...l, customsDeclarationKey: g });
          }
          const trade = await tradeSales(conn, "purchase", {
            ...ut,
            organization,
            counterpartyRef,
            contractRef,
            warehouse,
            date,
            sumIncludesVat,
            lines: keyed,
            confirm,
          });
          if (trade) return trade;
        }
        // Бухгалтерия: характеристик нет; ГТД и страна — поля строки «Товары» поступления.
        refuseBpCharacteristics(lines);
        const bpExtras = new Map<object, Record<string, string>>();
        for (const [i, l] of lines.entries()) {
          const row: Record<string, string> = {};
          if (l.customsDeclaration) {
            const g = await findCustomsDeclaration(conn, l.customsDeclaration);
            if (typeof g !== "string") return fail(`Строка ${i + 1}: ${g.refusal}. Ничего не записано.`);
            row["НомерГТД_Key"] = g;
          }
          if (l.country) {
            const c = await findCountry(conn, l.country);
            if (typeof c !== "string") return fail(`Строка ${i + 1}: ${c.refusal}. Ничего не записано.`);
            row["СтранаПроисхождения_Key"] = c;
          }
          bpExtras.set(l, row);
        }
        const trade = await tradeSales(conn, "purchase", {
          ...ut,
          organization,
          counterpartyRef,
          contractRef,
          warehouse,
          date,
          sumIncludesVat,
          lines,
          confirm,
        });
        if (trade) return trade;
        noTradeSales(ut);
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.purchases,
          "Документ «Поступление товаров и услуг»",
        );
        const org = await resolveOrg(conn, organization);
        const warehouseKey = await resolveWarehouse(conn, warehouse);
        const { settlement, lineAccountsFor } = await goodsAccounts(
          conn,
          org.key,
          lines,
          "purchase",
          undefined,
          warehouseKey,
        );
        return createGoodsDoc(
          conn,
          set,
          {
            orgKey: org.key,
            counterpartyRef,
            contractRef,
            warehouseKey,
            date,
            sumIncludesVat,
            lines,
            settlement,
            // ГТД и страна — только у строк, где заданы: без них строка та же, что раньше.
            lineAccountsFor: bpExtras.size
              ? (l) => ({ ...lineAccountsFor(l), ...(bpExtras.get(l) ?? {}) })
              : lineAccountsFor,
          },
          confirm,
        );
      }),
  );

  server.registerTool(
    "write.warehouse.create_requisition",
    {
      title: "Создать требование-накладную (материалы на затраты)",
      description:
        "Бухгалтерия: «Требование-накладная», вид операции «Использование материалов» — списание материалов со склада " +
        "на затраты. Счёт затрат expenseAccount и статья costItem — на весь документ (в шапке и строках, как заполняет " +
        "1С); субконто по плану счетов, без обязательной статьи — отказ. Счёт материала строки — из регистра счетов " +
        "номенклатуры или materialAccount, иначе отказ. Себестоимость 1С считает при проведении: Дт счёт затрат Кт 10. " +
        "Документ НЕПРОВЕДЁННЫЙ; провести — post_document. Правка строк не поддерживается: ошибочный документ пометьте " +
        "на удаление и создайте заново. Управление торговлей, КА и ERP: «Внутреннее потребление товаров», операция " +
        "«Списание товаров по требованию» — вместо счетов статья расходов expenseItem; после проведения сверяются " +
        "движения по складу, строки правятся инструментами строк документа. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        warehouse: z
          .string()
          .optional()
          .describe("Склад — название, код или Ref_Key (по умолчанию — склад базы)"),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        expenseAccount: z
          .string()
          .min(1)
          .optional()
          .describe(
            "Бухгалтерия, обязательно: счёт затрат — код как в 1С (26, 44.01, 20.01, 25) или Ref_Key",
          ),
        expenseItem: z
          .string()
          .min(1)
          .optional()
          .describe(
            "Управление торговлей, КА, ERP, обязательно: статья расходов — название, код или Ref_Key. НЕ выбирайте сами — уточните у пользователя",
          ),
        costItem: z.string().optional().describe("Статья затрат — название, код или Ref_Key"),
        itemGroup: z.string().optional().describe("Номенклатурная группа — если её требует счёт (20.01)"),
        department: z.string().optional().describe("Подразделение затрат — название, код или Ref_Key"),
        comment: z.string().optional().describe("Комментарий"),
        lines: z
          .array(
            z.object({
              nomenclatureRef: z
                .string()
                .regex(GUID_RE, "Ref_Key материала (GUID)")
                .describe("Ref_Key материала"),
              quantity: z.number().positive().describe("Количество"),
              materialAccount: z
                .string()
                .optional()
                .describe(
                  "Счёт учёта материала (10.01, 10.06…) — если его нет в регистре счетов номенклатуры",
                ),
              characteristicRef: characteristicRefField,
            }),
          )
          .min(1)
          .describe("Материалы"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.warehouse.create_requisition", async () => {
        const conn = ctx.db(a.database);
        // Ссылки 1С — без фигурных скобок: иначе не найдутся единица и счёт материала.
        a = {
          ...a,
          lines: a.lines.map((l) => ({ ...l, nomenclatureRef: l.nomenclatureRef.replace(/[{}]/g, "") })),
        };
        if (await tradeStockSet(conn, "consumption")) {
          const used = [
            ...(["expenseAccount", "costItem", "itemGroup"] as const).filter((k) => a[k] !== undefined),
            ...(a.lines.some((l) => l.materialAccount) ? ["lines[].materialAccount"] : []),
          ];
          if (used.length)
            return fail(
              `В Управлении торговлей, КА и ERP у внутреннего потребления нет счетов и статей затрат Бухгалтерии: уберите ${used.join(", ")} и задайте expenseItem — статью расходов. Ничего не записано.`,
            );
          if (!a.expenseItem)
            return fail(
              "Управление торговлей: для внутреннего потребления нужна статья расходов (expenseItem) — уточните у пользователя. Ничего не записано.",
            );
          return createTradeConsumption(
            conn,
            {
              organization: a.organization,
              department: a.department,
              warehouse: await tradeWarehouse(conn, a.warehouse),
              expenseItem: a.expenseItem,
              date: a.date,
              comment: a.comment,
              lines: a.lines,
            },
            a.confirm,
          );
        }
        if (a.expenseItem)
          return fail(
            "expenseItem — статья расходов Управления торговлей и КА. В Бухгалтерии — expenseAccount и costItem. Ничего не записано.",
          );
        if (namesCharacteristic(a.lines)) return fail(NO_CHARACTERISTICS_BP);
        const { expenseAccount } = a;
        if (!expenseAccount)
          return fail("Укажите expenseAccount — счёт затрат (26, 44.01…). Ничего не записано.");
        const set = await requireEntity(conn, WRITE_DOCUMENTS.requisition, "Документ «Требование-накладная»");
        const md = await conn.getMetadata();
        const props = (n: string) => new Set(md.entities.get(n)?.properties.map((x) => x.name) ?? []);
        const head = props(set);
        const rowProps = props(`${set}_Материалы`);
        if (!rowProps.has("Счет_Key"))
          throw new InputError(
            "В этой базе у требования-накладной нет таблицы «Материалы»: создать его нельзя. Ничего не записано.",
          );
        const org = await resolveOrg(conn, a.organization);
        const warehouseKey = await resolveWarehouse(conn, a.warehouse);
        // Аналитика затрат — одна на документ: шапка и строки (СчетаУчетаЗатратВТаблице = false).
        const [analytics] = await serviceRowAccounts(
          conn,
          org.key,
          [{ ...a, expenseAccount, nomenclatureRef: a.lines[0]!.nomenclatureRef, vatRate: "БезНДС" }],
          new Set([...head, ...rowProps]),
          (sets, label, query) => resolveCatalogItem(conn, sets, label, query),
          "ПринимаетсяКВычету",
          false,
        );
        const pick = (fields: ReadonlySet<string>) =>
          Object.fromEntries(
            Object.entries(analytics!).filter(([f]) => fields.has(f) && !/НУ|НДС|УСН/.test(f)),
          );
        // Счёт материала: явный → регистр счетов номенклатуры (по складу) → отказ: 41.01 по умолчанию здесь неверен.
        const overrides = await resolveAccountOverrides(
          conn,
          a.lines.map((l) => l.materialAccount),
        );
        const regs = await nomenclatureAccountsMany(
          conn,
          org.key,
          a.lines.map((l) => l.nomenclatureRef),
          { warehouseKey },
        );
        const units = await nomenclatureUnits(
          conn,
          a.lines.map((l) => l.nomenclatureRef),
        );
        const rows = a.lines.map((l, i) => {
          const account =
            (l.materialAccount ? overrides.get(l.materialAccount.trim()) : undefined) ??
            regs?.get(l.nomenclatureRef)?.goods;
          if (!account)
            throw new InputError(
              `Строка ${i + 1}: счёт учёта материала не найден в регистре счетов номенклатуры — укажите materialAccount (10.01, 10.06…). Ничего не записано.`,
            );
          return clean({
            LineNumber: i + 1,
            Номенклатура_Key: l.nomenclatureRef,
            ЕдиницаИзмерения_Key: units.get(l.nomenclatureRef),
            Коэффициент: 1,
            Количество: l.quantity,
            Счет_Key: account,
            ...pick(rowProps),
            ОтражениеВУСН: "Принимаются",
            СпособУчетаНДС: "ПринимаетсяКВычету",
          });
        });
        const payload = clean({
          Date: await docDate(conn, a.date),
          Posted: false,
          ВидОперации: "ИспользованиеМатериалов",
          Организация_Key: org.key,
          Склад_Key: warehouseKey,
          СчетаУчетаЗатратВТаблице: false,
          СпособУчетаМатериаловПоСотруднику: head.has("СпособУчетаМатериаловПоСотруднику")
            ? "Расход"
            : undefined,
          ...pick(head),
          ОтражениеВУСН: "Принимаются",
          НДСвСтоимостиТоваров: head.has("НДСвСтоимостиТоваров") ? "НеИзменять" : undefined,
          СпособУчетаНДС: "ПринимаетсяКВычету",
          Комментарий: a.comment,
          Материалы: rows,
        });
        return createOrPreview(conn, set, payload, a.confirm);
      }),
  );

  server.registerTool(
    "write.money.create_advance_report",
    {
      title: "Создать авансовый отчёт",
      description:
        "Бухгалтерия: «Авансовый отчёт» подотчётного лица — расходы по чекам и квитанциям (вкладка «Прочее», вид " +
        "операции «Покупка, оплата, прочее»). Строка — документ расхода (вид, номер, дата), содержание, сумма, счёт " +
        "затрат expenseAccount и статья costItem (как у поступления услуг: субконто по плану счетов, без обязательной " +
        "статьи — отказ). При проведении: Дт счёт затрат Кт 71.01 по физическому лицу. Чек с тем же номером и датой уже " +
        "в другом отчёте этого лица — предупреждение. Документ НЕПРОВЕДЁННЫЙ; провести — post_document. Правка строк " +
        "не поддерживается: ошибочный отчёт пометьте на удаление и создайте заново. Возместить расходы — " +
        "create_bank_writeoff, create_payout_order или create_cash_payment с operationKind подотчётного лица. Розница и УНФ: " +
        "person — сотрудник (справочник «Сотрудники»), строка — номенклатура-услуга nomenclatureRef, сумма и НДС; счетов, " +
        "статей, подразделения и склада там нет (их параметры — отказ); после проведения сверяются расчёты с подотчётником. " +
        "Управление торговлей, КА и ERP: строка — статья расходов expenseItem вместо счёта; после проведения сверяется " +
        "сумма, списанная с подотчётного лица; товары — не здесь, а поступлением. " +
        "dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        person: z
          .string()
          .describe("Подотчётное физическое лицо — ФИО или Ref_Key (справочник «Физические лица»)"),
        date: z.string().optional().describe("Дата отчёта YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        purpose: z
          .string()
          .optional()
          .describe("Назначение аванса (НазначениеАванса), напр. «Транспортные расходы»"),
        department: z
          .string()
          .optional()
          .describe(
            "Подразделение организации — название, код или Ref_Key (шапка; в строку — department строки)",
          ),
        warehouse: z
          .string()
          .optional()
          .describe("Склад — название, код или Ref_Key (по умолчанию — склад базы)"),
        comment: z.string().optional().describe("Комментарий"),
        expenses: z
          .array(
            z.object({
              documentKind: z
                .string()
                .default("Кассовый чек")
                .describe("Вид документа расхода, как в 1С: «Кассовый чек», «Квитанция», «Чек»"),
              documentNumber: z.string().optional().describe("Номер документа расхода (номер чека)"),
              documentDate: z
                .string()
                .regex(/^\d{4}-\d{2}-\d{2}$/, "дата документа расхода — YYYY-MM-DD")
                .optional()
                .describe("Дата документа расхода YYYY-MM-DD"),
              content: z
                .string()
                .describe("Содержание: что оплачено, напр. «ООО Деловые Линии, перевозка груза»"),
              amount: z.number().positive().describe("Сумма"),
              vatRate: z.enum(VAT_RATES).default("БезНДС").describe("Ставка НДС"),
              nomenclatureRef: z
                .string()
                .regex(GUID_RE, "Ref_Key номенклатуры (GUID)")
                .optional()
                .describe("Ref_Key номенклатуры (необязательно)"),
              expenseAccount: z
                .string()
                .min(1)
                .optional()
                .describe(
                  "Бухгалтерия, обязательно: счёт затрат — код как в 1С (26, 44.01, 20.01, 25) или Ref_Key. В Рознице счетов нет — не задаётся",
                ),
              expenseItem: z
                .string()
                .min(1)
                .optional()
                .describe(
                  "Управление торговлей, КА, ERP, обязательно: статья расходов — название, код или Ref_Key. НЕ выбирайте сами — уточните у пользователя",
                ),
              costItem: z.string().optional().describe("Статья затрат — название, код или Ref_Key"),
              itemGroup: z
                .string()
                .optional()
                .describe("Номенклатурная группа — если её требует счёт (20.01)"),
              department: z.string().optional().describe("Подразделение затрат — название, код или Ref_Key"),
            }),
          )
          .min(1)
          .describe("Расходы — строки вкладки «Прочее»"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.money.create_advance_report", async () => {
        const conn = ctx.db(a.database);
        if (await unfRetail(conn)) {
          // Розница: счетов, статей затрат БП, подразделений организации и склада у отчёта нет — отказ, не тихая потеря.
          const used = [
            ...(a.department !== undefined ? ["department"] : []),
            ...(a.warehouse !== undefined ? ["warehouse"] : []),
            ...new Set(
              a.expenses.flatMap((e) =>
                (["expenseAccount", "expenseItem", "costItem", "itemGroup", "department"] as const)
                  .filter((k) => e[k] !== undefined)
                  .map((k) => `expenses[].${k}`),
              ),
            ),
          ];
          if (used.length)
            return fail(
              `В Рознице и УНФ у авансового отчёта нет того, что задают ${used.join(", ")} (счетов и статей ` +
                "Бухгалтерии там нет): уберите их. Ничего не записано.",
            );
          return createUnfAdvanceReport(
            conn,
            {
              organization: a.organization,
              person: a.person,
              date: a.date,
              purpose: a.purpose,
              comment: a.comment,
              expenses: a.expenses,
            },
            a.confirm,
          );
        }
        if (await tradeAdvanceSet(conn)) {
          const used = [
            ...(a.warehouse !== undefined ? ["warehouse"] : []),
            ...new Set(
              a.expenses.flatMap((e) =>
                (["expenseAccount", "costItem", "itemGroup", "department", "nomenclatureRef"] as const)
                  .filter((k) => e[k] !== undefined)
                  .map((k) => `expenses[].${k}`),
              ),
            ),
          ];
          if (used.length)
            return fail(
              `В Управлении торговлей, КА и ERP у авансового отчёта нет того, что задают ${used.join(", ")}: уберите их; вместо счёта — expenses[].expenseItem (статья расходов), подразделение — одно на документ. Ничего не записано.`,
            );
          return createTradeAdvance(conn, a, a.confirm);
        }
        if (a.expenses.some((e) => e.expenseItem !== undefined))
          return fail(
            "expenseItem — статья расходов Управления торговлей и КА. В Бухгалтерии — expenseAccount и costItem. Ничего не записано.",
          );
        const noAccount = a.expenses.map((e, i) => (e.expenseAccount ? 0 : i + 1)).filter(Boolean);
        if (noAccount.length)
          return fail(
            `Укажите expenseAccount — счёт затрат (26, 44.01…) в строках ${noAccount.join(", ")}. Ничего не записано.`,
          );
        if (await tradeMoneySet(conn, "request"))
          return fail(
            "«Авансовый отчёт» не опубликован в составе OData или устроен иначе. Ничего не записано.",
          );
        const set = await requireEntity(conn, WRITE_DOCUMENTS.advanceReport, "Документ «Авансовый отчёт»");
        const rowProps = new Set(
          (await conn.getMetadata()).entities.get(`${set}_Прочее`)?.properties.map((x) => x.name) ?? [],
        );
        if (!rowProps.has("СчетЗатрат_Key"))
          throw new InputError(
            "В этой базе у авансового отчёта нет вкладки «Прочее» со счётом затрат: создать его нельзя. Ничего не записано.",
          );
        const resolver = (sets: readonly string[], label: string, query: string) =>
          resolveCatalogItem(conn, sets, label, query);
        const org = await resolveOrg(conn, a.organization);
        const person = await resolveCatalogItem(
          conn,
          ["Catalog_ФизическиеЛица"],
          "Физическое лицо",
          a.person,
        );
        const warehouseKey = await resolveWarehouse(conn, a.warehouse);
        const department = a.department?.trim()
          ? (await resolver(["Catalog_ПодразделенияОрганизаций"], "Подразделение", a.department)).ref
          : undefined;
        const analytics = await serviceRowAccounts(
          conn,
          org.key,
          a.expenses.map((e) => ({
            ...e,
            nomenclatureRef: e.nomenclatureRef ?? "",
            expenseAccount: e.expenseAccount ?? "",
          })),
          rowProps,
          resolver,
          "Списывается",
        );
        const rows = a.expenses.map((e, i) =>
          clean({
            LineNumber: i + 1,
            ВидДокВходящий: e.documentKind,
            НомерВходящегоДокумента: e.documentNumber,
            ДатаВходящегоДокумента: e.documentDate ? `${e.documentDate.slice(0, 10)}T00:00:00` : undefined,
            Номенклатура_Key: e.nomenclatureRef,
            Содержание: e.content,
            Сумма: round2(e.amount),
            СтавкаНДС: e.vatRate,
            // Сумма включает НДС (шапка): налог — выделенная часть суммы по ставке.
            СуммаНДС: vatAmount(e.amount, Number(/^НДС(\d+)$/.exec(e.vatRate)?.[1] ?? 0), true),
            ...analytics[i],
          }),
        );
        const notes = await advanceReceiptDuplicates(conn, set, person.ref, a.expenses);
        const payload = clean({
          Date: await docDate(conn, a.date),
          Posted: false,
          ВидОперации: "ПокупкаОплатаПрочее",
          Организация_Key: org.key,
          ФизЛицо_Key: person.ref,
          Склад_Key: warehouseKey,
          ПодразделениеОрганизации_Key: department,
          ВалютаДокумента_Key: await resolveDefaultCurrency(conn),
          КурсДокумента: 1,
          КратностьДокумента: "1",
          СуммаВключаетНДС: true,
          // Как во всех авансовых отчётах рабочих баз.
          НДСВключенВСтоимость: true,
          НДСНеВыделять: a.expenses.every((e) => e.vatRate === "БезНДС"),
          НазначениеАванса: a.purpose,
          Комментарий: a.comment,
          СуммаДокумента: rowsTotal(rows),
          Прочее: rows,
        });
        return createOrPreview(conn, set, payload, a.confirm, notes);
      }),
  );

  server.registerTool(
    "write.purchase.create_supplier_invoice",
    {
      title: "Зарегистрировать счёт от поставщика",
      description:
        "Создаёт документ «Счёт на оплату поставщика» — регистрирует входящий счёт-основание для оплаты " +
        "(подходит для предоплаты, когда товар ещё не пришёл). Проводок НЕ делает (счёт не проводится), " +
        "счета учёта не нужны. Табличная часть «Товары» вмещает и товары, и услуги (напр. доставку — задайте " +
        "content/Содержание). Реквизиты входящего счёта: incomingNumber/incomingDate. " +
        "По умолчанию dry-run; создание — при confirm=true. Контрагент — поставщик, договор — вида «СПоставщиком».",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        counterpartyRef: z.string().describe("Ref_Key контрагента-поставщика"),
        contractRef: z
          .string()
          .optional()
          .describe("Ref_Key договора (вид «СПоставщиком») — из read.counterparty.list_contracts"),
        supplierBankAccountRef: z
          .string()
          .optional()
          .describe("Ref_Key банковского счёта поставщика (БанковскийСчетКонтрагента)"),
        incomingNumber: z.string().optional().describe("Номер входящего счёта поставщика"),
        incomingDate: z.string().optional().describe("Дата входящего счёта YYYY-MM-DD"),
        date: z
          .string()
          .optional()
          .describe("Дата документа YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        comment: z.string().optional().describe("Комментарий к документу"),
        sumIncludesVat: z.boolean().default(true).describe("Сумма включает НДС"),
        lines: z.array(purchaseLine).min(1).describe("Позиции счёта (товары и услуги в одной таблице)"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      counterpartyRef,
      contractRef,
      supplierBankAccountRef,
      incomingNumber,
      incomingDate,
      date,
      comment,
      sumIncludesVat,
      lines,
      confirm,
    }) =>
      guard("write.purchase.create_supplier_invoice", async () => {
        const conn = ctx.db(database);
        if (await unfRetail(conn))
          return createUnfGoods(
            conn,
            "supplierInvoice",
            {
              organization,
              counterpartyRef,
              contractRef,
              date,
              sumIncludesVat,
              lines,
              comment,
              header: Object.fromEntries(
                Object.entries({
                  НомерВходящегоДокумента: incomingNumber,
                  ДатаВходящегоДокумента: incomingDate ? `${incomingDate.slice(0, 10)}T00:00:00` : undefined,
                  БанковскийСчетПоставщика_Key: supplierBankAccountRef,
                }).filter((e): e is [string, string] => typeof e[1] === "string"),
              ),
            },
            confirm,
          );
        if (await tradeSalesSet(conn, "purchase")) return fail(SUPPLIER_INVOICE_IN_TRADE);
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.supplierInvoice,
          "Документ «Счёт на оплату поставщика»",
        );
        const org = await resolveOrg(conn, organization);
        const rows = withVat(buildGoodsRows(lines, noAccounts), sumIncludesVat);
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          Организация_Key: org.key,
          Контрагент_Key: counterpartyRef,
          ДоговорКонтрагента_Key: contractRef,
          БанковскийСчетКонтрагента_Key: supplierBankAccountRef,
          НомерВходящегоДокумента: incomingNumber,
          ДатаВходящегоДокумента: incomingDate ? odataDate(new Date(`${incomingDate}T00:00:00`)) : undefined,
          Комментарий: comment,
          СуммаВключаетНДС: sumIncludesVat,
          СуммаДокумента: documentTotal(rows, sumIncludesVat),
          Товары: rows,
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  server.registerTool(
    "write.money.create_payout_order",
    {
      title: "Создать платёжное поручение (исходящее) контрагенту",
      description:
        "Создаёт документ «Платёжное поручение» — исходящую выплату контрагенту (напр. оплата " +
        "по агентскому договору / услугам, зеркало платёжки, уже ушедшей в банк). Документ ВСЕГДА " +
        "создаётся НЕПРОВЕДЁННЫМ (Posted=false) — эта операция намеренно не проводит документ, " +
        "проведение делайте отдельно через post_document, если вообще нужно. Номер (number) — " +
        "задаётся явно вызывающим (обычно чтобы совпасть с номером уже отправленной банковской " +
        "платёжки), не генерируется автоматически. По умолчанию dry-run (confirm=false); создание — " +
        "при confirm=true. Счёт организации и валюта — резолвятся автоматически, если не заданы. " +
        "Бухгалтерия, подотчётному лицу на карту: operationKind «ПеречислениеПодотчетномуЛицу» и person вместо " +
        "counterpartyRef — получатель, его ИНН и счёт (personBankAccount) берутся из «Физических лиц».",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        counterpartyRef: z
          .string()
          .optional()
          .describe("Ref_Key контрагента-получателя (из find_counterparty); подотчётному лицу — person"),
        person: z
          .string()
          .optional()
          .describe(
            "Бухгалтерия, operationKind «ПеречислениеПодотчетномуЛицу»: подотчётное физическое лицо — ФИО или Ref_Key " +
              "(вместо counterpartyRef и contractRef); счёт получателя — personBankAccount",
          ),
        personBankAccount: personBankAccountField,
        counterpartyAccountRef: z
          .string()
          .optional()
          .describe("Ref_Key банковского счёта контрагента (СчетКонтрагента_Key)"),
        contractRef: z
          .string()
          .optional()
          .describe(
            "Ref_Key договора с контрагентом (ДоговорКонтрагента_Key) — из read.counterparty.list_contracts",
          ),
        amount: z.number().positive().describe("Сумма документа"),
        number: z
          .string()
          .describe(
            "Номер документа — задайте явно (напр. чтобы совпасть с номером банковской платёжки). " +
              "1С автонумерует новые документы только если Number не передан вовсе — но здесь он обязателен.",
          ),
        date: z
          .string()
          .optional()
          .describe("Дата документа YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        purposeText: z.string().describe("Назначение платежа (НазначениеПлатежа)"),
        recipientText: z
          .string()
          .optional()
          .describe(
            "Текст получателя — как печатается в платёжке (ТекстПолучателя). Обязателен для контрагента; подотчётному лицу — по умолчанию его ФИО",
          ),
        recipientInn: z.string().optional().describe("ИНН получателя"),
        recipientKpp: z.string().optional().describe("КПП получателя"),
        payerText: z.string().optional().describe("Текст плательщика (по умолчанию — имя организации)"),
        payerInn: z.string().optional().describe("ИНН плательщика (по умолчанию — ИНН организации)"),
        orgBankAccount: orgBankAccountField,
        responsibleRef: z
          .string()
          .optional()
          .describe(
            "Ref_Key ответственного — пользователя 1С (read.catalog.list_users); помеченный, недействительный и служебный — отказ",
          ),
        cashflowItemRef: z
          .string()
          .optional()
          .describe("Ref_Key статьи движения денежных средств (СтатьяДвиженияДенежныхСредств_Key)"),
        currencyRef: z.string().optional().describe("Ref_Key валюты документа; без указания — рубль (643)"),
        vatRate: z.enum(VAT_RATES).default("БезНДС").describe("Ставка НДС"),
        operationKind: z
          .string()
          .default("ОплатаПоставщику")
          .describe("Вид операции (ВидОперации), напр. ОплатаПоставщику"),
        priority: z.number().int().default(5).describe("Очередность платежа (ОчередностьПлатежа)"),
        comment: z.string().optional().describe("Комментарий к документу"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      counterpartyRef,
      person,
      personBankAccount: personAccount,
      counterpartyAccountRef,
      contractRef,
      amount,
      number,
      date,
      purposeText,
      recipientText,
      recipientInn,
      recipientKpp,
      payerText,
      payerInn,
      orgBankAccount,
      responsibleRef,
      cashflowItemRef,
      currencyRef,
      vatRate,
      operationKind,
      priority,
      comment,
      confirm,
    }) =>
      guard("write.money.create_payout_order", async () => {
        const conn = ctx.db(database);
        if (await tradeMoneySet(conn, "request")) return fail(PAYOUT_ORDER_IN_TRADE);
        const set = await requireEntity(conn, WRITE_DOCUMENTS.paymentOrder, "Документ «Платёжное поручение»");
        // Подотчётному лицу: получатель — физическое лицо и его счёт (карта), без договора.
        const acc = await accountableFields(
          { operationKind, person, counterpartyRef, contractRef },
          (sets, label, query) => resolveCatalogItem(conn, sets, label, query),
          "paymentOrder",
        );
        if (!acc && !counterpartyRef)
          return fail(
            "Укажите counterpartyRef — получателя (или person для «ПеречислениеПодотчетномуЛицу»). Ничего не записано.",
          );
        if (!acc && !recipientText)
          return fail("Укажите recipientText — текст получателя. Ничего не записано.");
        const card = acc ? await personBankAccount(conn, acc.personRef, personAccount) : undefined;
        if (acc && !card?.ref && !counterpartyAccountRef)
          return fail(
            `Счёт получателя: ${card?.reason}. Без счёта банк платёж не примет. Ничего не записано.`,
          );
        if (!acc && personAccount)
          return fail("personBankAccount — только вместе с person. Ничего не записано.");
        const personInn = acc ? await personInnOf(conn, acc.personRef) : undefined;
        const responsible = await checkResponsible(conn, responsibleRef);
        const org = await resolveOrgOrDefault(conn, organization);
        const [resolvedOrgAccount, resolvedCurrency] = await Promise.all([
          // Через общий резолвер: принимает название/номер счёта, а не только Ref_Key.
          resolveOrgBankAccount(conn, org.ref, orgBankAccount),
          currencyRef ? Promise.resolve(currencyRef) : resolveDefaultCurrency(conn),
        ]);
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          Number: number,
          Организация_Key: org.ref,
          СчетОрганизации_Key: resolvedOrgAccount,
          ...(acc ? acc.fields : { Контрагент: counterpartyRef, Контрагент_Type: COUNTERPARTY_TYPE }),
          СчетКонтрагента_Key: counterpartyAccountRef ?? card?.ref,
          ДоговорКонтрагента_Key: contractRef,
          СуммаДокумента: amount,
          СтавкаНДС: vatRate,
          ВидОперации: operationKind,
          ОчередностьПлатежа: priority,
          НазначениеПлатежа: purposeText,
          ТекстПолучателя: recipientText ?? acc?.personName,
          ИННПолучателя: recipientInn ?? personInn,
          КПППолучателя: recipientKpp,
          ТекстПлательщика: payerText ?? org.name,
          ИННПлательщика: payerInn ?? org.inn,
          Ответственный_Key: responsible,
          СтатьяДвиженияДенежныхСредств_Key: cashflowItemRef,
          ВалютаДокумента_Key: resolvedCurrency,
          Комментарий: comment,
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  server.registerTool(
    "write.sales.create_shipment",
    {
      title: "Создать реализацию покупателю",
      description:
        "Создаёт документ «Реализация товаров и услуг» (отгрузка покупателю) с табличной частью «Товары». " +
        "Документ НЕПРОВЕДЁННЫЙ; провести — вручную в 1С или post_document (тогда 1С сформирует проводки Дт 62 Кт 90, Дт 90 Кт 41 и др.; счёт расчётов — по настройке договора, источник виден в предпросмотре). " +
        "Позиции могут нести content (Содержание строки — печатается в УПД) и свои счета доходов/расходов. " +
        "По умолчанию dry-run; создание — при confirm=true. Контрагент — покупатель, договор — вида «СПокупателем».",
      inputSchema: z.object(shipmentDocInput),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      counterpartyRef,
      contractRef,
      warehouse,
      date,
      sumIncludesVat,
      incomeAccount,
      expenseAccount,
      orgBankAccount,
      invoiceRef,
      orderRef,
      lines,
      confirm,
      ...ut
    }) =>
      guard("write.sales.create_shipment", async () => {
        const conn = ctx.db(database);
        if (invoiceRef && (await tradeSalesSet(conn, "shipment"))) return fail(TRADE_INVOICE_REF);
        const unf = await unfGoods(
          conn,
          "shipment",
          { organization, counterpartyRef, contractRef, warehouse, date, sumIncludesVat, lines, confirm },
          { ...ut, incomeAccount, expenseAccount, orgBankAccount, invoiceRef, orderRef },
        );
        if (unf) return unf;
        const trade = await tradeSales(conn, "shipment", {
          ...ut,
          orderRef,
          organization,
          counterpartyRef,
          contractRef,
          warehouse,
          date,
          sumIncludesVat,
          lines,
          confirm,
        });
        if (trade) return trade;
        noTradeSales(ut);
        if (orderRef) return fail(BP_ORDER_REF);
        const set = await requireEntity(conn, WRITE_DOCUMENTS.sales, "Документ «Реализация товаров и услуг»");
        const org = await resolveOrg(conn, organization);
        const warehouseKey = await resolveWarehouse(conn, warehouse);
        const bank = await resolveOrgBankAccount(conn, org.key, orgBankAccount);
        const { settlement, lineAccountsFor } = await goodsAccounts(
          conn,
          org.key,
          lines,
          "shipment",
          {
            income: incomeAccount,
            expense: expenseAccount,
          },
          warehouseKey,
        );
        return createGoodsDoc(
          conn,
          set,
          {
            orgKey: org.key,
            counterpartyRef,
            contractRef,
            warehouseKey,
            date,
            sumIncludesVat,
            lines,
            settlement,
            bankAccountKey: bank,
            lineAccountsFor,
            invoiceKey: await invoiceLinkOf(conn, set, invoiceRef, org.key, counterpartyRef),
          },
          confirm,
        );
      }),
  );

  server.registerTool(
    "write.document.update_document_lines",
    {
      title: "Изменить строки документа",
      description:
        "Заменяет табличную часть «Товары» существующего документа новым набором строк и пересчитывает сумму. " +
        "В Рознице и УНФ — отказ: строки меняют по одной (remove_document_line, add_document_line). " +
        "Поддержаны: счёт покупателю, поступление, реализация (и товарами, и услугами), акт об оказании услуг. " +
        "Строки пишутся в ту табличную часть, которая у документа заполнена («Товары» или «Услуги»). " +
        "Документ должен быть НЕПРОВЕДЁННЫМ " +
        "(если проведён — сначала отмените проведение через post_document). По умолчанию dry-run; применение — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        entitySet: z.string().describe("Имя документа, напр. Document_РеализацияТоваровУслуг"),
        ref: z.string().describe("Ref_Key документа"),
        lines: z
          .array(saleLine)
          .min(1)
          .describe(
            "Новый полный набор строк (заменяет прежние). В Бухгалтерии строка сохраняет прежние содержание, " +
              "субконто и счета доходов и расходов, если номенклатура встречается в документе один раз и content и счета " +
              "в строке не заданы; счёт учёта и НДС — по регистру, как при создании. При повторе номенклатуры задайте content явно. " +
              "В Управлении торговлей у товара с характеристикой укажите characteristicRef: без него — отказ",
          ),
        expectedDataVersion: editVersionField,
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, entitySet, ref, lines, confirm }) =>
      guard("write.document.update_document_lines", async () => {
        const conn = ctx.db(database);
        await requirePublished(conn, entitySet);
        const ka = await stockInAccountingBaseRefusal(conn, entitySet);
        if (ka) return fail(ka);
        const trade = await tradeEditKind(conn, entitySet);
        if (trade) return replaceTradeLines(conn, entitySet, trade, ref, lines, confirm);
        const salesKind = await tradeSalesEditKind(conn, entitySet);
        if (salesKind)
          return editTradeSalesLines(conn, entitySet, salesKind, ref, { op: "replace", lines }, async (f) =>
            rowsCheck(
              conn,
              entitySet,
              ref,
              f["Товары"] as Array<Record<string, unknown>>,
              await patchOrPreview(conn, entitySet, ref, f, confirm),
            ),
          );
        refuseBpCharacteristics(lines);
        const info = await getDocInfo(conn, entitySet, ref.replace(/[{}']/g, ""));
        // Отказ по виду документа — раньше совета отменить проведение: иначе пользователь распровёл бы документ впустую.
        const refusal = purchaseEditRefusal(entitySet, info, lines);
        if (refusal) return fail(refusal);
        if (info.lines.length === 0 && info.agentCount > 0)
          return fail(
            "В документе заполнены только «Агентские услуги» (услуги комитентов): их строки коннектор не меняет, а новые " +
              "строки встали бы рядом как собственные услуги. Измените документ в 1С. Ничего не записано.",
          );
        if (info.posted) {
          return fail(
            "Документ проведён. Сначала отмените проведение (post_document с post=false), затем меняйте строки.",
          );
        }
        const built = await buildSectionRows(
          conn,
          entitySet,
          info.orgKey,
          inheritPreviousRows(lines, info.lines),
          info.section,
          info.warehouseKey,
          info.receiverKey,
          info.invoiceKey,
          info.lines,
          info.sumIncludesVat,
        );
        if (!built) {
          return fail(
            "Поддерживаются: счёт покупателю, поступление/реализация товаров и услуг, акт об оказании " +
              "услуг, возвраты, перемещение, оприходование, списание товаров.",
          );
        }
        return patchOrPreview(
          conn,
          entitySet,
          ref,
          // Остальные ТЧ (в том числе агентские услуги) остаются как есть, но в сумму документа входят.
          { [info.section]: built.rows, СуммаДокумента: round2(built.total + info.otherTotal) },
          confirm,
        );
      }),
  );

  // === Фаза 1: товарные складские документы ===

  const whLines = z
    .array(
      z.object({
        nomenclatureRef: z.string().describe("Ref_Key номенклатуры"),
        quantity: z.number().positive().describe("Количество"),
        price: z.number().nonnegative().default(0).describe("Цена за единицу (для оценки)"),
        seriesRef: z
          .string()
          .optional()
          .describe(
            "Управление торговлей, только перемещение: Ref_Key серии номенклатуры, если вид номенклатуры ведёт серии",
          ),
        characteristicRef: characteristicRefField,
      }),
    )
    .min(1)
    .describe("Позиции документа");
  /** Серии — только в Управлении торговлей: в Бухгалтерии их некуда записать. */
  const noSeries = (lines: Array<CharacteristicLine & { seriesRef?: string | undefined }>) => {
    refuseBpCharacteristics(lines);
    if (lines.some((l) => l.seriesRef))
      throw new InputError("seriesRef поддерживается только в Управлении торговлей. Ничего не записано.");
  };
  /** Склад в УТ обязателен: документ без склада 1С не проведёт. */
  const tradeWarehouse = async (conn: Connection, name: string | undefined, label = "Склад") => {
    const ref = await resolveWarehouse(conn, name);
    if (!ref) throw new InputError(`${label}: укажите склад (в базе их несколько). Ничего не записано.`);
    return ref;
  };
  const tradeComment = z.string().optional().describe("Управление торговлей: комментарий документа");
  const tradeDepartment = z
    .string()
    .optional()
    .describe(
      "Управление торговлей: подразделение (аналитика доходов и расходов) — название, код или Ref_Key; без него поле пустое",
    );

  const toGoodsLines = (
    lines: Array<{ nomenclatureRef: string; quantity: number; price: number }>,
  ): GoodsLine[] => lines.map((l) => ({ ...l, vatRate: "БезНДС" }));

  for (const [name, kind, title, what] of [
    ["write.sales.create_customer_order", "customerOrder", "Создать заказ клиента", "клиента"],
    ["write.purchase.create_supplier_order", "supplierOrder", "Создать заказ поставщику", "поставщику"],
  ] as const)
    server.registerTool(
      name,
      {
        title,
        description:
          `Управление торговлей (и КА, ERP): создаёт «Заказ ${what}» со строками товаров, складом и соглашением. По умолчанию ` +
          `статус «${kind === "customerOrder" ? "К обеспечению" : "Не согласован"}» (status — иначе). Хозяйственные операции: ` +
          `${SALES_OPS[kind]!.join(", ")}. НЕПРОВЕДЁННЫЙ; провести — post_document. dry-run/confirm. В Бухгалтерии — отказ.`,
        inputSchema: z.object({
          ...goodsDocCommon,
          lines: z
            .array(kind === "customerOrder" ? saleLine : purchaseLine)
            .min(1)
            .describe("Позиции заказа"),
          status: z
            .string()
            .optional()
            .describe("Статус заказа (значение 1С, напр. КОбеспечению, НеСогласован)"),
          ...(kind === "customerOrder"
            ? {
                dealRef: z
                  .string()
                  .optional()
                  .describe(
                    "Управление торговлей, КА, ERP: Ref_Key открытой сделки этого клиента (read.crm.get_deals)",
                  ),
                shipDate: z
                  .string()
                  .regex(/^\d{4}-\d{2}-\d{2}$/, "дата — YYYY-MM-DD")
                  .optional()
                  .describe(
                    "Управление торговлей, КА, ERP: дата отгрузки. С ней строки сразу «Отгрузить», и реализация по orderRef закроет заказ; товар должен быть на складе. Без неё обеспечение строк настраивают в 1С",
                  ),
              }
            : {}),
          ...(kind === "supplierOrder"
            ? {
                arrivalDate: z
                  .string()
                  .regex(/^\d{4}-\d{2}-\d{2}$/, "дата — YYYY-MM-DD")
                  .optional()
                  .describe(
                    "Дата поступления YYYY-MM-DD, одна на заказ; обязательна для статуса «Подтвержден»: без неё 1С заказ не проводит",
                  ),
              }
            : {}),
          confirm: confirmField,
        }),
        outputSchema: createResultSchema,
      },
      (a) =>
        guard(name, async () => {
          const conn = ctx.db(a.database);
          const {
            database: _db,
            organization,
            counterpartyRef,
            contractRef,
            warehouse,
            date,
            sumIncludesVat,
            lines,
            confirm,
            ...other
          } = a;
          const unf = await unfGoods(
            conn,
            kind,
            { organization, counterpartyRef, contractRef, warehouse, date, sumIncludesVat, lines, confirm },
            other,
          );
          if (unf) return unf;
          const trade = await tradeSales(conn, kind, a);
          if (trade) return trade;
          return fail(
            `Заказ ${what} — документ Управления торговлей; в этой базе его нет или он устроен иначе. Ничего не записано.`,
          );
        }),
    );

  server.registerTool(
    "write.warehouse.create_return_from_customer",
    {
      title: "Создать возврат товаров от покупателя",
      description:
        "Создаёт документ «Возврат товаров от покупателя» с табличной частью «Товары». НЕПРОВЕДЁННЫЙ; " +
        "провести — post_document (проводки сторнируют реализацию: Дт 90.02 Кт 41, Дт 62 Кт 90.01 со знаком минус; счёт расчётов — по настройке договора, источник виден в предпросмотре). " +
        "dry-run/confirm. Контрагент — покупатель.",
      inputSchema: z.object(salesDocInput),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      counterpartyRef,
      contractRef,
      warehouse,
      date,
      incomeAccount,
      expenseAccount,
      lines,
      confirm,
      ...ut
    }) =>
      guard("write.warehouse.create_return_from_customer", async () => {
        const conn = ctx.db(database);
        const { sumIncludesVat, ...utRest } = ut as Record<string, unknown>;
        const unf = await unfGoods(
          conn,
          "returnFromCustomer",
          {
            organization,
            counterpartyRef,
            contractRef,
            warehouse,
            date,
            sumIncludesVat: typeof sumIncludesVat === "boolean" ? sumIncludesVat : undefined,
            lines,
            confirm,
          },
          { ...utRest, incomeAccount, expenseAccount },
        );
        if (unf) return unf;
        const trade = await tradeSales(conn, "returnFromCustomer", {
          ...ut,
          organization,
          counterpartyRef,
          contractRef,
          warehouse,
          date,
          lines,
          confirm,
        });
        if (trade) return trade;
        noTradeSales(ut);
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.returnFromCustomer,
          "Документ «Возврат товаров от покупателя»",
        );
        const org = await resolveOrg(conn, organization);
        const warehouseKey = await resolveWarehouse(conn, warehouse);
        const { settlement, lineAccountsFor } = await goodsAccounts(
          conn,
          org.key,
          lines,
          "shipment",
          {
            income: incomeAccount,
            expense: expenseAccount,
          },
          warehouseKey,
        );
        const included = sumIncludesVat !== false;
        const rows = withVat(buildGoodsRows(lines, lineAccountsFor), included);
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          Организация_Key: org.key,
          Склад_Key: warehouseKey,
          Контрагент_Key: counterpartyRef,
          ДоговорКонтрагента_Key: contractRef,
          СчетУчетаРасчетовСКонтрагентом_Key: settlement,
          СуммаВключаетНДС: included,
          СуммаДокумента: documentTotal(rows, included),
          Товары: rows,
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  server.registerTool(
    "write.warehouse.create_return_to_supplier",
    {
      title: "Создать возврат товаров поставщику",
      description:
        "Создаёт документ «Возврат товаров поставщику» с табличной частью «Товары». НЕПРОВЕДЁННЫЙ; " +
        "провести — post_document (проводки сторнируют поступление: Дт 60 Кт 41/19; счёт расчётов — по настройке договора, источник виден в предпросмотре). dry-run/confirm. " +
        "Контрагент — поставщик.",
      inputSchema: z.object(purchaseDocInput),
      outputSchema: createResultSchema,
    },
    ({ database, organization, counterpartyRef, contractRef, warehouse, date, lines, confirm, ...ut }) =>
      guard("write.warehouse.create_return_to_supplier", async () => {
        const conn = ctx.db(database);
        const { sumIncludesVat, ...utRest } = ut as Record<string, unknown>;
        const unf = await unfGoods(
          conn,
          "returnToSupplier",
          {
            organization,
            counterpartyRef,
            contractRef,
            warehouse,
            date,
            sumIncludesVat: typeof sumIncludesVat === "boolean" ? sumIncludesVat : undefined,
            lines,
            confirm,
          },
          utRest,
        );
        if (unf) return unf;
        const trade = await tradeSales(conn, "returnToSupplier", {
          ...ut,
          organization,
          counterpartyRef,
          contractRef,
          warehouse,
          date,
          lines,
          confirm,
        });
        if (trade) return trade;
        noTradeSales(ut);
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.returnToSupplier,
          "Документ «Возврат товаров поставщику»",
        );
        const org = await resolveOrg(conn, organization);
        const warehouseKey = await resolveWarehouse(conn, warehouse);
        const { settlement, lineAccountsFor } = await goodsAccounts(
          conn,
          org.key,
          lines,
          "purchase",
          undefined,
          warehouseKey,
        );
        const included = sumIncludesVat !== false;
        const rows = withVat(buildGoodsRows(lines, lineAccountsFor), included);
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          Организация_Key: org.key,
          Склад_Key: warehouseKey,
          Контрагент_Key: counterpartyRef,
          ДоговорКонтрагента_Key: contractRef,
          СчетУчетаРасчетовСКонтрагентом_Key: settlement,
          СуммаВключаетНДС: included,
          СуммаДокумента: documentTotal(rows, included),
          Товары: rows,
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  server.registerTool(
    "write.warehouse.create_transfer",
    {
      title: "Создать перемещение товаров",
      description:
        "Создаёт документ «Перемещение товаров» между складами. НЕПРОВЕДЁННЫЙ; провести — post_document " +
        "(проводки Дт 41(склад-получатель) Кт 41(склад-отправитель)). dry-run/confirm. В Управлении торговлей — " +
        "перемещение УТ: status «Принято» (по умолчанию) или «Отгружено», серия — seriesRef; post_document сверяет " +
        "движения по складу со строками.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        fromWarehouse: z.string().describe("Склад-отправитель: название, код или Ref_Key"),
        toWarehouse: z.string().describe("Склад-получатель: название, код или Ref_Key"),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        lines: whLines,
        status: z
          .enum(["Принято", "Отгружено"])
          .optional()
          .describe(
            "Управление торговлей: «Принято» (по умолчанию) — расход с отправителя и приход на получателя одним " +
              "документом; «Отгружено» — только расход, приход — позже",
          ),
        comment: tradeComment,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, organization, fromWarehouse, toWarehouse, date, lines, status, comment, confirm }) =>
      guard("write.warehouse.create_transfer", async () => {
        const conn = ctx.db(database);
        const unf = await unfStock(
          conn,
          "transfer",
          { organization, warehouse: fromWarehouse, toWarehouse, date, comment, lines },
          { status },
          confirm,
        );
        if (unf) return unf;
        const ka = await stockInAccountingBaseRefusal(conn, STOCK_SET.transfer);
        if (ka) return fail(ka);
        if (await tradeStockSet(conn, "transfer")) {
          const [from, to] = [
            await tradeWarehouse(conn, fromWarehouse, "Склад-отправитель"),
            await tradeWarehouse(conn, toWarehouse, "Склад-получатель"),
          ];
          return createTradeTransfer(conn, { organization, from, to, date, status, comment, lines }, confirm);
        }
        const set = await requireEntity(conn, WRITE_DOCUMENTS.transfer, "Документ «Перемещение товаров»");
        noSeries(lines);
        if (status)
          throw new InputError("status поддерживается только в Управлении торговлей. Ничего не записано.");
        const org = await resolveOrg(conn, organization);
        const [fromKey, toKey] = await Promise.all([
          resolveWarehouse(conn, fromWarehouse),
          resolveWarehouse(conn, toWarehouse),
        ]);
        const lineAcc = await transferAccounts(conn, set, org.key, toGoodsLines(lines), fromKey, toKey);
        const rows = lines.map((l, i) =>
          clean({
            LineNumber: i + 1,
            Номенклатура_Key: l.nomenclatureRef,
            Количество: l.quantity,
            Цена: l.price,
            ...lineAcc(l.nomenclatureRef),
          }),
        );
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          Организация_Key: org.key,
          СкладОтправитель_Key: fromKey,
          СкладПолучатель_Key: toKey,
          Комментарий: comment,
          Товары: rows,
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  server.registerTool(
    "write.warehouse.create_surplus",
    {
      title: "Создать оприходование товаров",
      description:
        "Создаёт документ «Оприходование товаров» (излишки). НЕПРОВЕДЁННЫЙ; провести — post_document " +
        "(проводки Дт 41 Кт 91.01). Можно указать документ-основание — инвентаризацию. dry-run/confirm. В " +
        "Управлении торговлей — «Оприходование излишков товаров»: обязательны priceKind, incomeItem и price в каждой " +
        "строке (уточните у пользователя; действующую цену покажет read.analytics.get_prices), основание — " +
        "пересчёт; post_document сверяет движения по складу.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        warehouse: z.string().optional().describe("Название, код или Ref_Key склада (если несколько)"),
        inventoryRef: z
          .string()
          .optional()
          .describe(
            "Ref_Key инвентаризации-основания (в Управлении торговлей — пересчёта товаров), необязательно",
          ),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        lines: whLines,
        priceKind: z
          .string()
          .optional()
          .describe(
            "Управление торговлей, обязательно: вид цены — название или Ref_Key. НЕ выбирайте сами — уточните у пользователя",
          ),
        department: tradeDepartment,
        incomeItem: z
          .string()
          .optional()
          .describe(
            "Управление торговлей, обязательно: статья доходов — название, код или Ref_Key. НЕ выбирайте сами — уточните у пользователя",
          ),
        comment: tradeComment,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      warehouse,
      inventoryRef,
      date,
      lines,
      priceKind,
      incomeItem,
      department,
      comment,
      confirm,
    }) =>
      guard("write.warehouse.create_surplus", async () => {
        const conn = ctx.db(database);
        const unf = await unfStock(
          conn,
          "surplus",
          { organization, warehouse, inventoryRef, date, comment, lines },
          { priceKind, incomeItem, department },
          confirm,
        );
        if (unf) return unf;
        const ka = await stockInAccountingBaseRefusal(conn, STOCK_SET.surplus);
        if (ka) return fail(ka);
        if (await tradeStockSet(conn, "surplus")) {
          if (!priceKind || !incomeItem)
            throw new InputError(
              "Управление торговлей: для оприходования излишков нужны вид цены (priceKind) и статья доходов " +
                "(incomeItem) — уточните у пользователя. Ничего не записано.",
            );
          const wh = await tradeWarehouse(conn, warehouse);
          return createTradeSurplus(
            conn,
            {
              organization,
              department,
              warehouse: wh,
              priceKind,
              incomeItem,
              inventoryRef,
              date,
              comment,
              lines,
            },
            confirm,
          );
        }
        const set = await requireEntity(conn, WRITE_DOCUMENTS.surplus, "Документ «Оприходование товаров»");
        noSeries(lines);
        const org = await resolveOrg(conn, organization);
        const warehouseKey = await resolveWarehouse(conn, warehouse);
        const lineAcc = await goodsOnlyAccounts(conn, org.key, toGoodsLines(lines), warehouseKey);
        const rows = lines.map((l, i) =>
          clean({
            LineNumber: i + 1,
            Номенклатура_Key: l.nomenclatureRef,
            Количество: l.quantity,
            Цена: l.price,
            Сумма: Math.round(l.quantity * l.price * 100) / 100,
            ...lineAcc(l.nomenclatureRef),
          }),
        );
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          Организация_Key: org.key,
          Склад_Key: warehouseKey,
          ИнвентаризацияТоваровНаСкладе_Key: inventoryRef,
          СуммаДокумента: rowsTotal(rows),
          Комментарий: comment,
          Товары: rows,
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  server.registerTool(
    "write.warehouse.create_writeoff",
    {
      title: "Создать списание товаров",
      description:
        "Создаёт документ «Списание товаров» (недостача/порча). НЕПРОВЕДЁННЫЙ; провести — post_document " +
        "(проводки Дт 94 Кт 41). Можно указать документ-основание — инвентаризацию. dry-run/confirm. В " +
        "Управлении торговлей — «Списание недостач товаров»: обязательна expenseItem (уточните у пользователя), " +
        "основание — пересчёт; post_document сверяет движения по складу.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        warehouse: z.string().optional().describe("Название, код или Ref_Key склада (если несколько)"),
        inventoryRef: z
          .string()
          .optional()
          .describe(
            "Ref_Key инвентаризации-основания (в Управлении торговлей — пересчёта товаров), необязательно",
          ),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        lines: whLines,
        department: tradeDepartment,
        expenseItem: z
          .string()
          .optional()
          .describe(
            "Управление торговлей, обязательно: статья расходов — название, код или Ref_Key. НЕ выбирайте сами — уточните у пользователя",
          ),
        comment: tradeComment,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      warehouse,
      inventoryRef,
      date,
      lines,
      expenseItem,
      department,
      comment,
      confirm,
    }) =>
      guard("write.warehouse.create_writeoff", async () => {
        const conn = ctx.db(database);
        const unf = await unfStock(
          conn,
          "writeoff",
          { organization, warehouse, inventoryRef, date, comment, lines },
          { expenseItem, department },
          confirm,
        );
        if (unf) return unf;
        const ka = await stockInAccountingBaseRefusal(conn, STOCK_SET.writeoff);
        if (ka) return fail(ka);
        if (await tradeStockSet(conn, "writeoff")) {
          if (!expenseItem)
            throw new InputError(
              "Управление торговлей: для списания недостач нужна статья расходов (expenseItem) — уточните у " +
                "пользователя. Ничего не записано.",
            );
          const wh = await tradeWarehouse(conn, warehouse);
          return createTradeWriteoff(
            conn,
            { organization, department, warehouse: wh, expenseItem, inventoryRef, date, comment, lines },
            confirm,
          );
        }
        const set = await requireEntity(conn, WRITE_DOCUMENTS.writeoff, "Документ «Списание товаров»");
        noSeries(lines);
        const org = await resolveOrg(conn, organization);
        const warehouseKey = await resolveWarehouse(conn, warehouse);
        const lineAcc = await goodsOnlyAccounts(conn, org.key, toGoodsLines(lines), warehouseKey);
        const rows = lines.map((l, i) =>
          clean({
            LineNumber: i + 1,
            Номенклатура_Key: l.nomenclatureRef,
            Количество: l.quantity,
            Цена: l.price,
            Сумма: Math.round(l.quantity * l.price * 100) / 100,
            ...lineAcc(l.nomenclatureRef),
          }),
        );
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          Организация_Key: org.key,
          Склад_Key: warehouseKey,
          ИнвентаризацияТоваровНаСкладе_Key: inventoryRef,
          СуммаДокумента: rowsTotal(rows),
          Комментарий: comment,
          Товары: rows,
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  server.registerTool(
    "write.warehouse.create_inventory",
    {
      title: "Создать инвентаризацию товаров",
      description:
        "Создаёт документ «Инвентаризация товаров на складе» (сверка факт/учёт). Документ НЕ проводится " +
        "(движений не делает) — служит основанием для оприходования/списания. dry-run/confirm. " +
        "Для каждой позиции: фактическое и учётное количество. В Управлении торговлей — «Пересчёт товаров» " +
        "(статус «Выполнено», без организации); его проведение движений по складу не делает." +
        " " +
        "Расхождения после пересчёта оформляются отдельно: излишки — create_surplus, недостачи — create_writeoff.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        warehouse: z.string().optional().describe("Название, код или Ref_Key склада (если несколько)"),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        lines: z
          .array(
            z.object({
              nomenclatureRef: z.string().describe("Ref_Key номенклатуры"),
              characteristicRef: characteristicRefField,
              factQuantity: z.number().nonnegative().describe("Фактическое количество"),
              accountingQuantity: z.number().nonnegative().describe("Количество по учёту"),
              price: z.number().nonnegative().default(0).describe("Цена (для оценки)"),
            }),
          )
          .min(1)
          .describe("Позиции инвентаризации"),
        comment: tradeComment,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, organization, warehouse, date, lines, comment, confirm }) =>
      guard("write.warehouse.create_inventory", async () => {
        const conn = ctx.db(database);
        const unf = await unfStock(
          conn,
          "inventory",
          {
            organization,
            warehouse,
            date,
            comment,
            lines: lines.map((l) => ({
              nomenclatureRef: l.nomenclatureRef,
              characteristicRef: l.characteristicRef,
              quantity: l.factQuantity,
              accountingQuantity: l.accountingQuantity,
              price: l.price,
            })),
          },
          {},
          confirm,
        );
        if (unf) return unf;
        const ka = await stockInAccountingBaseRefusal(conn, STOCK_SET.inventory);
        if (ka) return fail(ka);
        // В УТ — пересчёт товаров: у него нет организации, учёт и факт — в строке.
        if (await tradeStockSet(conn, "inventory"))
          return createTradeInventory(
            conn,
            { organization, warehouse: await tradeWarehouse(conn, warehouse), date, comment, lines },
            confirm,
          );
        refuseBpCharacteristics(lines);
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.inventory,
          "Документ «Инвентаризация товаров на складе»",
        );
        const org = await resolveOrg(conn, organization);
        const warehouseKey = await resolveWarehouse(conn, warehouse);
        const lineAcc = await goodsOnlyAccounts(
          conn,
          org.key,
          lines.map((l) => ({
            nomenclatureRef: l.nomenclatureRef,
            quantity: l.factQuantity,
            price: l.price,
            vatRate: "БезНДС",
          })),
          warehouseKey,
        );
        const rows = lines.map((l, i) =>
          clean({
            LineNumber: i + 1,
            Номенклатура_Key: l.nomenclatureRef,
            Количество: l.factQuantity,
            КоличествоУчет: l.accountingQuantity,
            Цена: l.price,
            Сумма: Math.round(l.factQuantity * l.price * 100) / 100,
            СуммаУчет: Math.round(l.accountingQuantity * l.price * 100) / 100,
            ...lineAcc(l.nomenclatureRef),
          }),
        );
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          Организация_Key: org.key,
          Склад_Key: warehouseKey,
          Комментарий: comment,
          Товары: rows,
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  const lineObject = saleLine;

  server.registerTool(
    "write.document.add_document_line",
    {
      title: "Добавить строку в документ",
      description:
        "Добавляет одну позицию в табличную часть «Товары» существующего НЕПРОВЕДЁННОГО документа " +
        "(счёт/поступление/реализация), сохраняя прежние строки со всеми их реквизитами " +
        "(содержание, счета учёта, номенклатурная группа). dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        entitySet: z.string().describe("Имя документа, напр. Document_РеализацияТоваровУслуг"),
        ref: z.string().describe("Ref_Key документа (GUID)"),
        line: lineObject.describe("Добавляемая позиция"),
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, entitySet, ref, line, confirm }) =>
      guard("write.document.add_document_line", async () => {
        const conn = ctx.db(database);
        await requirePublished(conn, entitySet);
        const ka = await stockInAccountingBaseRefusal(conn, entitySet);
        if (ka) return fail(ka);
        const unfEdit = await unfEditTarget(conn, entitySet);
        if (unfEdit) return addUnfLine(conn, entitySet, unfEdit, ref, line, confirm);
        const trade = await tradeEditKind(conn, entitySet);
        if (trade) return addTradeLine(conn, entitySet, trade, ref, line, confirm);
        const salesKind = await tradeSalesEditKind(conn, entitySet);
        if (salesKind)
          return editTradeSalesLines(conn, entitySet, salesKind, ref, { op: "add", line }, async (f, c) =>
            rowsCheck(
              conn,
              entitySet,
              ref,
              f["Товары"] as Array<Record<string, unknown>>,
              await patchLinesOrPreview(conn, entitySet, ref, f, confirm, { section: "Товары", ...c }),
            ),
          );
        refuseBpCharacteristics([line]);
        const info = await getDocInfo(conn, entitySet, ref.replace(/[{}']/g, ""));
        const refusal = purchaseEditRefusal(entitySet, info, [line]);
        if (refusal) return fail(refusal);
        if (info.posted) return fail("Документ проведён. Сначала отмените проведение, затем меняйте строки.");
        const built = await buildSectionRows(
          conn,
          entitySet,
          info.orgKey,
          [...info.lines, line],
          info.section,
          info.warehouseKey,
          info.receiverKey,
          info.invoiceKey,
          info.lines,
          info.sumIncludesVat,
        );
        if (!built)
          return fail(
            "Поддерживаются: счёт, поступление/реализация, акт услуг, возвраты, перемещение, оприходование, списание.",
          );
        return patchLinesOrPreview(
          conn,
          entitySet,
          ref,
          // Остальные ТЧ (в том числе агентские услуги) остаются как есть, но в сумму документа входят.
          { [info.section]: built.rows, СуммаДокумента: round2(built.total + info.otherTotal) },
          confirm,
          { section: info.section, before: info.lines.length, expected: info.lines.length + 1 },
        );
      }),
  );

  server.registerTool(
    "write.document.copy_document",
    {
      title: "Скопировать документ",
      description:
        "Создаёт новый документ по образцу существующего: читает его целиком и записывает копию " +
        "со ВСЕМИ реквизитами — содержание строк, счета учёта, банковский счёт, ответственный, " +
        "адрес доставки, доп. условия. Это главный способ выставить ежемесячно повторяющийся " +
        "документ: инструменты create_* собирают документ из полей схемы и всё остальное теряют. " +
        "Копия создаётся НЕПРОВЕДЁННОЙ, с новым номером (1С нумерует сама) и датой (по умолчанию — момент предпросмотра). " +
        "Правки: date — дата; fields — реквизиты шапки техническими именами (как в update_entity); " +
        "lines — правки строк по номеру (напр. количество и содержание). Сумма документа " +
        "пересчитывается по строкам, если не задана явно в fields. Счета расчётов — как в исходном документе; если в fields сменён договор — по настройке нового договора. Posted, DeletionMark, Ref_Key и DataVersion в fields не задаются: копия всегда непроведённая, со своей ссылкой. По умолчанию dry-run; запись — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        entitySet: z.string().describe("Имя документа, напр. Document_СчетНаОплатуПокупателю"),
        ref: z.string().describe("Ref_Key документа-образца (GUID)"),
        date: z.string().optional().describe("Дата копии YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        fields: z
          .record(z.string(), z.union([z.string(), z.number(), z.boolean(), z.null()]))
          .optional()
          .describe(
            'Реквизиты шапки, которые надо изменить: { техническоеИмя: значение }, напр. {"Комментарий":"..."}',
          ),
        lines: z
          .array(
            z.object({
              lineNumber: z.number().int().positive().describe("Номер строки (с 1)"),
              fields: z
                .record(z.string(), z.union([z.string(), z.number(), z.boolean(), z.null()]))
                .describe(
                  'Поля строки: { техническоеИмя: значение }, напр. {"Количество":4.3,"Сумма":10750,"Содержание":"..."}',
                ),
            }),
          )
          .optional()
          .describe("Правки строк табличной части по номеру (остальные строки копируются как есть)"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, entitySet, ref, date, fields, lines, confirm }) =>
      guard("write.document.copy_document", async () => {
        const conn = ctx.db(database);
        // Копия создаётся непроведённой и со ссылкой из журнала предпросмотра: служебные поля из fields перекрыли бы и то,
        // и другое (поля шапки применяются последними).
        const service =
          serviceFieldRefusal(fields ?? {}) ??
          (lines ?? []).map((l) => serviceFieldRefusal(l.fields)).find((m) => m !== undefined);
        if (service) return fail(service);
        // Только документы: копия справочника обошла бы проверки дубля ИНН и родителя.
        if (!entitySet.startsWith("Document_"))
          return fail("copy_document копирует только документы (Document_…). Ничего не записано.");
        await requirePublished(conn, entitySet);
        const ka = await stockInAccountingBaseRefusal(conn, entitySet);
        if (ka) return fail(ka);
        const unfEdit = await unfEditTarget(conn, entitySet);
        if (unfEdit) return copyUnfDocument(conn, entitySet, unfEdit, ref, { date, fields, lines }, confirm);
        const trade = await tradeEditKind(conn, entitySet);
        if (trade) return copyTradeDocument(conn, entitySet, trade, ref, { date, fields, lines }, confirm);
        const moneyKind = await tradeMoneyEditKind(conn, entitySet);
        if (moneyKind)
          return copyTradeMoney(
            conn,
            entitySet,
            moneyKind,
            ref,
            { date, fields, lines },
            confirm,
            stripForCopy,
          );
        const salesKind = await tradeSalesEditKind(conn, entitySet);
        if (salesKind)
          return copyTradeSales(
            conn,
            entitySet,
            salesKind,
            ref,
            { date, fields, lines },
            confirm,
            stripForCopy,
          );
        const guid = ref.replace(/[{}']/g, "");
        const source = await conn.client.getEntity(`${entitySet}(guid'${guid}')${buildQuery({})}`);
        const payload = stripForCopy(source);
        payload["Date"] = await docDate(conn, date);
        payload["Posted"] = false;

        if (lines?.length) {
          const section = pickSection(
            {
              goods: payload["Товары"] as unknown[] | undefined,
              services: payload["Услуги"] as unknown[] | undefined,
            },
            {
              servicesAct: (WRITE_DOCUMENTS.servicesAct as readonly string[]).includes(entitySet),
              operationKind: payload["ВидОперации"],
            },
          );
          const rows = sectionRows(payload, section);
          if (rows.length === 0) return fail(`В документе нет строк табличной части «${section}».`);
          // Сменили сумму или ставку, а налог не задали — прежний относился к другой сумме.
          const stale = new Set(
            lines
              .filter((l) => ("Сумма" in l.fields || "СтавкаНДС" in l.fields) && !("СуммаНДС" in l.fields))
              .map((l) => l.lineNumber),
          );
          const included = includesVat(payload);
          const patched = withVat(
            applyLineOverrides(rows, lines).map((r, i) => (stale.has(i + 1) ? { ...r, СуммаНДС: 0 } : r)),
            included,
          );
          payload[section] = patched;
          const total = totalFromRows(patched) === undefined ? undefined : documentTotal(patched, included);
          // Остальные ТЧ (в том числе агентские услуги) копируются как есть, но в сумму документа входят.
          if (total !== undefined)
            payload["СуммаДокумента"] = round2(total + untouchedTotal(payload, section));
        }
        // Реквизиты шапки применяем последними — явное указание важнее пересчёта.
        Object.assign(payload, fields ?? {});
        const refusedKind = await writeoffKindRefusal(conn, entitySet, payload);
        if (refusedKind) return fail(refusedKind);
        // Копия сохраняет счета расчётов исходного документа (бухгалтер мог поставить их вручную).
        // Настройку договора применяем, только если в fields сменили договор и счета не заданы явно.
        const has = (k: string) => !!fields && Object.hasOwn(fields, k);
        const contractChanged =
          has("ДоговорКонтрагента_Key") &&
          fields?.["ДоговорКонтрагента_Key"] !== source["ДоговорКонтрагента_Key"];
        const keepSettlement = !contractChanged || has(SETTLE_FIELD) || has(ADVANCE_FIELD);
        return createOrPreview(
          conn,
          entitySet,
          payload,
          confirm,
          keepSettlement && Object.hasOwn(payload, SETTLE_FIELD)
            ? [
                "Счета расчётов — как в исходном документе: при копировании настройка договора не применяется.",
              ]
            : undefined,
          {
            keepSettlement,
            // Копия прочей операции сохраняет корреспондирующий счёт исходника (заданный corrAccount): ложного «пуст
            // счёт расчётов» с советом, который перезаписал бы этот счёт, быть не должно (ревью 1.0).
            corrAccountGiven:
              keepSettlement &&
              Object.hasOwn(OTHER_OPERATIONS, String(payload["ВидОперации"] ?? "")) &&
              typeof payload[SETTLE_FIELD] === "string" &&
              !/^0{8}-/.test(String(payload[SETTLE_FIELD])),
          },
        );
      }),
  );

  server.registerTool(
    "write.document.remove_document_line",
    {
      title: "Удалить строку документа",
      description:
        "Удаляет строку (по номеру LineNumber, начиная с 1) из табличной части «Товары» существующего " +
        "НЕПРОВЕДЁННОГО документа. Нельзя удалить последнюю строку. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        entitySet: z.string().describe("Имя документа, напр. Document_РеализацияТоваровУслуг"),
        ref: z.string().describe("Ref_Key документа (GUID)"),
        lineNumber: z.number().int().positive().describe("Номер строки (с 1)"),
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, entitySet, ref, lineNumber, confirm }) =>
      guard("write.document.remove_document_line", async () => {
        const conn = ctx.db(database);
        await requirePublished(conn, entitySet);
        const ka = await stockInAccountingBaseRefusal(conn, entitySet);
        if (ka) return fail(ka);
        const unfEdit = await unfEditTarget(conn, entitySet);
        if (unfEdit) return removeUnfLine(conn, entitySet, unfEdit, ref, lineNumber, confirm);
        const trade = await tradeEditKind(conn, entitySet);
        if (trade) return removeTradeLine(conn, entitySet, trade, ref, lineNumber, confirm);
        const salesKind = await tradeSalesEditKind(conn, entitySet);
        if (salesKind)
          return editTradeSalesLines(
            conn,
            entitySet,
            salesKind,
            ref,
            { op: "remove", lineNumber },
            async (f, c) =>
              rowsCheck(
                conn,
                entitySet,
                ref,
                f["Товары"] as Array<Record<string, unknown>>,
                await patchLinesOrPreview(conn, entitySet, ref, f, confirm, { section: "Товары", ...c }),
              ),
          );
        const info = await getDocInfo(conn, entitySet, ref.replace(/[{}']/g, ""));
        const refusal = purchaseEditRefusal(entitySet, info, []);
        if (refusal) return fail(refusal);
        if (info.posted) return fail("Документ проведён. Сначала отмените проведение, затем меняйте строки.");
        if (lineNumber > info.lines.length) return fail(`В документе всего ${info.lines.length} строк(и).`);
        const kept = info.lines.filter((_, i) => i + 1 !== lineNumber);
        if (kept.length === 0)
          return fail("Нельзя удалить последнюю строку — в документе должна остаться хотя бы одна позиция.");
        const built = await buildSectionRows(
          conn,
          entitySet,
          info.orgKey,
          kept,
          info.section,
          info.warehouseKey,
          info.receiverKey,
          info.invoiceKey,
          info.lines,
          info.sumIncludesVat,
        );
        if (!built)
          return fail(
            "Поддерживаются: счёт, поступление/реализация, акт услуг, возвраты, перемещение, оприходование, списание.",
          );
        return patchLinesOrPreview(
          conn,
          entitySet,
          ref,
          // Остальные ТЧ (в том числе агентские услуги) остаются как есть, но в сумму документа входят.
          { [info.section]: built.rows, СуммаДокумента: round2(built.total + info.otherTotal) },
          confirm,
          { section: info.section, before: info.lines.length, expected: kept.length },
        );
      }),
  );

  server.registerTool(
    "write.sales.create_act",
    {
      title: "Создать акт (реализация услуг)",
      description:
        "Создаёт «Реализация (акт, накладная)» с табличной частью УСЛУГИ (без склада/остатков). " +
        "Документ НЕПРОВЕДЁННЫЙ; проводки при проведении Дт 62 Кт 90.01 (без 41; счёт расчётов — по настройке договора, источник виден в предпросмотре). " +
        "ВАЖНО для услуг: задавайте content в строке — это «Содержание», текст, который печатается " +
        "в акте и УПД (номер приложения, номер договора, период оказания). 1С его не заполнит. " +
        "Счета доходов/расходов при необходимости задаются явно (напр. 90.01.2 / 90.02.2). " +
        "dry-run/confirm. Контрагент — покупатель; позиции — услуги-номенклатура." +
        " " +
        "Услуги комитентов (агентская схема) в Бухгалтерии — строки с principalRef и principalContractRef, их можно смешивать со своими; что продано без отчёта комитенту — read.analytics.get_commission_pending. " +
        "Товары со склада — create_shipment; акт производственных услуг Бухгалтерии с номенклатурной группой — create_services_act; только счёт на оплату — create_invoice. В Управлении торговлей услуги оформляются этим инструментом (реализацией).",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        counterpartyRef: z.string().describe("Ref_Key покупателя"),
        contractRef: z.string().optional().describe("Ref_Key договора — из read.counterparty.list_contracts"),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        operationKind: z
          .string()
          .trim()
          .min(1)
          .max(100)
          .optional()
          .describe(
            "Вид операции (ВидОперации). Обычно НЕ задавайте: по умолчанию «Услуги» или значение из настройки базы " +
              "(ODATA_ACCOUNTING_CONFIG, operationKinds.salesAct). Нужен, только если в конфигурации другое значение — не угадывайте.",
          ),
        sumIncludesVat: z.boolean().default(true).describe("Сумма включает НДС"),
        incomeAccount: incomeAccountField.describe(
          "Счёт доходов для ВСЕХ строк (напр. «90.01.2»); счёт в строке важнее",
        ),
        expenseAccount: expenseAccountField.describe(
          "Счёт расходов для ВСЕХ строк (напр. «90.02.2»); счёт в строке важнее",
        ),
        orgBankAccount: orgBankAccountField,
        invoiceRef: invoiceRefField,
        orderRef: orderRefField,
        dealRef: shipmentDealField,
        lines: z
          .array(
            lineObject.extend({
              principalRef: z
                .string()
                .trim()
                .regex(GUID_RE, "Ref_Key (GUID)")
                .optional()
                .describe(
                  "Бухгалтерия: Ref_Key контрагента-комитента — услуга продаётся от его имени (таблица «Агентские услуги»)",
                ),
              principalContractRef: z
                .string()
                .trim()
                .regex(GUID_RE, "Ref_Key (GUID)")
                .optional()
                .describe(
                  "Бухгалтерия: Ref_Key договора с комитентом (вид «С комитентом»); обязателен с principalRef",
                ),
            }),
          )
          .min(1)
          .describe("Позиции-услуги"),
        ...tradeSalesFields,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      counterpartyRef,
      contractRef,
      date,
      operationKind,
      sumIncludesVat,
      incomeAccount,
      expenseAccount,
      orgBankAccount,
      invoiceRef,
      orderRef,
      lines,
      confirm,
      ...ut
    }) =>
      guard("write.sales.create_act", async () => {
        const conn = ctx.db(database);
        if (invoiceRef && (await tradeSalesSet(conn, "shipment"))) return fail(TRADE_INVOICE_REF);
        // В УТ услуги продаются реализацией: акт выполненных работ эта конфигурация через OData не проводит.
        if (
          lines.some((l) => l.principalRef ?? l.principalContractRef) &&
          (await tradeSalesSet(conn, "shipment"))
        )
          return fail(
            "principalRef в строке — только для Бухгалтерии. В Управлении торговлей, КА и ERP принципал указан в карточке услуги: заведите её write.catalog.create_nomenclature с principalRef. Ничего не записано.",
          );
        const trade = await tradeSales(
          conn,
          "shipment",
          {
            ...ut,
            orderRef,
            organization,
            counterpartyRef,
            contractRef,
            date,
            sumIncludesVat,
            lines,
            confirm,
          },
          { services: true },
        );
        if (trade) return trade;
        noTradeSales(ut);
        if (orderRef) return fail(BP_ORDER_REF);
        const set = await requireEntity(conn, WRITE_DOCUMENTS.sales, "Документ «Реализация товаров и услуг»");
        const org = await resolveOrg(conn, organization);
        const bank = await resolveOrgBankAccount(conn, org.key, orgBankAccount);
        const own = lines.filter((l) => !l.principalRef);
        // С другим видом операции отчёт комитенту эту продажу не увидит.
        if (own.length < lines.length && operationKind && operationKind !== "ПродажаКомиссия")
          return fail(
            "Акт с услугами комитентов — всегда с видом операции «ПродажаКомиссия»: уберите operationKind. Ничего не записано.",
          );
        const agent = withVat(
          await agentServiceRows(
            conn,
            set,
            org.key,
            lines.filter((l) => l.principalRef),
            lines.some((l) => !l.principalRef && l.principalContractRef),
          ),
          sumIncludesVat,
        );
        const { settlement, lineAccountsFor } = await goodsAccounts(
          conn,
          org.key,
          own.length ? own : lines,
          "service",
          {
            income: incomeAccount,
            expense: expenseAccount,
          },
        );
        const rows = own.length ? withVat(buildGoodsRows(own, lineAccountsFor), sumIncludesVat) : [];
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          ВидОперации: agent.length
            ? "ПродажаКомиссия"
            : configuredOperationKind(conn.cfg, "salesAct", operationKind),
          Организация_Key: org.key,
          Контрагент_Key: counterpartyRef,
          ДоговорКонтрагента_Key: contractRef,
          СчетУчетаРасчетовСКонтрагентом_Key: settlement,
          БанковскийСчетОрганизации_Key: bank,
          СуммаВключаетНДС: sumIncludesVat,
          СуммаДокумента: documentTotal([...rows, ...agent], sumIncludesVat),
          ...(rows.length ? { Услуги: rows } : {}),
          ...(agent.length ? { [AGENT_SECTION]: agent } : {}),
        });
        const invoiceKey = await invoiceLinkOf(conn, set, invoiceRef, org.key, counterpartyRef);
        return createOrPreview(conn, set, withInvoiceLink(payload, invoiceKey), confirm);
      }),
  );

  server.registerTool(
    "write.sales.create_services_act",
    {
      title: "Создать акт об оказании услуг",
      description:
        "Создаёт «Акт об оказании производственных услуг» (услуги с учётом доходов/расходов по " +
        "номенклатурной группе). Отличается от create_act тем, что требует номенклатурную группу " +
        "(субконто счёта 90.01) — она НЕ угадывается. Проводки Дт 62 Кт 90.01, НДС 90.03 (счёт расчётов — по настройке договора, источник виден в предпросмотре). " +
        "НЕПРОВЕДЁННЫЙ; провести — post_document. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        counterpartyRef: z.string().describe("Ref_Key покупателя"),
        contractRef: z.string().optional().describe("Ref_Key договора — из read.counterparty.list_contracts"),
        nomenclatureGroupRef: z
          .string()
          .describe(
            "Ref_Key номенклатурной группы (ОБЯЗАТЕЛЬНО, субконто счёта доходов 90.01 — не угадывается)",
          ),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        sumIncludesVat: z.boolean().default(true).describe("Сумма включает НДС"),
        incomeAccount: incomeAccountField.describe(
          "Счёт доходов для ВСЕХ строк (напр. «90.01.2»); счёт в строке важнее",
        ),
        expenseAccount: expenseAccountField.describe(
          "Счёт расходов для ВСЕХ строк (напр. «90.02.2»); счёт в строке важнее",
        ),
        lines: z.array(lineObject).min(1).describe("Позиции-услуги"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({
      database,
      organization,
      counterpartyRef,
      contractRef,
      nomenclatureGroupRef,
      date,
      sumIncludesVat,
      incomeAccount,
      expenseAccount,
      lines,
      confirm,
    }) =>
      guard("write.sales.create_services_act", async () => {
        const conn = ctx.db(database);
        if (await tradeSalesSet(conn, "shipment")) return fail(SERVICES_ACT_IN_TRADE);
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.servicesAct,
          "Документ «Акт об оказании производственных услуг»",
        );
        const org = await resolveOrg(conn, organization);
        const { settlement, lineAccountsFor } = await goodsAccounts(conn, org.key, lines, "service", {
          income: incomeAccount,
          expense: expenseAccount,
        });
        const grpSet = resolveEntity(CATALOGS.nomenclatureGroups, await conn.available());
        const grpSubconto = grpSet
          ? { Субконто: nomenclatureGroupRef, Субконто_Type: `StandardODATA.${grpSet}` }
          : {};
        const rows = withVat(
          lines.map((l, i) =>
            clean({
              LineNumber: i + 1,
              Номенклатура_Key: l.nomenclatureRef,
              Содержание: l.content,
              Количество: l.quantity,
              Цена: l.price,
              Сумма: lineSum(l),
              СтавкаНДС: l.vatRate,
              НоменклатурнаяГруппа_Key: nomenclatureGroupRef,
              ...grpSubconto,
              ...lineAccountsFor(l),
            }),
          ),
          sumIncludesVat,
        );
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          Организация_Key: org.key,
          Контрагент_Key: counterpartyRef,
          ДоговорКонтрагента_Key: contractRef,
          НоменклатурнаяГруппа_Key: nomenclatureGroupRef,
          СчетУчетаРасчетовСКонтрагентом_Key: settlement,
          СуммаВключаетНДС: sumIncludesVat,
          СуммаДокумента: documentTotal(rows, sumIncludesVat),
          Услуги: rows,
        });
        return createOrPreview(conn, set, payload, confirm);
      }),
  );

  /** Поля денежных документов Управления торговлей; в Бухгалтерии — отказ, а не молчаливый пропуск. */
  const tradeMoneyFields = {
    cash: z
      .string()
      .optional()
      .describe("Управление торговлей: касса — название, код или Ref_Key (одна у организации — сама)"),
    cashflowItem: z
      .string()
      .optional()
      .describe(
        "Управление торговлей: статья движения денежных средств — название, код или Ref_Key (НЕ угадывайте)",
      ),
    incomeItem: z
      .string()
      .optional()
      .describe(
        "Управление торговлей, прочее поступление: статья доходов или активов/пассивов (НЕ угадывайте)",
      ),
    expenseItem: z
      .string()
      .optional()
      .describe("Управление торговлей, прочая выдача: статья расходов или активов/пассивов (НЕ угадывайте)"),
    department: z
      .string()
      .optional()
      .describe("Управление торговлей: подразделение — название, код или Ref_Key"),
    person: z
      .string()
      .optional()
      .describe(
        "Подотчётное физическое лицо — ФИО или Ref_Key (справочник «Физические лица»). Управление торговлей: выдача " +
          "подотчётнику. Бухгалтерия: ВыдачаПодотчетномуЛицу (РКО), ВозвратОтПодотчетногоЛица (ПКО, поступление на счёт), " +
          "ПеречислениеПодотчетномуЛицу (списание с расчётного счёта) — вместо counterpartyRef и contractRef",
      ),
    fromCash: z
      .string()
      .optional()
      .describe("Управление торговлей: касса-отправитель (из другой кассы, из кассы на счёт)"),
    toBankAccount: z
      .string()
      .optional()
      .describe("Управление торговлей, инкассация: счёт организации, куда сдаются деньги"),
    fromBankAccount: z
      .string()
      .optional()
      .describe("Управление торговлей: счёт-отправитель организации (с другого счёта)"),
    partyText: z
      .string()
      .optional()
      .describe(
        "Управление торговлей: «Принято от» / «Выдать» в ордере (по умолчанию — контрагент или лицо)",
      ),
    budget: z
      .object({
        kbk: z.string().describe("КБК"),
        oktmo: z.string().describe("ОКТМО"),
        payerStatus: z.string().describe("Статус составителя (01, 02, …)"),
        kind: z.string().optional().describe("Вид перечисления (по умолчанию НалоговыйПлатеж)"),
        basis: z.string().optional(),
        period: z.string().optional(),
        number: z.string().optional(),
        date: z.string().optional(),
      })
      .optional()
      .describe("Управление торговлей, перечисление в бюджет: реквизиты платежа"),
  };
  type TradeMoneyArgs = { [K in keyof typeof tradeMoneyFields]?: unknown };
  const noTradeMoney = (a: TradeMoneyArgs) => {
    // person в Бухгалтерии — подотчётное лицо (src/odata/accountable.ts), его проверяет accountableFields.
    const used = (Object.keys(tradeMoneyFields) as Array<keyof typeof tradeMoneyFields>).filter(
      (k) => k !== "person" && a[k] !== undefined,
    );
    if (used.length)
      throw new InputError(
        `Параметры ${used.join(", ")} — только для Управления торговлей. Ничего не записано.`,
      );
  };
  /** Денежный документ УТ: сборщик trade-money; undefined — Бухгалтерия, как раньше. */
  const tradeMoney = async (
    conn: Connection,
    kind: MoneyKind,
    a: Record<string, unknown> & { operationKind?: string; amount: number; confirm: boolean },
  ) => {
    if (!(await tradeMoneySet(conn, kind))) return undefined;
    const bpOnly = ["corrAccount", "otherItemRef", "targetBankAccount", "commission"].filter(
      (k) => a[k] !== undefined,
    );
    if (bpOnly.length)
      throw new InputError(
        `Параметры ${bpOnly.join(", ")} — только для Бухгалтерии` +
          (bpOnly.some((k) => k === "corrAccount" || k === "otherItemRef")
            ? ": в Управлении торговлей статья задаётся incomeItem или expenseItem. Ничего не записано."
            : ". Ничего не записано."),
      );
    if (!a.operationKind)
      throw new InputError(
        `Управление торговлей: укажите operationKind — хозяйственную операцию: ${Object.keys(MONEY_OPS[kind]).join(", ")}. Ничего не записано.`,
      );
    const s = (k: string) => (typeof a[k] === "string" ? (a[k] as string) : undefined);
    const input: MoneyInput = {
      organization: s("organization"),
      operationKind: a.operationKind,
      amount: a.amount,
      cash: s("cash") ?? s("cashRef"),
      orgBankAccount: s("orgBankAccount"),
      counterpartyRef: s("counterpartyRef"),
      contractRef: s("contractRef"),
      cashflowItem: s("cashflowItem") ?? s("cashflowItemRef"),
      incomeItem: s("incomeItem"),
      expenseItem: s("expenseItem"),
      department: s("department"),
      person: s("person"),
      fromCash: s("fromCash"),
      toBankAccount: s("toBankAccount"),
      fromBankAccount: s("fromBankAccount"),
      partyText: s("partyText"),
      basis: s("basis"),
      purpose: s("purposeText") ?? s("purpose"),
      budget: a["budget"] as MoneyInput["budget"],
      payForm: s("payForm") as MoneyInput["payForm"],
      status: s("status") as MoneyInput["status"],
      paymentDate: s("paymentDate"),
      date: s("date"),
      comment: s("comment"),
      settlementLines: a["settlementLines"] as MoneyInput["settlementLines"],
    };
    return createTradeMoney(conn, kind, input, a.confirm);
  };

  server.registerTool(
    "write.money.create_payment",
    {
      title: "Создать оплату от покупателя",
      description:
        "Создаёт «Поступление на расчётный счёт» (оплата от покупателя) на сумму, по контрагенту и договору. " +
        "Документ НЕПРОВЕДЁННЫЙ; при проведении проводка Дт 51 Кт 62 (счёт расчётов — по настройке договора, источник виден в предпросмотре). " +
        "Сумма взаиморасчётов для рублёвого договора заполняется сама; для договора в валюте или у.е. " +
        "курс укажите в 1С, иначе 1С проведёт оплату без проводок. " +
        "Бухгалтерия, operationKind=«ПрочееПоступление» — прочее поступление без договора: корреспондирующий счёт " +
        "corrAccount (напр. «91.01») обязателен, субконто — otherItemRef, counterpartyRef, contractRef, cashflowItemRef. " +
        "Бухгалтерия, эквайринг — operationKind=«ПоступленияОтПродажПоПлатежнымКартамИБанковскимКредитам»: банк-эквайрер (counterpartyRef), договор с ним (contractRef), amount — поступило на счёт, commission — комиссия банка (с corrAccount «91.02» и otherItemRef); проводки Дт 51 Кт 57.03 и Дт 91.02 Кт 57.03. " +
        "Банковский счёт организации берётся по названию или первый. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        counterpartyRef: z.string().optional().describe("Ref_Key покупателя (в Бухгалтерии обязателен)"),
        contractRef: z
          .string()
          .optional()
          .describe("Ref_Key договора (в Бухгалтерии обязателен) — из read.counterparty.list_contracts"),
        operationKind: z
          .string()
          .trim()
          .min(1)
          .max(100)
          .optional()
          .describe(
            "Вид операции (ВидОперации). Обычно НЕ задавайте: по умолчанию «ОплатаПокупателя» или значение из настройки " +
              "базы (ODATA_ACCOUNTING_CONFIG, operationKinds.customerPayment). Нужен, только если в конфигурации другое значение — не угадывайте.",
          ),
        amount: z.number().positive().describe("Сумма оплаты"),
        orgBankAccount: orgBankAccountField,
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        purposeText: z.string().optional().describe("Управление торговлей: назначение платежа (текст)"),
        comment: z
          .string()
          .optional()
          .describe("Комментарий (в Бухгалтерии — только для «ПрочееПоступление»)"),
        corrAccount: z
          .string()
          .optional()
          .describe(
            "Бухгалтерия, «ПрочееПоступление»: корреспондирующий счёт — код, напр. «91.01» (ОБЯЗАТЕЛЕН, не угадывать)",
          ),
        otherItemRef: z
          .string()
          .optional()
          .describe("Бухгалтерия: Ref_Key статьи прочих доходов и расходов — субконто счёта 91"),
        cashflowItemRef: z
          .string()
          .optional()
          .describe("Бухгалтерия, «ПрочееПоступление» и эквайринг: Ref_Key статьи ДДС"),
        commission: z
          .number()
          .nonnegative()
          .optional()
          .describe(
            "Бухгалтерия, эквайринг («ПоступленияОтПродажПоПлатежнымКартамИБанковскимКредитам»): комиссия банка; amount — сумма, поступившая на счёт. При комиссии — corrAccount (счёт расходов, напр. «91.02») и otherItemRef",
          ),
        settlementDocRef: z
          .string()
          .trim()
          .regex(GUID_RE, "Ref_Key (GUID)")
          .optional()
          .describe(
            "Розница и УНФ: Ref_Key накладной, которую закрывает оплата (расходная — от покупателя, приходная — поставщику); без неё — аванс по договору",
          ),
        settlementLines: settlementLinesField,
        ...tradeMoneyFields,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.money.create_payment", async () => {
        const conn = ctx.db(a.database);
        const unf = await unfMoney(conn, "bankIn", a);
        if (unf) return unf;
        const trade = await tradeMoney(conn, "bankIn", a);
        if (trade) return trade;
        noTradeMoney(a);
        const { organization, amount, orgBankAccount, date, confirm } = a;
        // Вид операции с учётом настройки базы: «ПрочееПоступление» из operationKinds.customerPayment — тот же путь.
        const operationKind = configuredOperationKind(conn.cfg, "customerPayment", a.operationKind);
        // Возврат подотчётного лица на расчётный счёт: плательщик — физическое лицо, без договора (Дт 51 Кт 71.01).
        if (ACCOUNTABLE_KINDS.has(operationKind) || a.person) {
          const acc = await accountableFields(
            { ...a, operationKind },
            (sets, label, query) => resolveCatalogItem(conn, sets, label, query),
            "bankIn",
          );
          if (acc) {
            if (a.settlementLines || a.commission !== undefined || a.corrAccount)
              throw new InputError(
                `«${operationKind}»: settlementLines, commission и corrAccount не применяются. Ничего не записано.`,
              );
            const set = await requireEntity(
              conn,
              WRITE_DOCUMENTS.bankIn,
              "Документ «Поступление на расчётный счёт»",
            );
            const org = await resolveOrg(conn, organization);
            const bank = await resolveOrgBankAccount(conn, org.key, orgBankAccount);
            return createOrPreview(
              conn,
              set,
              clean({
                Date: await docDate(conn, date),
                Posted: false,
                ВидОперации: operationKind,
                Организация_Key: org.key,
                СчетОрганизации_Key: bank,
                ...acc.fields,
                СуммаДокумента: amount,
                СтатьяДвиженияДенежныхСредств_Key: a.cashflowItemRef,
                Комментарий: a.comment,
                // Как у списания подотчётному: иначе 1С добавит нулевую строку расшифровки.
                РасшифровкаПлатежа: [{ LineNumber: 1, СуммаПлатежа: amount }],
              }),
              confirm,
            );
          }
        }
        // Прочее поступление (проценты банка, возвраты, прочие доходы): без договора, счёт — corrAccount, строка
        // расшифровки — с суммой документа, как в документах рабочих баз БП 3.0 (Кт 91.01 со статьёй).
        if (operationKind === "ПрочееПоступление") {
          if (a.settlementLines)
            throw new InputError(
              "settlementLines — для оплаты по договорам, у прочего поступления строк по договорам нет. Ничего не записано.",
            );
          if (a.commission !== undefined)
            throw new InputError(
              `commission — для эквайринга (operationKind «${ACQUIRING_KIND}»). Ничего не записано.`,
            );
          if (a.purposeText !== undefined)
            throw new InputError("purposeText — только для Управления торговлей. Ничего не записано.");
          const set = await requireEntity(
            conn,
            WRITE_DOCUMENTS.bankIn,
            "Документ «Поступление на расчётный счёт»",
          );
          const other = (await otherOperationFields(conn, operationKind, a, [
            "cashflowItemRef",
            "counterpartyRef",
            "contractRef",
          ]))!;
          const org = await resolveOrg(conn, organization);
          const bank = await resolveOrgBankAccount(conn, org.key, orgBankAccount);
          const cpSet = resolveEntity(CATALOGS.counterparties, await conn.available());
          const payload = clean({
            Date: await docDate(conn, date),
            Posted: false,
            ВидОперации: operationKind,
            Организация_Key: org.key,
            СчетОрганизации_Key: bank,
            ...(a.counterpartyRef
              ? {
                  Контрагент: a.counterpartyRef,
                  ...(cpSet ? { Контрагент_Type: `StandardODATA.${cpSet}` } : {}),
                }
              : {}),
            ДоговорКонтрагента_Key: a.contractRef,
            СуммаДокумента: amount,
            СтатьяДвиженияДенежныхСредств_Key: a.cashflowItemRef,
            Комментарий: a.comment,
            ...other.fields,
            РасшифровкаПлатежа: [{ LineNumber: 1, СуммаПлатежа: amount }],
          });
          return createOrPreview(conn, set, payload, confirm, other.notes, {
            keepSettlement: true,
            corrAccountGiven: true,
          });
        }
        // Эквайринг: банк-эквайрер и договор с ним, строка расчётов на 57.03 (не по настройке договора — у договора
        // с банком она 60), комиссия — в «Сумме услуг» шапки и строки, её счёт (91.02 со статьёй) — в шапке. Так
        // заполнены документы рабочей БП 3.0; проводки Дт 51 Кт 57.03 и Дт 91.02 Кт 57.03.
        if (operationKind === ACQUIRING_KIND) {
          if (a.purposeText !== undefined || a.settlementLines)
            throw new InputError(
              "Эквайринг: purposeText и settlementLines не поддержаны — одна строка по договору с банком. Ничего не записано.",
            );
          if (!a.counterpartyRef || !a.contractRef)
            throw new InputError(
              "Эквайринг: укажите counterpartyRef и contractRef — банк-эквайрер и договор эквайринга. Ничего не записано.",
            );
          const commission = a.commission ?? 0;
          if (commission > 0 && !a.corrAccount)
            throw new InputError(
              "Эквайринг с комиссией: укажите corrAccount — счёт расходов на комиссию (напр. «91.02») и otherItemRef — статью. Ничего не записано.",
            );
          const set = await requireEntity(
            conn,
            WRITE_DOCUMENTS.bankIn,
            "Документ «Поступление на расчётный счёт»",
          );
          const other = await otherOperationFields(conn, operationKind, a, [
            "cashflowItemRef",
            "counterpartyRef",
            "contractRef",
          ]);
          const transit = (await accountsByCode(conn, ["57.03"])).get("57.03");
          if (!transit) throw new InputError("Счёт 57.03 не найден в плане счетов. Ничего не записано.");
          const org = await resolveOrg(conn, organization);
          const bank = await resolveOrgBankAccount(conn, org.key, orgBankAccount);
          const cpSet = resolveEntity(CATALOGS.counterparties, await conn.available());
          const payload = clean({
            Date: await docDate(conn, date),
            Posted: false,
            ВидОперации: operationKind,
            Организация_Key: org.key,
            СчетОрганизации_Key: bank,
            Контрагент: a.counterpartyRef,
            ...(cpSet ? { Контрагент_Type: `StandardODATA.${cpSet}` } : {}),
            ДоговорКонтрагента_Key: a.contractRef,
            СуммаДокумента: amount,
            ...(commission > 0 ? { СуммаУслуг: commission } : {}),
            СтатьяДвиженияДенежныхСредств_Key: a.cashflowItemRef,
            Комментарий: a.comment,
            ...(other ? other.fields : {}),
            РасшифровкаПлатежа: [
              clean({
                LineNumber: 1,
                ДоговорКонтрагента_Key: a.contractRef,
                СпособПогашенияЗадолженности: "Автоматически",
                СуммаПлатежа: amount,
                СуммаВзаиморасчетов: amount,
                КурсВзаиморасчетов: 1,
                КратностьВзаиморасчетов: 1,
                СтавкаНДС: "БезНДС",
                СчетУчетаРасчетовСКонтрагентом_Key: transit,
                СтатьяДвиженияДенежныхСредств_Key: a.cashflowItemRef,
                ...(commission > 0 ? { СуммаУслуг: commission } : {}),
              }),
            ],
          });
          return createOrPreview(conn, set, payload, confirm, other?.notes, {
            keepSettlement: true,
            corrAccountGiven: !!other,
          });
        }
        if (a.commission !== undefined)
          throw new InputError(
            `commission — для эквайринга (operationKind «${ACQUIRING_KIND}»). Ничего не записано.`,
          );
        if (a.purposeText !== undefined || a.comment !== undefined)
          throw new InputError(
            "purposeText и comment — только для Управления торговлей (comment в Бухгалтерии — у «ПрочееПоступление»). Ничего не записано.",
          );
        if (a.corrAccount !== undefined || a.otherItemRef !== undefined || a.cashflowItemRef !== undefined)
          throw new InputError(
            "corrAccount, otherItemRef и cashflowItemRef — для operationKind «ПрочееПоступление»; у оплаты покупателя счёт подбирается по договору. Ничего не записано.",
          );
        if (!a.counterpartyRef || (!a.contractRef && !a.settlementLines))
          throw new InputError(
            "Бухгалтерия: укажите counterpartyRef и contractRef — покупателя и договор (или settlementLines — строки по договорам). Ничего не записано.",
          );
        const counterpartyRef: string = a.counterpartyRef;
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.bankIn,
          "Документ «Поступление на расчётный счёт»",
        );
        const org = await resolveOrg(conn, organization);
        const bank = await resolveOrgBankAccount(conn, org.key, orgBankAccount);
        const cpSetMulti = resolveEntity(CATALOGS.counterparties, await conn.available());
        if (a.settlementLines) {
          const multi = await buildSettlementLines(conn, set, operationKind, "customer", org.key, {
            amount,
            counterpartyRef,
            contractRef: a.contractRef,
            settlementLines: a.settlementLines,
          });
          const payload = clean({
            Date: await docDate(conn, date),
            Posted: false,
            ВидОперации: operationKind,
            Организация_Key: org.key,
            СчетОрганизации_Key: bank,
            Контрагент: counterpartyRef,
            ...(cpSetMulti ? { Контрагент_Type: `StandardODATA.${cpSetMulti}` } : {}),
            ДоговорКонтрагента_Key: multi.contractRef,
            СуммаДокумента: amount,
            РасшифровкаПлатежа: multi.rows,
          });
          return createOrPreview(conn, set, payload, confirm, multi.notes, { keepSettlement: true });
        }
        const contractRef: string = a.contractRef!;
        const codes = conn.cfg?.accounting?.strictDefaults
          ? new Map<AccountDefault, string | undefined>()
          : await resolveDefaultAccounts(conn, ["receivable", "receivableAdvance"]);
        const settle = codes.get("receivable");
        const advance = codes.get("receivableAdvance");
        const cpSet = resolveEntity(CATALOGS.counterparties, await conn.available());
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          ВидОперации: operationKind,
          Организация_Key: org.key,
          СчетОрганизации_Key: bank,
          Контрагент: counterpartyRef,
          ...(cpSet ? { Контрагент_Type: `StandardODATA.${cpSet}` } : {}),
          ДоговорКонтрагента_Key: contractRef,
          СуммаДокумента: amount,
          РасшифровкаПлатежа: [
            clean({
              LineNumber: 1,
              ДоговорКонтрагента_Key: contractRef,
              СпособПогашенияЗадолженности: "Автоматически", // иначе платёж не распределяется и нет проводок
              СуммаПлатежа: amount,
              СтавкаНДС: "БезНДС",
              СчетУчетаРасчетовСКонтрагентом_Key: settle,
              СчетУчетаРасчетовПоАвансам_Key: advance,
            }),
          ],
        });
        return createOrPreview(conn, set, payload, confirm, undefined, { settlementSide: "customer" });
      }),
  );

  // === Фаза 2: денежные документы (списание с р/с, ПКО, РКО) ===

  /**
   * Строка «Расшифровка платежа» для взаиморасчётов с контрагентом. Заполняется
   * только для операций оплаты поставщику/от покупателя при заданном договоре —
   * иначе платёж без взаиморасчётов (налог/ЗП/взнос), ТЧ не нужна.
   */
  async function buildSettlementRow(
    conn: Connection,
    operationKind: string,
    contractRef: string | undefined,
    amount: number,
  ): Promise<{ settle?: string; row: Record<string, unknown> } | undefined> {
    const supplier = /Поставщик/i.test(operationKind);
    const customer = /Покупател/i.test(operationKind);
    if (!contractRef || (!supplier && !customer)) return undefined;
    const codes = conn.cfg?.accounting?.strictDefaults
      ? new Map<AccountDefault, string | undefined>()
      : await resolveDefaultAccounts(
          conn,
          supplier ? ["payable", "payableAdvance"] : ["receivable", "receivableAdvance"],
        );
    const settle = codes.get(supplier ? "payable" : "receivable");
    const advance = codes.get(supplier ? "payableAdvance" : "receivableAdvance");
    return {
      settle,
      row: clean({
        LineNumber: 1,
        ДоговорКонтрагента_Key: contractRef,
        СпособПогашенияЗадолженности: "Автоматически",
        СуммаПлатежа: amount,
        СтавкаНДС: "БезНДС",
        СчетУчетаРасчетовСКонтрагентом_Key: settle,
        СчетУчетаРасчетовПоАвансам_Key: advance,
      }),
    };
  }

  /**
   * Строки расшифровки по нескольким договорам: каждая — как единственная строка (buildSettlementRow), счета расчётов —
   * по настройке своего договора (withSettlementAccounts на одну строку). Договор шапки — первой строки. Проверено
   * проведением на рабочей БП 3.0: проводки по расчётам — по каждой строке со своим договором.
   */
  async function buildSettlementLines(
    conn: Connection,
    set: string,
    operationKind: string,
    side: SettlementSide | undefined,
    orgKey: string,
    a: {
      amount: number;
      counterpartyRef?: string | undefined;
      contractRef?: string | undefined;
      settlementLines: Array<{
        contractRef?: string | undefined;
        basisRef?: string | undefined;
        amount: number;
      }>;
    },
  ): Promise<{ rows: Record<string, unknown>[]; notes: string[]; contractRef: string }> {
    if (a.settlementLines.some((l) => l.basisRef !== undefined || !l.contractRef))
      throw new InputError(
        "Бухгалтерия: строки settlementLines — по договорам, в каждой contractRef (basisRef — для Управления торговлей). Ничего не записано.",
      );
    if (!/Поставщик|Покупател/i.test(operationKind))
      throw new InputError(
        `settlementLines — для оплаты по договорам (оплата поставщику, оплата покупателя, возвраты); у «${operationKind}» строк по договорам нет. Ничего не записано.`,
      );
    if (!a.counterpartyRef)
      throw new InputError(
        "settlementLines: укажите counterpartyRef — контрагента всех договоров. Ничего не записано.",
      );
    const sum = round2(a.settlementLines.reduce((t, l) => t + l.amount, 0));
    if (Math.abs(sum - a.amount) >= 0.005)
      throw new InputError(
        `Сумма строк settlementLines ${sum} не равна сумме документа ${a.amount}: суммы строк должны давать amount. Ничего не записано.`,
      );
    const refs = a.settlementLines.map((l) => l.contractRef!.trim().replace(/[{}]/g, "").toLowerCase());
    if (a.contractRef && a.contractRef.trim().replace(/[{}]/g, "").toLowerCase() !== refs[0])
      throw new InputError(
        "contractRef — договор шапки: при settlementLines это договор первой строки. Уберите contractRef или поставьте этот договор первым. Ничего не записано.",
      );
    if (new Set(refs).size !== refs.length)
      throw new InputError(
        "В settlementLines договор повторяется: объедините суммы в одну строку. Ничего не записано.",
      );
    const contracts = resolveEntity(CATALOGS.contracts, await conn.available());
    if (!contracts) throw new InputError("Справочник договоров не опубликован в OData. Ничего не записано.");
    const cp = a.counterpartyRef.trim().replace(/[{}]/g, "").toLowerCase();
    const rows: Record<string, unknown>[] = [];
    const notes: string[] = [];
    for (const [i, ref] of refs.entries()) {
      const c = await conn.client.getEntity<ODataEntity>(
        `${contracts}(${odataGuid(ref)})${buildQuery({ select: ["Ref_Key", "Owner_Key"] })}`,
      );
      if (String(c["Owner_Key"] ?? "").toLowerCase() !== cp)
        throw new InputError(`Договор строки ${i + 1} — не договор этого контрагента. Ничего не записано.`);
      const bd = (await buildSettlementRow(conn, operationKind, ref, a.settlementLines[i]!.amount))!;
      const one = await withSettlementAccounts(
        conn,
        set,
        {
          ВидОперации: operationKind,
          Организация_Key: orgKey,
          ДоговорКонтрагента_Key: ref,
          [PAYMENT_ROWS]: [{ ...bd.row, LineNumber: i + 1 }],
        },
        side,
      );
      rows.push((one.payload[PAYMENT_ROWS] as Record<string, unknown>[])[0]!);
      notes.push(...one.notes.map((n) => `Строка ${i + 1}: ${n}`));
    }
    return { rows, notes, contractRef: refs[0]! };
  }

  const cpTypeOf = async (conn: Connection): Promise<Record<string, string>> => {
    const cpSet = resolveEntity(CATALOGS.counterparties, await conn.available());
    return cpSet ? { Контрагент_Type: `StandardODATA.${cpSet}` } : {};
  };

  server.registerTool(
    "write.money.create_payment_request",
    {
      title: "Создать заявку на расходование денежных средств",
      description:
        "Управление торговлей: создаёт «Заявку на расходование денежных средств» — согласование будущей оплаты " +
        "(поставщику, прочей выдачи, возврата клиенту, перечисления в бюджет). По умолчанию «Не согласована»: " +
        "согласует ответственный в 1С. Деньги не двигает; оплата — create_bank_writeoff или create_cash_payment. " +
        `Хозяйственные операции: ${Object.keys(MONEY_OPS.request).join(", ")}. dry-run/confirm. ` +
        "В Бухгалтерии заявок нет — платёжное поручение (create_payout_order).",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        operationKind: z.string().describe("Хозяйственная операция (ОБЯЗАТЕЛЬНО, не угадывать)"),
        amount: z.number().positive().describe("Сумма"),
        payForm: z.enum(["cash", "bank"]).describe("cash — из кассы, bank — со счёта"),
        counterpartyRef: z.string().optional().describe("Ref_Key контрагента"),
        contractRef: z.string().optional().describe("Ref_Key договора — из read.counterparty.list_contracts"),
        orgBankAccount: orgBankAccountField,
        purposeText: z.string().optional().describe("Назначение платежа"),
        status: z
          .enum(["НеСогласована", "Согласована", "КОплате"])
          .optional()
          .describe("Статус заявки (по умолчанию НеСогласована)"),
        paymentDate: z
          .string()
          .optional()
          .describe("Желательная дата платежа YYYY-MM-DD (по умолчанию — дата заявки)"),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        comment: z.string().optional().describe("Комментарий"),
        ...tradeMoneyFields,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.money.create_payment_request", async () => {
        const conn = ctx.db(a.database);
        const trade = await tradeMoney(conn, "request", a);
        if (trade) return trade;
        return fail(
          "Заявка на расходование — документ Управления торговлей; в этой базе его нет или он устроен иначе. В " +
            "Бухгалтерии исходящий платёж — платёжное поручение (write.money.create_payout_order). Ничего не записано.",
        );
      }),
  );

  server.registerTool(
    "write.money.create_bank_writeoff",
    {
      title: "Создать списание с расчётного счёта",
      description:
        "Создаёт документ «Списание с расчётного счёта» (исходящий платёж с банка). НЕПРОВЕДЁННЫЙ; " +
        "провести — post_document. Вид операции ОБЯЗАТЕЛЕН и не угадывается (напр. «ОплатаПоставщику», " +
        "«ПеречислениеНалога», «ПрочееСписание», «КомиссияБанка», «ПереводНаДругойСчет»; «ПеречислениеЗП» и «СнятиеНаличных» — отказ: их оформляют в 1С). " +
        "Перевод между своими счетами — operationKind «ПереводНаДругойСчет» и targetBankAccount (счёт-получатель той же организации, в той же валюте). " +
        "Для оплаты поставщику с договором заполняется расшифровка: счёт расчётов — по настройке договора, источник виден в предпросмотре (обычно 60), сумма взаиморасчётов — для рублёвого договора. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        operationKind: z
          .string()
          .describe(
            "Вид операции (ОБЯЗАТЕЛЬНО, не угадывать): ОплатаПоставщику / ПеречислениеНалога / ПрочееСписание / КомиссияБанка / Депозит …",
          ),
        amount: z.number().positive().describe("Сумма списания"),
        counterpartyRef: z.string().optional().describe("Ref_Key контрагента (для расчётов)"),
        contractRef: z.string().optional().describe("Ref_Key договора (для расшифровки взаиморасчётов)"),
        purposeText: z.string().optional().describe("Назначение платежа (текст)"),
        cashflowItemRef: z.string().optional().describe("Ref_Key статьи ДДС"),
        orgBankAccount: orgBankAccountField,
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        comment: z.string().optional().describe("Комментарий"),
        corrAccount: z
          .string()
          .optional()
          .describe(
            "Бухгалтерия: корреспондирующий счёт — код, напр. «91.02», «76.09», «68.90», «57.01» (не угадывать). ОБЯЗАТЕЛЕН для ПрочийПриход, ПрочийРасход, ПрочееСписание, ПеречислениеНалога; для КомиссияБанка и Депозит — по желанию. Субконто счёта — из counterpartyRef, contractRef, cashflowItemRef, otherItemRef",
          ),
        otherItemRef: z
          .string()
          .optional()
          .describe("Бухгалтерия: Ref_Key статьи прочих доходов и расходов — субконто счёта 91"),
        targetBankAccount: z
          .string()
          .optional()
          .describe(
            "Бухгалтерия, «ПереводНаДругойСчет» (ОБЯЗАТЕЛЕН): счёт-получатель — банковский счёт той же организации, Ref_Key, номер или часть названия",
          ),
        settlementDocRef: z
          .string()
          .trim()
          .regex(GUID_RE, "Ref_Key (GUID)")
          .optional()
          .describe(
            "Розница и УНФ: Ref_Key накладной, которую закрывает оплата (расходная — от покупателя, приходная — поставщику); без неё — аванс по договору",
          ),
        settlementLines: settlementLinesField,
        personBankAccount: personBankAccountField,
        ...tradeMoneyFields,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.money.create_bank_writeoff", async () => {
        const conn = ctx.db(a.database);
        const unf = await unfMoney(conn, "bankOut", a);
        if (unf) return unf;
        // Счёт карты — только у перечисления подотчётному лицу в Бухгалтерии; иначе он пропал бы молча.
        if (a.personBankAccount && !ACCOUNTABLE_BY_DOC.bankOut.some((k) => k === a.operationKind))
          return fail(
            "personBankAccount — только для «ПеречислениеПодотчетномуЛицу» в Бухгалтерии (вместе с person). Ничего не записано.",
          );
        const trade = await tradeMoney(conn, "bankOut", a);
        if (trade) return trade;
        noTradeMoney(a);
        const {
          database,
          organization,
          operationKind,
          amount,
          counterpartyRef,
          contractRef,
          purposeText,
          cashflowItemRef,
          orgBankAccount,
          date,
          comment,
          confirm,
        } = a;
        void database;
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.bankOut,
          "Документ «Списание с расчётного счёта»",
        );
        // Виды, которые 1С из OData-записи проводит неверно (без проводок или Дт 51 Кт 51), — отказ с причиной.
        const refused = Object.hasOwn(WRITEOFF_REFUSED, operationKind)
          ? WRITEOFF_REFUSED[operationKind]
          : undefined;
        if (refused) throw new InputError(`${refused} Ничего не записано.`);
        const acc = await accountableFields(
          a,
          (sets, label, query) => resolveCatalogItem(conn, sets, label, query),
          "bankOut",
        );
        if (acc) {
          if (a.settlementLines || a.corrAccount || a.targetBankAccount !== undefined)
            throw new InputError(
              `«${operationKind}»: settlementLines, corrAccount и targetBankAccount не применяются. Ничего не записано.`,
            );
          const org = await resolveOrg(conn, organization);
          const bank = await resolveOrgBankAccount(conn, org.key, orgBankAccount);
          const card = await personBankAccount(conn, acc.personRef, a.personBankAccount);
          if (a.personBankAccount && !card.ref)
            throw new InputError(`personBankAccount: ${card.reason}. Ничего не записано.`);
          return createOrPreview(
            conn,
            set,
            clean({
              Date: await docDate(conn, date),
              Posted: false,
              ВидОперации: operationKind,
              Организация_Key: org.key,
              СчетОрганизации_Key: bank,
              ...acc.fields,
              СчетКонтрагента_Key: card.ref,
              СуммаДокумента: amount,
              НазначениеПлатежа: purposeText,
              СтатьяДвиженияДенежныхСредств_Key: cashflowItemRef,
              Комментарий: comment,
              // Без строки 1С при записи добавляет расшифровку с нулевой суммой, и проведение останавливает сверка
              // суммы (ip, 16.12.2026) — строка с суммой документа, как у прочих видов без договора.
              РасшифровкаПлатежа: [{ LineNumber: 1, СуммаПлатежа: amount }],
            }),
            confirm,
            card.ref ? [] : [`Счёт получателя не заполнен: ${card.reason}.`],
          );
        }
        // Оплата поставщику или возврат покупателю без договора: расшифровка расчётов не собирается, и 1С такой
        // документ не проводит (нулевая строка расшифровки) — отказ с подсказкой, а не документ-тупик.
        if (a.settlementLines && !/Поставщик|Покупател/i.test(operationKind))
          throw new InputError(
            `settlementLines — для оплаты по договорам (оплата поставщику, возврат покупателю); у «${operationKind}» строк по договорам нет. Ничего не записано.`,
          );
        if (/Поставщик|Покупател/i.test(operationKind) && !contractRef && !a.settlementLines)
          throw new InputError(
            `Для операции «${operationKind}» укажите contractRef — договор с контрагентом: по нему собирается расшифровка расчётов, без неё 1С документ не проведёт. Ничего не записано.`,
          );
        // Прочее списание: корреспондирующий счёт и субконто в шапке; строку расшифровки 1С при записи добавляет
        // сама с нулевой суммой — отправляем её с суммой документа, как в документах, проведённых из формы.
        const other = await otherOperationFields(conn, operationKind, a, [
          "cashflowItemRef",
          "counterpartyRef",
          "contractRef",
        ]);
        const org = await resolveOrg(conn, organization);
        const bank = await resolveOrgBankAccount(conn, org.key, orgBankAccount);
        const transfer =
          operationKind === TRANSFER_KIND
            ? await transferTarget(conn, org.key, bank, a)
            : a.targetBankAccount !== undefined
              ? (() => {
                  throw new InputError(
                    `targetBankAccount — только для операции «${TRANSFER_KIND}». Ничего не записано.`,
                  );
                })()
              : undefined;
        const multi = a.settlementLines
          ? await buildSettlementLines(conn, set, operationKind, undefined, org.key, {
              amount,
              counterpartyRef,
              contractRef,
              settlementLines: a.settlementLines,
            })
          : undefined;
        const bd = multi ? undefined : await buildSettlementRow(conn, operationKind, contractRef, amount);
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          ВидОперации: operationKind,
          Организация_Key: org.key,
          СчетОрганизации_Key: bank,
          ...(counterpartyRef ? { Контрагент: counterpartyRef, ...(await cpTypeOf(conn)) } : {}),
          ДоговорКонтрагента_Key: multi ? multi.contractRef : contractRef,
          СуммаДокумента: amount,
          НазначениеПлатежа: purposeText,
          СтатьяДвиженияДенежныхСредств_Key: cashflowItemRef,
          Комментарий: comment,
          ...(other ? other.fields : {}),
          ...(transfer ? { СчетКонтрагента_Key: transfer.ref } : {}),
          // Без договорной строки 1С при записи добавляет строку расшифровки с нулевой суммой, и проведение
          // останавливала проверка суммы: у видов без расчётов из белого списка (проверены проведением на рабочей
          // БП 3.0) отправляем строку с суммой документа; расчётным видам — как раньше.
          ...(multi
            ? { РасшифровкаПлатежа: multi.rows }
            : bd
              ? { РасшифровкаПлатежа: [bd.row] }
              : NO_SETTLEMENT_KINDS.has(operationKind)
                ? { РасшифровкаПлатежа: [{ LineNumber: 1, СуммаПлатежа: amount }] }
                : {}),
        });
        if (transfer) return createOrPreview(conn, set, payload, confirm, [TRANSFER_NOTE]);
        if (multi) return createOrPreview(conn, set, payload, confirm, multi.notes, { keepSettlement: true });
        return other
          ? createOrPreview(conn, set, payload, confirm, other.notes, {
              keepSettlement: true,
              corrAccountGiven: true,
            })
          : createOrPreview(conn, set, payload, confirm);
      }),
  );

  const cashDocInput = {
    database: databaseField,
    organization: organizationField,
    settlementDocRef: z
      .string()
      .trim()
      .regex(GUID_RE, "Ref_Key (GUID)")
      .optional()
      .describe(
        "Розница и УНФ: Ref_Key накладной, которую закрывает оплата (расходная — от покупателя, приходная — поставщику); без неё — аванс по договору",
      ),
    operationKind: z.string().describe("Вид операции (ОБЯЗАТЕЛЬНО, не угадывать)"),
    amount: z.number().positive().describe("Сумма"),
    cashRef: z.string().optional().describe("Ref_Key кассы организации (СчетКасса)"),
    counterpartyRef: z.string().optional().describe("Ref_Key контрагента (для расчётов)"),
    contractRef: z.string().optional().describe("Ref_Key договора — из read.counterparty.list_contracts"),
    basis: z.string().optional().describe("Основание (текст)"),
    cashflowItemRef: z.string().optional().describe("Ref_Key статьи ДДС"),
    date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
    comment: z.string().optional().describe("Комментарий"),
    corrAccount: z
      .string()
      .optional()
      .describe(
        "Бухгалтерия: корреспондирующий счёт — код, напр. «91.02», «76.09», «68.90», «57.01» (не угадывать). ОБЯЗАТЕЛЕН для ПрочийПриход, ПрочийРасход, ПрочееСписание, ПеречислениеНалога; для КомиссияБанка и Депозит — по желанию. Субконто счёта — из counterpartyRef, contractRef, cashflowItemRef, otherItemRef",
      ),
    otherItemRef: z
      .string()
      .optional()
      .describe("Бухгалтерия: Ref_Key статьи прочих доходов и расходов — субконто счёта 91"),
    ...tradeMoneyFields,
    confirm: confirmField,
  };

  const buildCashPayload = async (
    conn: Connection,
    org: { key: string },
    doc: "cashIn" | "cashOut",
    a: {
      operationKind: string;
      amount: number;
      cashRef?: string;
      counterpartyRef?: string;
      contractRef?: string;
      basis?: string;
      cashflowItemRef?: string;
      date?: string;
      comment?: string;
      corrAccount?: string;
      otherItemRef?: string;
      person?: string;
    },
  ): Promise<{ payload: Record<string, unknown>; other?: { notes: string[] } }> => {
    // Подотчётное лицо: получатель — физическое лицо, без договора и расшифровки по договору (как в документах 1С).
    const acc = await accountableFields(
      a,
      (sets, label, query) => resolveCatalogItem(conn, sets, label, query),
      doc,
    );
    if (acc)
      return {
        payload: clean({
          Date: await docDate(conn, a.date),
          Posted: false,
          ВидОперации: a.operationKind,
          Организация_Key: org.key,
          СчетКасса_Key: a.cashRef,
          ...acc.fields,
          СуммаДокумента: a.amount,
          Основание: a.basis,
          СтатьяДвиженияДенежныхСредств_Key: a.cashflowItemRef,
          Комментарий: a.comment,
        }),
      };
    // Прочий приход и расход: контрагент и договор — субконто корреспондирующего счёта, в шапке их нет (так
    // заполнены документы рабочих баз БП 3.0).
    const other = await otherOperationFields(conn, a.operationKind, a);
    if (other)
      return {
        payload: clean({
          Date: await docDate(conn, a.date),
          Posted: false,
          ВидОперации: a.operationKind,
          Организация_Key: org.key,
          СчетКасса_Key: a.cashRef,
          СуммаДокумента: a.amount,
          Основание: a.basis,
          СтатьяДвиженияДенежныхСредств_Key: a.cashflowItemRef,
          Комментарий: a.comment,
          ...other.fields,
        }),
        other,
      };
    const bd = await buildSettlementRow(conn, a.operationKind, a.contractRef, a.amount);
    return {
      payload: clean({
        Date: await docDate(conn, a.date),
        Posted: false,
        ВидОперации: a.operationKind,
        Организация_Key: org.key,
        СчетКасса_Key: a.cashRef,
        ...(a.counterpartyRef ? { Контрагент: a.counterpartyRef, ...(await cpTypeOf(conn)) } : {}),
        ДоговорКонтрагента_Key: a.contractRef,
        СуммаДокумента: a.amount,
        Основание: a.basis,
        СтатьяДвиженияДенежныхСредств_Key: a.cashflowItemRef,
        Комментарий: a.comment,
        ...(bd ? { РасшифровкаПлатежа: [bd.row] } : {}),
      }),
    };
  };

  server.registerTool(
    "write.money.create_cash_receipt",
    {
      title: "Создать приходный кассовый ордер (ПКО)",
      description:
        "Создаёт «Приходный кассовый ордер» (приём наличных в кассу). НЕПРОВЕДЁННЫЙ; провести — post_document. " +
        "Вид операции ОБЯЗАТЕЛЕН (напр. «ОплатаПокупателя», «ПрочийПриход», «ПолучениеНаличныхВБанке», " +
        "«ВозвратОтПодотчетногоЛица»). " +
        "Для оплаты по договору заполняется расшифровка: счёт расчётов — по настройке договора, источник виден в предпросмотре, сумма взаиморасчётов — для рублёвого договора. " +
        "dry-run/confirm.",
      inputSchema: z.object(cashDocInput),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.money.create_cash_receipt", async () => {
        const conn = ctx.db(a.database);
        const unf = await unfMoney(conn, "cashIn", a);
        if (unf) return unf;
        const trade = await tradeMoney(conn, "cashIn", a);
        if (trade) return trade;
        noTradeMoney(a);
        const set = await requireEntity(conn, WRITE_DOCUMENTS.cashIn, "Документ «Приходный кассовый ордер»");
        const org = await resolveOrg(conn, a.organization);
        const { payload, other } = await buildCashPayload(conn, org, "cashIn", a);
        return other
          ? createOrPreview(conn, set, payload, a.confirm, other.notes, {
              keepSettlement: true,
              corrAccountGiven: true,
            })
          : createOrPreview(conn, set, payload, a.confirm);
      }),
  );

  server.registerTool(
    "write.money.create_cash_payment",
    {
      title: "Создать расходный кассовый ордер (РКО)",
      description:
        "Создаёт «Расходный кассовый ордер» (выдача наличных из кассы). НЕПРОВЕДЁННЫЙ; провести — post_document. " +
        "Вид операции ОБЯЗАТЕЛЕН (напр. «ОплатаПоставщику», «ВыдачаПодотчетномуЛицу», «ВзносНаличнымиВБанк», " +
        "«ВыплатаЗаработнойПлатыПоВедомостям»). " +
        "Для оплаты по договору заполняется расшифровка: счёт расчётов — по настройке договора, источник виден в предпросмотре, сумма взаиморасчётов — для рублёвого договора. " +
        "dry-run/confirm.",
      inputSchema: z.object(cashDocInput),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.money.create_cash_payment", async () => {
        const conn = ctx.db(a.database);
        const unf = await unfMoney(conn, "cashOut", a);
        if (unf) return unf;
        const trade = await tradeMoney(conn, "cashOut", a);
        if (trade) return trade;
        noTradeMoney(a);
        const set = await requireEntity(conn, WRITE_DOCUMENTS.cashOut, "Документ «Расходный кассовый ордер»");
        const org = await resolveOrg(conn, a.organization);
        const { payload, other } = await buildCashPayload(conn, org, "cashOut", a);
        return other
          ? createOrPreview(conn, set, payload, a.confirm, other.notes, {
              keepSettlement: true,
              corrAccountGiven: true,
            })
          : createOrPreview(conn, set, payload, a.confirm);
      }),
  );

  server.registerTool(
    "write.sales.create_issued_invoice",
    {
      title: "Создать счёт-фактуру выданный",
      description:
        "Создаёт «Счёт-фактура выданный» НА ОСНОВАНИИ реализации (или иного документа отгрузки). " +
        "Реквизиты (организация, контрагент, договор, суммы, НДС) наследуются от документа-основания. " +
        "Розница и УНФ: основание — проведённая расходная накладная продажи; второй счёт-фактура на ту же накладную — " +
        "отказ (1С его не запишет). НЕПРОВЕДЁННЫЙ; провести — post_document. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        baseDocumentRef: z.string().describe("Ref_Key документа-основания (реализация товаров и услуг)"),
        baseDocumentEntity: z
          .string()
          .optional()
          .describe(
            "Имя набора документа-основания, если это не «Реализация…» (напр. Document_ОтчетКомитентуОПродажах)",
          ),
        operationCode: z.string().optional().describe("Код вида операции (по умолчанию 01)"),
        date: z
          .string()
          .optional()
          .describe("Дата и дата выставления YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        comment: z.string().optional().describe("Управление торговлей: комментарий"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, baseDocumentRef, baseDocumentEntity, operationCode, date, confirm, ...ut }) =>
      guard("write.sales.create_issued_invoice", async () => {
        const conn = ctx.db(database);
        if (await unfRetail(conn))
          return createUnfInvoice(
            conn,
            "issued",
            { baseDocumentRef, baseDocumentEntity, operationCode, date, comment: ut.comment },
            confirm,
          );
        const trade = await tradeSales(conn, "issuedInvoice", {
          ...ut,
          baseDocumentRef,
          baseDocumentEntity,
          operationCode,
          date,
          confirm,
        });
        if (trade) return trade;
        noTradeSales(ut);
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.issuedInvoice,
          "Документ «Счёт-фактура выданный»",
        );
        if (baseDocumentEntity) await requirePublished(conn, baseDocumentEntity, "Документ-основание");
        const baseSet =
          baseDocumentEntity ??
          (await requireEntity(
            conn,
            WRITE_DOCUMENTS.sales,
            "Документ-основание «Реализация товаров и услуг»",
          ));
        const b = await invoiceBasis(conn, baseSet, baseDocumentRef);
        const d = await docDate(conn, date);
        const baseGuid = baseDocumentRef.replace(/[{}']/g, "");
        const baseRow = clean({
          LineNumber: 1,
          ДокументОснование: baseGuid,
          ДокументОснование_Type: `StandardODATA.${baseSet}`,
        });
        const payload = clean({
          Date: d,
          Posted: false,
          ВидСчетаФактуры: "НаРеализацию",
          Организация_Key: b.org,
          Контрагент_Key: b.counterparty,
          ДоговорКонтрагента_Key: b.contract,
          ДокументОснование: baseGuid,
          ДокументОснование_Type: `StandardODATA.${baseSet}`,
          ДатаВыставления: d,
          КодВидаОперации: operationCode ?? "01",
          СуммаДокумента: b.total,
          СуммаНДСДокумента: b.vat,
          ДокументыОснования: [baseRow],
        });
        const dup = await invoicesOnBasisNote(conn, set, baseSet, baseGuid);
        return createOrPreview(conn, set, payload, confirm, dup ? [dup] : []);
      }),
  );

  server.registerTool(
    "write.purchase.create_received_invoice",
    {
      title: "Создать счёт-фактуру полученный",
      description:
        "Создаёт «Счёт-фактура полученный» НА ОСНОВАНИИ поступления товаров и услуг. " +
        "Реквизиты наследуются от основания; дату входящего счёта-фактуры продавца указывают вручную " +
        "(в поступлении её нет). Розница и УНФ: основание — проведённая приходная накладная поступления, сумма — без НДС, " +
        "как в форме. НЕПРОВЕДЁННЫЙ; провести — post_document. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        baseDocumentRef: z.string().describe("Ref_Key документа-основания (поступление товаров и услуг)"),
        baseDocumentEntity: z
          .string()
          .optional()
          .describe("Имя набора документа-основания, если это не «Поступление…»"),
        incomingDate: z.string().optional().describe("Дата входящего счёта-фактуры продавца YYYY-MM-DD"),
        operationCode: z.string().optional().describe("Код вида операции (по умолчанию 01)"),
        date: z
          .string()
          .optional()
          .describe("Дата регистрации YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        incomingNumber: z
          .string()
          .optional()
          .describe("Управление торговлей, обязательно: номер счёта-фактуры поставщика"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, baseDocumentRef, baseDocumentEntity, incomingDate, operationCode, date, confirm, ...ut }) =>
      guard("write.purchase.create_received_invoice", async () => {
        const conn = ctx.db(database);
        if (await unfRetail(conn))
          return createUnfInvoice(
            conn,
            "received",
            {
              baseDocumentRef,
              baseDocumentEntity,
              incomingDate,
              operationCode,
              date,
              incomingNumber: ut.incomingNumber,
            },
            confirm,
          );
        const trade = await tradeSales(conn, "receivedInvoice", {
          ...ut,
          baseDocumentRef,
          baseDocumentEntity,
          incomingDate,
          operationCode,
          date,
          confirm,
        });
        if (trade) return trade;
        noTradeSales(ut);
        const set = await requireEntity(
          conn,
          WRITE_DOCUMENTS.receivedInvoice,
          "Документ «Счёт-фактура полученный»",
        );
        if (baseDocumentEntity) await requirePublished(conn, baseDocumentEntity, "Документ-основание");
        const baseSet =
          baseDocumentEntity ??
          (await requireEntity(
            conn,
            WRITE_DOCUMENTS.purchases,
            "Документ-основание «Поступление товаров и услуг»",
          ));
        const b = await invoiceBasis(conn, baseSet, baseDocumentRef);
        const baseGuid = baseDocumentRef.replace(/[{}']/g, "");
        const baseRow = clean({
          LineNumber: 1,
          ДокументОснование: baseGuid,
          ДокументОснование_Type: `StandardODATA.${baseSet}`,
        });
        const payload = clean({
          Date: await docDate(conn, date),
          Posted: false,
          ВидСчетаФактуры: "НаПоступление",
          Организация_Key: b.org,
          Контрагент_Key: b.counterparty,
          ДоговорКонтрагента_Key: b.contract,
          ДатаВходящегоДокумента: incomingDate ? odataDate(new Date(`${incomingDate}T00:00:00`)) : undefined,
          ДокументОснование: baseGuid,
          ДокументОснование_Type: `StandardODATA.${baseSet}`,
          НДСПредъявленКВычету: true,
          КодВидаОперации: operationCode ?? "01",
          СуммаДокумента: b.total,
          СуммаНДСДокумента: b.vat,
          ДокументыОснования: [baseRow],
        });
        const dup = await invoicesOnBasisNote(conn, set, baseSet, baseGuid);
        return createOrPreview(conn, set, payload, confirm, dup ? [dup] : []);
      }),
  );

  server.registerTool(
    "write.counterparty.create_bank_account",
    {
      title: "Создать банковский счёт контрагента",
      description:
        "Заводит расчётный счёт контрагента (подчинённый справочник): банк по БИК + номер счёта. " +
        "Можно сделать счёт основным. По умолчанию dry-run; создание — при confirm=true. " +
        "Ref контрагента — из find_counterparty.",
      inputSchema: z.object({
        database: databaseField,
        ownerRef: z.string().describe("Ref_Key контрагента-владельца счёта"),
        accountNumber: z.string().min(1).describe("Номер расчётного счёта"),
        bik: z.string().min(1).describe("БИК банка (ищется в справочнике «Банки»)"),
        currency: z.string().optional().describe("Валюта (код/название; по умолчанию рубль)"),
        label: z.string().optional().describe("Наименование счёта (по умолчанию — номер счёта)"),
        makeMain: z.boolean().default(false).describe("Сделать основным банковским счётом контрагента"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ownerRef, accountNumber, bik, currency, label, makeMain, confirm }) =>
      guard("write.counterparty.create_bank_account", async () => {
        const conn = ctx.db(database);
        const set = await requireEntity(
          conn,
          [...CATALOGS.bankAccounts, "Catalog_БанковскиеСчетаКонтрагентов"],
          "Справочник «Банковские счета»",
        );
        const counterparties = await resolveSet(conn, CATALOGS.counterparties, "Контрагенты");
        // Розница и УНФ: основной счёт — «Банковский счёт по умолчанию», вид счёта форма ставит сама (OData — нет),
        // валюту 1С не подставляет, а справочник «Валюты» обычно не опубликован (живая rtl, 17.12.2026).
        const unf = await unfRetail(conn);
        const mainField = unf ? "БанковскийСчетПоУмолчанию_Key" : "ОсновнойБанковскийСчет_Key";
        if (makeMain && !(await hasField(conn, counterparties, mainField)))
          return fail(
            "В этой базе у контрагента нет основного банковского счёта (так в Управлении торговлей): создайте счёт " +
              "без makeMain. Ничего не создано.",
          );
        const bank = await resolveBankByBik(conn, bik);
        const cur =
          unf && !currency
            ? await unfOwnerCurrency(conn, counterparties, ownerRef)
            : await resolveCatalogItem(conn, CATALOGS.currencies, "Справочник «Валюты»", currency ?? "643");
        const payload = clean({
          Description: label ?? accountNumber,
          Owner: ownerRef,
          Owner_Type: COUNTERPARTY_TYPE,
          НомерСчета: accountNumber,
          Банк_Key: bank.ref,
          ВалютаДенежныхСредств_Key: cur.ref,
          ...(unf ? { ВидСчета: "Расчетный" } : {}),
        });
        return createSubordinate(
          conn,
          set,
          payload,
          confirm,
          makeMain ? { ownerSet: counterparties, ownerRef, field: mainField } : undefined,
        );
      }),
  );

  server.registerTool(
    "write.counterparty.create_contact_person",
    {
      title: "Создать контактное лицо (директор и т.п.)",
      description:
        "Заводит контактное лицо контрагента (директор, бухгалтер, менеджер): ФИО + должность. " +
        "Можно сделать основным контактным лицом. По умолчанию dry-run; создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        ownerRef: z.string().describe("Ref_Key контрагента"),
        name: z.string().min(1).describe("ФИО (наименование контактного лица)"),
        lastName: z.string().optional().describe("Фамилия"),
        firstName: z.string().optional().describe("Имя"),
        position: z.string().optional().describe("Должность (напр. «Директор»)"),
        makeMain: z.boolean().default(false).describe("Сделать основным контактным лицом контрагента"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ownerRef, name, lastName, firstName, position, makeMain, confirm }) =>
      guard("write.counterparty.create_contact_person", async () => {
        const conn = ctx.db(database);
        if (await tradeCounterpartySchema(conn)) {
          // Управление торговлей: контактное лицо принадлежит партнёру; основного контактного лица у контрагента нет.
          if (makeMain)
            return fail(
              "В Управлении торговлей у контрагента нет основного контактного лица: создайте без makeMain. " +
                "Ничего не создано.",
            );
          const partner = await partnerOf(conn, ownerRef);
          if (!partner)
            return fail(`Контрагент или партнёр ${ownerRef} не найден в этой базе. Ничего не создано.`);
          const notes =
            lastName || firstName
              ? ["lastName и firstName не записаны: в УТ у контактного лица только ФИО."]
              : [];
          return createCore(
            conn,
            "Catalog_КонтактныеЛицаПартнеров",
            clean({
              Description: name,
              Owner_Key: partner,
              ДолжностьПоВизитке: position,
              ДатаРегистрацииСвязи: await previewDay(conn),
            }),
            confirm,
            notes,
            () => undefined,
          );
        }
        const set = await requireEntity(conn, ["Catalog_КонтактныеЛица"], "Справочник «Контактные лица»");
        if (await unfRetail(conn)) {
          // Розница и УНФ: контактное лицо не подчинено контрагенту, связь — регистр сведений, которого в OData обычно
          // нет; видна только ссылка «Контактное лицо» в карточке контрагента (живая rtl, 17.12.2026).
          if (!makeMain)
            return fail(
              "В Рознице и УНФ контактное лицо связано с контрагентом регистром сведений, который не опубликован в " +
                "OData: без него лицо осталось бы ничьим. Создайте с makeMain=true — оно станет основным контактным " +
                "лицом контрагента. Ничего не создано.",
            );
          const ignored = [
            ...(lastName ? ["lastName"] : []),
            ...(firstName ? ["firstName"] : []),
            ...(position ? ["position"] : []),
          ];
          return createSubordinate(
            conn,
            set,
            clean({ Description: name }),
            confirm,
            {
              ownerSet: await resolveSet(conn, CATALOGS.counterparties, "Контрагенты"),
              ownerRef,
              field: "КонтактноеЛицо_Key",
            },
            ignored.length
              ? [`Не записано — у контактного лица Розницы и УНФ таких полей нет: ${ignored.join(", ")}.`]
              : [],
          );
        }
        const payload = clean({
          Description: name,
          Фамилия: lastName,
          Имя: firstName,
          Должность: position,
          ОбъектВладелец: ownerRef,
          ОбъектВладелец_Type: COUNTERPARTY_TYPE,
        });
        return createSubordinate(
          conn,
          set,
          payload,
          confirm,
          makeMain
            ? {
                ownerSet: await resolveSet(conn, CATALOGS.counterparties, "Контрагенты"),
                ownerRef,
                field: "ОсновноеКонтактноеЛицо_Key",
              }
            : undefined,
        );
      }),
  );

  server.registerTool(
    "write.entity.create_folder",
    {
      title: "Создать папку (группу) справочника",
      description:
        "Создаёт папку/группу в иерархическом справочнике 1С (по умолчанию — Контрагенты). " +
        "Опционально вкладывает в родительскую папку (parent — имя папки или Ref_Key). " +
        "В 1С «папки» = группы справочника; отдельных тегов в типовой Бухгалтерии нет. dry-run/confirm." +
        " " +
        "Группу контрагентов в Бухгалтерии с проверкой иерархии и контрольным чтением создаёт write.counterparty.create_group; этот инструмент — для других иерархических справочников, где есть группы. В Управлении торговлей — только Catalog_Номенклатура.",
      inputSchema: z.object({
        database: databaseField,
        entitySet: z
          .string()
          .default("Catalog_Контрагенты")
          .describe("Иерархический справочник (по умолчанию Catalog_Контрагенты)"),
        name: z.string().min(1).describe("Название папки"),
        parent: z.string().optional().describe("Родительская папка — имя или Ref_Key (для вложенности)"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, entitySet, name, parent, confirm }) =>
      guard("write.entity.create_folder", async () => {
        const conn = ctx.db(database);
        await requirePublished(conn, entitySet);
        const parentRef = await folderRefOf(conn, entitySet, parent);
        const payload = clean({ Description: name, IsFolder: true, Parent_Key: parentRef });
        return createOrPreview(conn, entitySet, payload, confirm);
      }),
  );

  server.registerTool(
    "write.entity.move_to_folder",
    {
      title: "Переместить объект в папку",
      description:
        "Переносит элемент или группу иерархического справочника в другую группу: заменяет родителя (Parent_Key), содержимое переносимой группы остаётся в ней. folder — Ref_Key или имя группы (по имени — где у справочника есть группы); пустой GUID — в корень. Отказ без записи, если новый родитель не найден, помечен на удаление, не группа или это сам объект либо его потомок. Для одного контрагента в Бухгалтерии с проверкой версии объекта есть write.counterparty.set_group. В Управлении торговлей — только Catalog_Номенклатура, и УТ 11.5 через OData перенос существующей позиции отвергает. По умолчанию предпросмотр (dry-run); перенос — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        entitySet: z
          .string()
          .default("Catalog_Контрагенты")
          .describe("Справочник (по умолчанию Catalog_Контрагенты)"),
        ref: z.string().trim().regex(GUID_RE, "Ref_Key (GUID)").describe("Ref_Key перемещаемого элемента"),
        folder: z.string().describe("Папка назначения — имя или Ref_Key"),
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, entitySet, ref, folder, confirm }) =>
      guard("write.entity.move_to_folder", async () => {
        const conn = ctx.db(database);
        await requirePublished(conn, entitySet);
        const parentRef = await folderRefOf(conn, entitySet, folder);
        const refusal = await parentMoveRefusal(conn, entitySet, ref, parentRef);
        if (refusal) return fail(refusal);
        return patchOrPreview(conn, entitySet, ref, { Parent_Key: parentRef }, confirm);
      }),
  );
}
