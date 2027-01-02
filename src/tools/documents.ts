import { noteUnknownRef } from "../odata/known-ref.js";
import { traits } from "./traits.js";
import { unfUserEmployees } from "../odata/item-sales.js";
import { namesOrGap } from "../odata/gaps.js";
import type { McpServer } from "@modelcontextprotocol/server";
import { resolveNames } from "../odata/accounting.js";
import { USERS } from "../odata/users.js";
import { RESPONSIBLE_FIELDS } from "../odata/responsible-context.js";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import { ok, guard, offsetField, pageOf, databaseField, organizationField } from "./_shared.js";
import { ANALYTICS_PAGE } from "../odata/aggregate.js";
import { fetchAll } from "../odata/pagination.js";
import { and, cmp, contains, odataGuid, odataString, or, buildQuery } from "../odata/query.js";
import { DOC_FIELDS, DOCUMENTS, UNF_DOCUMENTS, UNF_ONLY_EXPLICIT, resolveEntity } from "../config/mapping.js";
import { unfRetail } from "../odata/configuration.js";
import { InputError } from "../errors.js";
import { resolveOrganization } from "../odata/orgs.js";
import { requirePublished } from "../odata/publication.js";
import {
  matchesIncomingNumber,
  matchesOwnNumber,
  parseNumberQuery,
  type NumberQuery,
} from "../odata/doc-number.js";
import type { DocumentSummary } from "../types/domain.js";
import type { ODataEntity } from "../types/odata.js";
import {
  POLY_COUNTERPARTY,
  POLY_NOT_COUNTERPARTY_NOTE,
  POLY_REJECTED_NOTE,
  isCounterparty,
  polyCounterpartyFilter,
  rejectedByOneC,
  type PolyMode,
} from "../odata/poly-counterparty.js";
import { searchDocumentsResultSchema, odataEntitySchema } from "../schemas/output.js";
import { readableFields } from "./binary-fields.js";
import { addPageNames, compactDocument, documentRefs, type DocumentRefs } from "./document-names.js";

// Деньги складываются в целых копейках.
const toCents = (v: number): number => Math.round(v * 100);
const fromCents = (c: number): number => Math.round(c) / 100;

/** Входящий номер — номер документа контрагента (накладной поставщика, платёжки покупателя). */
const INCOMING_NUMBER = "НомерВходящегоДокумента";

/**
 * Виды документов простыми словами — чтобы не угадывать технические имена. Без вида и без
 * entitySet поиск идёт по всем видам отсюда (основные документы БП 3.0, а не все 160+ типов базы).
 */
const KINDS = {
  sales: ["sales", "servicesAct"],
  customer_invoices: ["customerInvoice"],
  purchases: ["purchases"],
  supplier_invoices: ["supplierInvoice"],
  bank: ["bankIn", "bankOut", "paymentOrder"],
  cash: ["cashIn", "cashOut", "cardPayment"],
  vat_invoices: ["issuedInvoice", "receivedInvoice"],
  warehouse: ["returnFromCustomer", "returnToSupplier", "transfer", "surplus", "writeoff", "inventory"],
  prices: ["priceSetting"],
  orders: ["customerOrder", "supplierOrder"],
  payment_requests: ["paymentRequest"],
} as const satisfies Record<string, ReadonlyArray<keyof typeof DOCUMENTS>>;
type Kind = keyof typeof KINDS;
const KIND_NAMES = Object.keys(KINDS) as [Kind, ...Kind[]];
/** Виды только по явному kind: поиск по всем видам без них стоит прежнее число запросов (норма держится тестом). */
const ONLY_EXPLICIT: ReadonlySet<Kind> = new Set<Kind>(["prices", "orders", "payment_requests"]);
/** Документы Управления торговлей внутри общих видов — тоже только по явному kind (та же норма запросов). */
const ONLY_EXPLICIT_NAMES: ReadonlySet<string> = new Set([
  "Document_ОприходованиеИзлишковТоваров",
  "Document_СписаниеНедостачТоваров",
  "Document_ПересчетТоваров",
]);

/** У регламентной операции проведения нет: на двух базах Бухгалтерии Posted=false и у выполненных. */
const ROUTINE_OPERATION = "Document_РегламентнаяОперация";
const ROUTINE_FIELDS = ["ВидОперации", "Состояние"] as const;

function routineState(r: ODataEntity): { operation?: string; state?: string } {
  const [operation, state] = ROUTINE_FIELDS.map((f) => (typeof r[f] === "string" ? r[f] : ""));
  return { ...(operation ? { operation } : {}), ...(state ? { state } : {}) };
}

function toSummary(r: ODataEntity, set: string): DocumentSummary {
  const incoming = typeof r[INCOMING_NUMBER] === "string" ? r[INCOMING_NUMBER].trim() : "";
  const responsible = RESPONSIBLE_FIELDS.map((f) => r[f]).find(
    (v): v is string => typeof v === "string" && !!v && !v.startsWith("00000000-0000-0000-0000-000000000000"),
  );
  return {
    ref: String(r[DOC_FIELDS.ref] ?? ""),
    type: set,
    entitySet: set,
    number: r[DOC_FIELDS.number] ? String(r[DOC_FIELDS.number]) : undefined,
    date: r[DOC_FIELDS.date] ? String(r[DOC_FIELDS.date]) : undefined,
    posted: typeof r[DOC_FIELDS.posted] === "boolean" ? (r[DOC_FIELDS.posted] as boolean) : undefined,
    deletionMark:
      typeof r[DOC_FIELDS.deletionMark] === "boolean" ? (r[DOC_FIELDS.deletionMark] as boolean) : undefined,
    amount: typeof r[DOC_FIELDS.amount] === "number" ? (r[DOC_FIELDS.amount] as number) : undefined,
    // Регламентная операция: выполнение показывает состояние, а не признак проведения.
    ...(set === ROUTINE_OPERATION ? routineState(r) : {}),
    ...(incoming ? { incomingNumber: incoming } : {}),
    ...(responsible ? { responsibleRef: responsible } : {}),
  };
}

interface SearchParams {
  from?: string | undefined;
  to?: string | undefined;
  orgKey?: string | undefined;
  counterpartyRef?: string | undefined;
  /** Ответственный или менеджер документа — пользователь 1С (1.1). */
  responsibleRef?: string | undefined;
  /** Розница и УНФ: сотрудники пользователя responsibleRef — по ним отбор (в документах ответственный — сотрудник). */
  responsibleRefs?: readonly string[] | undefined;
  postedOnly: boolean;
  /** Черновики: не проведён и не помечен на удаление. */
  unpostedOnly?: boolean | undefined;
  /** Прочитать все найденные, а не страницу: нужен итог. */
  totals?: boolean | undefined;
  minAmount?: number | undefined;
  maxAmount?: number | undefined;
  /** Подстрока назначения платежа (банк, касса) и комментария — на стороне 1С, без учёта регистра. */
  purposeContains?: string | undefined;
  commentContains?: string | undefined;
  /** Вид операции: ВидОперации (Бухгалтерия), иначе ХозяйственнаяОперация (Управление торговлей). */
  operationKind?: string | undefined;
  number?: NumberQuery | undefined;
  limit: number;
  /** Явно заданный тип без поля контрагента: искать без фильтра с пометкой (как было), а не пропускать. */
  ignoreMissingCounterparty?: boolean;
  /** Полиморфный «Контрагент»: отбор на сервере (cast) или на стороне коннектора. По умолчанию — на сервере. */
  polyMode?: PolyMode;
  /** Почему отбор по полиморфному полю на стороне коннектора — в counterpartyNote. */
  polyNote?: string;
}

/** Ссылки контрагента и организации строки поиска — для названий; в ответ не выходят. */
const searchRefs = new WeakMap<object, DocumentRefs>();

/** Итог по одному типу: строки или причина, по которой фильтр к типу неприменим. */
type SetResult =
  | {
      set: string;
      rows: DocumentSummary[];
      capHit: boolean;
      /** Прочитаны не все найденные: rows.length — не итог. */
      more: boolean;
      counterpartyNote?: string;
      totals?: SetTotals;
      /** Отбор по полиморфному «Контрагент» прошёл на сервере (cast): пустой итог ещё нужно проверить. */
      polyServer?: boolean;
      /** Отбор по типизированному Контрагент_Key: найденное — тоже доказательство, что ссылка — контрагент. */
      typedCounterparty?: boolean;
    }
  | { set: string; skipped: string };

/** Валюта документа — чтобы не сложить рубли с долларами; в ответ не выходит. */
const CURRENCY_FIELDS = ["ВалютаДокумента_Key", "Валюта_Key", "ВалютаДенежныхСредств_Key"] as const;
const searchCurrency = new WeakMap<object, string>();

interface SetTotals {
  entitySet: string;
  documents: number;
  posted?: { documents: number; amount?: number };
  unposted?: { documents: number; amount?: number };
  deletionMarked?: number;
}

/**
 * Итог по виду документов — по всем найденным, а не по странице: иначе «сколько и на какую сумму» модель складывает из
 * сотен строк сама (замер 30.12.2026). Проведённые, черновики и помеченные — порознь; разные валюты не складываются.
 */
function totalsOf(set: string, rows: readonly DocumentSummary[], hasAmount: boolean): SetTotals {
  const alive = rows.filter((r) => !r.deletionMark);
  const oneCurrency = new Set(alive.map((r) => searchCurrency.get(r) ?? "")).size <= 1;
  const part = (list: readonly DocumentSummary[]) => ({
    documents: list.length,
    ...(hasAmount && oneCurrency
      ? { amount: fromCents(list.reduce((s, r) => s + toCents(r.amount ?? 0), 0)) }
      : {}),
  });
  const marked = rows.length - alive.length;
  // У регламентной операции признак проведения ничего не говорит: выполнена ли она, видно по state в строке.
  if (set === ROUTINE_OPERATION)
    return { entitySet: set, documents: rows.length, ...(marked ? { deletionMarked: marked } : {}) };
  const unposted = alive.filter((r) => r.posted === false);
  return {
    entitySet: set,
    documents: rows.length,
    posted: part(alive.filter((r) => r.posted !== false)),
    ...(unposted.length ? { unposted: part(unposted) } : {}),
    ...(marked ? { deletionMarked: marked } : {}),
  };
}

const PURPOSE_FIELD = "НазначениеПлатежа";
const COMMENT_FIELD = "Комментарий";
const OPERATION_FIELDS = ["ВидОперации", "ХозяйственнаяОперация"] as const;

async function searchSet(conn: Connection, set: string, p: SearchParams): Promise<SetResult> {
  const props = new Set(((await conn.getMetadata()).entities.get(set)?.properties ?? []).map((x) => x.name));
  // У перемещения, инвентаризации и др. нет СуммаДокумента — 1С на такой фильтр отвечает 400 (#45).
  // Молча пропустить фильтр нельзя: вернулись бы документы на любую сумму.
  if ((typeof p.minAmount === "number" || typeof p.maxAmount === "number") && !props.has(DOC_FIELDS.amount))
    return {
      set,
      skipped: `нет поля «${DOC_FIELDS.amount}» — фильтр по сумме (minAmount, maxAmount) неприменим`,
    };
  if (p.purposeContains && !props.has(PURPOSE_FIELD))
    return { set, skipped: "нет поля «Назначение платежа» — фильтр purposeContains неприменим" };
  if (p.commentContains && !props.has(COMMENT_FIELD))
    return { set, skipped: "нет поля «Комментарий» — фильтр commentContains неприменим" };
  const operationField = p.operationKind ? OPERATION_FIELDS.find((f) => props.has(f)) : undefined;
  if (p.operationKind && !operationField)
    return { set, skipped: "нет поля вида операции — фильтр operationKind неприменим" };
  if (p.orgKey && !props.has(DOC_FIELDS.organization))
    return { set, skipped: "нет поля организации — фильтр по организации неприменим" };
  // Ответственный: «Ответственный», иначе «Менеджер» (продажи и закупки УТ) — как при записи документа.
  const responsibleField = p.responsibleRef ? RESPONSIBLE_FIELDS.find((f) => props.has(f)) : undefined;
  if (p.responsibleRef && !responsibleField)
    return { set, skipped: "нет поля «Ответственный» или «Менеджер» — фильтр по ответственному неприменим" };

  // Контрагент бывает типизированным (Контрагент_Key) или полиморфным (Контрагент + Контрагент_Type): второй
  // 1С сравнивает только через cast, и он находит лишь контрагентов — см. poly-counterparty.ts.
  let cpServer: string | undefined;
  let cpClientRef: string | undefined;
  let counterpartyNote: string | undefined;
  let polyServer = false;
  let typedCounterparty = false;
  if (p.counterpartyRef) {
    if (props.has(DOC_FIELDS.counterparty)) {
      cpServer = cmp(DOC_FIELDS.counterparty, "eq", odataGuid(p.counterpartyRef));
      typedCounterparty = true;
    } else if (props.has(POLY_COUNTERPARTY) && p.polyMode !== "client") {
      cpServer = polyCounterpartyFilter(await conn.available(), p.counterpartyRef);
      polyServer = true;
    } else if (props.has(POLY_COUNTERPARTY)) {
      cpClientRef = p.counterpartyRef.replace(/[{}]/g, "").trim().toLowerCase();
      counterpartyNote =
        p.polyNote ??
        "Контрагент в этом документе хранится полиморфно — фильтр применён на стороне коннектора.";
    } else if (p.ignoreMissingCounterparty) {
      counterpartyNote =
        "ФИЛЬТР НЕ ПРИМЕНЁН: в ответе документы всех контрагентов. В этом типе документа нет поля контрагента — фильтр по контрагенту проигнорирован.";
    } else {
      return { set, skipped: "нет поля контрагента — фильтр по контрагенту неприменим" };
    }
  }

  // Номер: на сервере — грубый отбор подстрокой (1С сравнивает без регистра), точно — здесь.
  const hasIncoming = props.has(INCOMING_NUMBER);
  const q = p.number;
  const numberFilter = q
    ? or(
        q.digits !== undefined
          ? `endswith(${DOC_FIELDS.number}, ${odataString(q.digits)})`
          : contains(DOC_FIELDS.number, q.needle),
        hasIncoming ? contains(INCOMING_NUMBER, q.needle) : undefined,
      )
    : undefined;

  const filter = and(
    p.from ? cmp(DOC_FIELDS.date, "ge", `datetime'${p.from}T00:00:00'`) : undefined,
    p.to ? cmp(DOC_FIELDS.date, "le", `datetime'${p.to}T23:59:59'`) : undefined,
    p.orgKey ? cmp(DOC_FIELDS.organization, "eq", odataGuid(p.orgKey)) : undefined,
    responsibleField
      ? or(
          ...(p.responsibleRefs ?? [p.responsibleRef!]).map((r) => cmp(responsibleField, "eq", odataGuid(r))),
        )
      : undefined,
    cpServer,
    p.postedOnly ? cmp(DOC_FIELDS.posted, "eq", "true") : undefined,
    p.unpostedOnly
      ? and(cmp(DOC_FIELDS.posted, "eq", "false"), cmp(DOC_FIELDS.deletionMark, "eq", "false"))
      : undefined,
    typeof p.minAmount === "number" ? cmp(DOC_FIELDS.amount, "ge", String(p.minAmount)) : undefined,
    typeof p.maxAmount === "number" ? cmp(DOC_FIELDS.amount, "le", String(p.maxAmount)) : undefined,
    p.purposeContains ? contains(PURPOSE_FIELD, p.purposeContains) : undefined,
    p.commentContains ? contains(COMMENT_FIELD, p.commentContains) : undefined,
    operationField ? cmp(operationField, "eq", odataString(p.operationKind!)) : undefined,
    numberFilter,
  );
  // Только поля сводки: без табличных частей ответ 1С в разы меньше.
  const select = [
    DOC_FIELDS.ref,
    DOC_FIELDS.number,
    DOC_FIELDS.date,
    DOC_FIELDS.posted,
    DOC_FIELDS.deletionMark,
    DOC_FIELDS.amount,
    // Контрагент и организация — чтобы назвать их в строках (читаются названия только строк страницы).
    DOC_FIELDS.counterparty,
    DOC_FIELDS.organization,
    ...(cpClientRef || props.has(POLY_COUNTERPARTY) ? [POLY_COUNTERPARTY, `${POLY_COUNTERPARTY}_Type`] : []),
    INCOMING_NUMBER,
    ...CURRENCY_FIELDS.filter((f) => props.has(f)).slice(0, 1),
    ...(set === ROUTINE_OPERATION ? ROUTINE_FIELDS : []),
    // Ответственный документа — по схеме: «Ответственный», иначе «Менеджер» (1.1, имя — одним запросом на страницу).
    ...RESPONSIBLE_FIELDS.filter((f) => props.has(f)).slice(0, 1),
  ].filter((f) => props.has(f));

  // При клиентской фильтрации тянем больше строк (до maxRows), затем режем до limit.
  const clientSide = !!cpClientRef || !!q;
  const whole = clientSide || !!p.totals;
  let fetched;
  try {
    fetched = await fetchAll(
      conn.client,
      set,
      { select, filter: filter || undefined, orderby: `${DOC_FIELDS.date} desc` },
      // Отбор у себя: читаем весь период крупными страницами, иначе нужный документ может оказаться за лимитом.
      // Серверный cast — тоже крупными: каждая страница поиска перечитывает документы с начала, и по 100 строк у
      // контрагента с 1393 платежами выходило 139 запросов вместо прежних 45 (живой замер на БП 3.0, Scloud).
      whole || polyServer ? ANALYTICS_PAGE : conn.behavior.pageSize,
      whole ? conn.behavior.analyticsMaxRows : p.limit,
    );
  } catch (e) {
    // 1С не приняла cast — тот же вид прежним способом, а не пустой ответ или отказ.
    if (polyServer && rejectedByOneC(e))
      return searchSet(conn, set, { ...p, polyMode: "client", polyNote: POLY_REJECTED_NOTE });
    throw e;
  }
  const { rows, truncated } = fetched;
  const matched = rows.filter(
    (r) =>
      (!cpClientRef ||
        String(r[POLY_COUNTERPARTY] ?? "")
          .replace(/[{}]/g, "")
          .trim()
          .toLowerCase() === cpClientRef) &&
      (!q || matchesOwnNumber(r[DOC_FIELDS.number], q) || matchesIncomingNumber(r[INCOMING_NUMBER], q)),
  );
  const summaries = matched.map((r) => {
    const s = toSummary(r, set);
    const by = q ? (matchesOwnNumber(r[DOC_FIELDS.number], q) ? "number" : "incomingNumber") : undefined;
    const row = by ? { ...s, matchedBy: by } : s;
    searchRefs.set(row, documentRefs(r));
    const currency = CURRENCY_FIELDS.map((f) => r[f]).find((v) => typeof v === "string");
    if (currency) searchCurrency.set(row, currency as string);
    return row;
  });
  return {
    set,
    rows: summaries,
    // Лимит выборки важен только при отборе на стороне коннектора: иначе limit и есть размер страницы.
    capHit: whole && truncated,
    more: truncated,
    ...(truncated ? {} : { totals: totalsOf(set, summaries, props.has(DOC_FIELDS.amount)) }),
    ...(counterpartyNote ? { counterpartyNote } : {}),
    ...(polyServer ? { polyServer } : {}),
    ...(typedCounterparty ? { typedCounterparty } : {}),
  };
}

/**
 * Серверный отбор по полиморфному «Контрагент» находит только контрагентов. Если он ничего не нашёл ни в одном виде,
 * а ссылка не контрагент (физлицо, сотрудник), эти виды перечитываются прежним способом — одна проверка вместо
 * молчаливой потери платежей. Найдено серверным cast или по Контрагент_Key — ссылка точно контрагент, проверка не
 * нужна. Найденное после отката на отбор у себя (1С не приняла cast) не доказательство: там бывают и физлица —
 * ревью: при отказе cast в одном виде документы физлица в остальных видах терялись молча.
 */
async function recheckPoly(
  conn: Connection,
  results: Array<SetResult | { set: string; error: string }>,
  p: SearchParams,
  /** Один явно заданный вид: ошибка повторного чтения — как есть, со своим видом ошибки 1С. */
  rethrow = false,
): Promise<Array<SetResult | { set: string; error: string }>> {
  const found = results.filter((r): r is Extract<SetResult, { rows: unknown }> => "rows" in r);
  const proves = (r: (typeof found)[number]) => (r.polyServer || r.typedCounterparty) && r.rows.length > 0;
  if (!p.counterpartyRef || !found.some((r) => r.polyServer) || found.some(proves)) return results;
  if (await isCounterparty(conn, p.counterpartyRef)) return results;
  const out: Array<SetResult | { set: string; error: string }> = [];
  for (const r of results) {
    if (!("rows" in r) || !r.polyServer) {
      out.push(r);
      continue;
    }
    try {
      out.push(
        await searchSet(conn, r.set, { ...p, polyMode: "client", polyNote: POLY_NOT_COUNTERPARTY_NOTE }),
      );
    } catch (e) {
      if (rethrow) throw e;
      out.push({ set: r.set, error: e instanceof Error ? e.message : String(e) });
    }
  }
  return out;
}

export function registerDocumentTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.document.search_documents",
    {
      title: "Поиск документов",
      description:
        "Ищет документы по периоду, номеру, контрагенту, организации, статусу проведения, сумме (от и до), " +
        "части назначения платежа или комментария и виду операции. " +
        "Тип задаётся видом (kind: продажи, покупки, банк, касса…) или техническим именем entitySet из " +
        "list_entities; без обоих — по всем основным видам документов сразу («все документы за 10 сентября», " +
        "«документ №33»). number — номер как его называет человек: «33» находит 0000-000033, а также " +
        "входящий номер документа контрагента (накладной поставщика). Нумерация в 1С каждый год своя — " +
        "по одному номеру обычно несколько документов разных лет; уточняйте период. Редкие виды " +
        "(зарплата, регламентные операции) — только через entitySet. У регламентной операции posted=false и у " +
        "выполненной: смотрите state («Выполнено», «Пропущено») и operation. " +
        "Ответ постраничный: count и returned — строк на этой странице, а не всего, страница короче limit, если не помещается. " +
        "При nextOffset читайте дальше; truncated без nextOffset значит, что в видах из cappedSets выборка упёрлась в ODATA_ANALYTICS_MAX_ROWS " +
        "при отборе на стороне коннектора (контрагент, номер): сузьте период или укажите entitySet. totals — число и сумма всех найденных " +
        "документов по видам, проведённые и черновики порознь; если найденное не поместилось в limit, итога нет — задайте totals=true. " +
        "Итог продаж, закупок и денег с разбивкой — get_sales_breakdown, get_purchases_breakdown, get_payments_breakdown.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        entitySet: z
          .string()
          .optional()
          .describe("Техническое имя документа, напр. Document_РеализацияТоваровУслуг; не вместе с kind"),
        kind: z
          .enum(KIND_NAMES)
          .optional()
          .describe(
            "Вид документа: sales — реализации и акты, customer_invoices — счета покупателям, purchases — " +
              "поступления, supplier_invoices — счета поставщиков, bank — банк (поступления, списания, " +
              "платёжки), cash — касса и оплаты платёжной картой (ПКО, РКО, ОплатаПлатежнойКартой), vat_invoices — счета-фактуры, warehouse — складские (в УТ — и оприходование излишков, " +
              "списание недостач, пересчёт), prices — установки цен, orders — заказы клиентов и поставщикам, " +
              "payment_requests — заявки на расходование денег",
          ),
        number: z.string().optional().describe("Номер документа: «33», «№ 0000-000033», входящий «ГК-22537»"),
        from: z.string().optional().describe("Дата начала (YYYY-MM-DD)"),
        to: z.string().optional().describe("Дата конца (YYYY-MM-DD)"),
        counterpartyRef: z.string().optional().describe("Ref_Key контрагента для фильтра"),
        responsibleRef: z
          .string()
          .trim()
          .regex(
            /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/,
            "Ref_Key пользователя (GUID)",
          )
          .optional()
          .describe(
            "Ответственный документа — Ref_Key пользователя 1С (read.catalog.list_users): поле «Ответственный», где его нет — «Менеджер» (продажи и закупки УТ). Документы без этих полей пропускаются (skipped)",
          ),
        postedOnly: z.boolean().default(false).describe("Только проведённые документы"),
        unpostedOnly: z
          .boolean()
          .optional()
          .describe("Только непроведённые, без помеченных на удаление; не вместе с postedOnly"),
        totals: z
          .boolean()
          .optional()
          .describe(
            "true — прочитать все найденные документы и дать итог totals, даже если строк больше limit",
          ),
        minAmount: z.number().optional().describe("Минимальная сумма документа"),
        maxAmount: z.number().optional().describe("Максимальная сумма документа"),
        purposeContains: z
          .string()
          .trim()
          .min(1)
          .optional()
          .describe("Часть назначения платежа (банк, касса), без учёта регистра: «аренда», «счёт 12»"),
        commentContains: z.string().trim().min(1).optional().describe("Часть комментария документа"),
        operationKind: z
          .string()
          .trim()
          .min(1)
          .optional()
          .describe(
            "Вид операции как в 1С: ВидОперации в Бухгалтерии (ОплатаПокупателя, Товары, Услуги…), ХозяйственнаяОперация в " +
              "Управлении торговлей (РеализацияКлиенту…). Значения — в read.schema.describe_entity",
          ),
        limit: z.number().int().positive().max(500).default(50).describe("Сколько документов вернуть"),
        offset: offsetField,
      }),
      outputSchema: searchDocumentsResultSchema,
    },
    ({
      database,
      organization,
      entitySet,
      kind,
      number,
      from,
      to,
      counterpartyRef,
      responsibleRef,
      postedOnly,
      unpostedOnly,
      totals,
      minAmount,
      maxAmount,
      purposeContains,
      commentContains,
      operationKind,
      limit,
      offset,
    }) =>
      guard("read.document.search_documents", async () => {
        if (entitySet && kind) throw new InputError("Задайте либо entitySet, либо kind, не оба.");
        const conn = ctx.db(database);
        if (entitySet) await requirePublished(conn, entitySet);
        const available = await conn.available();
        if (postedOnly && unpostedOnly)
          throw new InputError("Задайте либо postedOnly, либо unpostedOnly, не оба.");
        if (entitySet === ROUTINE_OPERATION && (postedOnly || unpostedOnly))
          throw new InputError(
            "У регламентных операций признак проведения не означает выполнение (он не стоит и у выполненных): " +
              "уберите postedOnly и unpostedOnly и смотрите state в строках.",
          );
        const q = number === undefined ? undefined : parseNumberQuery(number);
        if (number !== undefined && !q) throw new InputError("Пустой номер документа.");
        const orgKey = organization ? (await resolveOrganization(conn, organization)).ref : undefined;
        const params: SearchParams = {
          from,
          to,
          orgKey,
          counterpartyRef,
          responsibleRef: responsibleRef?.replace(/[{}]/g, ""),
          ...(responsibleRef && (await unfRetail(conn))
            ? { responsibleRefs: await unfResponsibleEmployees(conn, responsibleRef.replace(/[{}]/g, "")) }
            : {}),
          postedOnly,
          unpostedOnly,
          totals,
          minAmount,
          maxAmount,
          purposeContains,
          commentContains,
          operationKind,
          number: q,
          // Строка сверх страницы показывает, что есть продолжение.
          limit: offset + limit + 1,
        };

        const checkRefs = async () => {
          await noteUnknownRef(conn, "payer", counterpartyRef);
          await noteUnknownRef(conn, "user", responsibleRef);
        };

        if (entitySet) {
          const one = { ...params, ignoreMissingCounterparty: true };
          const [r] = (await recheckPoly(conn, [await searchSet(conn, entitySet, one)], one, true)) as [
            SetResult,
          ];
          // Явно заданный тип: неприменимый фильтр — отказ, а не молчаливый пропуск.
          if ("skipped" in r)
            throw new InputError(
              `В документе ${entitySet} ${r.skipped}. Уберите фильтр; поля документа — в read.schema.describe_entity.`,
            );
          if (!r.rows.length) await checkRefs();
          const head = {
            ...(r.counterpartyNote ? { counterpartyFilter: r.counterpartyNote } : {}),
            ...(r.totals ? { totals: [r.totals] } : {}),
          };
          const sorted = r.rows.sort(byNumberMatchThenDate);
          // Названия — до расчёта размера страницы, только строкам, которые могут в неё войти.
          await addPageNames(conn, sorted, { offset, limit, head }, searchRefs);
          const { items, page, note } = pageOf(sorted, {
            offset,
            limit,
            head,
            capHit: r.capHit,
            unit: "документы",
          });
          return ok({
            ...head,
            ...page,
            count: items.length,
            rows: responsibleRef ? await withResponsibleNames(conn, items) : items,
            ...(r.capHit ? { cappedSets: [entitySet] } : {}),
            ...(note ? { note } : {}),
          });
        }

        // Розница и УНФ: свои документы, в виде — все опубликованные (чеки и отчёты о розничных продажах вместе).
        const unfSets = (await unfRetail(conn))
          ? (kind
              ? [...UNF_DOCUMENTS[kind]]
              : (Object.entries(UNF_DOCUMENTS) as Array<[Kind, readonly string[]]>)
                  .filter(([k]) => !ONLY_EXPLICIT.has(k))
                  .flatMap(([, v]) => v.filter((n) => !UNF_ONLY_EXPLICIT.has(n)))
            ).filter((n) => available.has(n))
          : undefined;
        const keys = kind
          ? KINDS[kind]
          : ((Object.entries(KINDS) as Array<[Kind, readonly (keyof typeof DOCUMENTS)[]]>)
              .filter(([k]) => !ONLY_EXPLICIT.has(k))
              .flatMap(([, v]) => v) as Array<keyof typeof DOCUMENTS>);
        const names = (k: keyof typeof DOCUMENTS) =>
          kind ? DOCUMENTS[k] : DOCUMENTS[k].filter((n) => !ONLY_EXPLICIT_NAMES.has(n));
        const sets =
          unfSets ??
          [...new Set(keys.map((k) => resolveEntity(names(k), available)))].filter((s): s is string => !!s);
        if (sets.length === 0)
          throw new InputError(
            kind
              ? `Документы вида ${kind} в этой базе не опубликованы в OData.`
              : "Основные документы в этой базе не опубликованы в OData.",
          );
        // Виды — по одному: облачная 1С (1cfresh) одновременные запросы не ускоряет, а тормозит —
        // замер на живой базе: 8 запросов подряд 7,5 с, одновременно 32 с.
        let results: Array<SetResult | { set: string; error: string }> = [];
        for (const set of sets) {
          try {
            results.push(await searchSet(conn, set, params));
          } catch (e) {
            results.push({ set, error: e instanceof Error ? e.message : String(e) });
          }
        }
        results = await recheckPoly(conn, results, params);
        const found = results.filter((r): r is Extract<SetResult, { rows: unknown }> => "rows" in r);
        const failed = results.filter((r): r is { set: string; error: string } => "error" in r);
        if (found.length === 0 && failed.length > 0)
          throw new InputError(`Поиск не удался ни по одному виду документов: ${failed[0]!.error}`);
        const merged = found.flatMap((r) => r.rows).sort(byNumberMatchThenDate);
        if (!merged.length) await checkRefs();
        // Как отобран контрагент в отдельных видах (откат серверного отбора, полиморфное поле) — в ответ, а не теряется.
        const cpNotes = [...new Set(found.flatMap((r) => (r.counterpartyNote ? [r.counterpartyNote] : [])))];
        const head = {
          ...(cpNotes.length ? { counterpartyFilter: cpNotes.join(" ") } : {}),
          searched: found.map((r) => ({
            entitySet: r.set,
            found: r.rows.length,
            // Прочитано ровно столько, сколько нужно странице: это не итог.
            ...(r.more ? { more: true } : {}),
          })),
          ...(found.some((r) => r.totals && r.rows.length)
            ? { totals: found.flatMap((r) => (r.totals && r.rows.length ? [r.totals] : [])) }
            : {}),
          ...(results.some((r) => "skipped" in r)
            ? {
                skipped: results
                  .filter((r): r is { set: string; skipped: string } => "skipped" in r)
                  .map((r) => ({ entitySet: r.set, reason: r.skipped })),
              }
            : {}),
          ...(failed.length ? { failed: failed.map((r) => ({ entitySet: r.set, error: r.error })) } : {}),
          scope: unfSets
            ? "Просмотрены основные виды документов (searched). Чеки ККМ — kind=sales; прочие типы — начисления, " +
              "операции, уведомления — ищутся через entitySet."
            : "Просмотрены основные виды документов (searched). Прочие типы — кассовые чеки, начисления, " +
              "операции, уведомления — ищутся через entitySet.",
        };
        await addPageNames(conn, merged, { offset, limit, head }, searchRefs);
        const { items, page, note } = pageOf(merged, {
          offset,
          limit,
          head,
          capHit: found.some((r) => r.capHit),
          unit: "документы",
        });
        const capped = found.filter((r) => r.capHit).map((r) => r.set);
        return ok({
          ...head,
          ...page,
          count: items.length,
          rows: responsibleRef ? await withResponsibleNames(conn, items) : items,
          ...(capped.length ? { cappedSets: capped } : {}),
          ...(note ? { note } : {}),
        });
      }),
  );

  server.registerTool(
    "read.document.get_document",
    {
      title: "Документ целиком",
      _meta: traits({ continuation: "тот же вызов с table=«имя списка» и offset" }),
      description:
        "Возвращает документ по типу и Ref_Key со всеми полями, включая табличные части. " +
        "Ref_Key берётся из search_documents или истории взаиморасчётов. compact=true — без пустых значений и " +
        "служебных ключей, с названиями рядом со ссылками (Контрагент_Название, Номенклатура_Название…): так короче " +
        "и понятнее; без него — сущность 1С как есть. У Document_РегламентнаяОперация выполнение показывает " +
        "Состояние, а не Posted. Двоичные поля («…_Base64Data») не возвращаются, их имена — в omittedBinary; поля с паролями и токенами — никогда, имена в omittedSecret. " +
        "Длинная табличная часть не помещается в ответ целиком: самая длинная срезана — её имя в listField, " +
        "продолжение в nextOffset; у остальных срезанных — nextOffset в truncatedLists. Дочитывайте тем же вызовом " +
        "с table=<имя табличной части> и offset=nextOffset (без table offset — отказ).",
      inputSchema: z.object({
        database: databaseField,
        entitySet: z.string().describe("Имя документа, напр. Document_РеализацияТоваровУслуг"),
        ref: z.string().describe("Ref_Key документа (GUID)"),
        compact: z
          .boolean()
          .optional()
          .describe(
            "true — без пустых значений, с названиями рядом со ссылками; по умолчанию — сущность 1С как есть",
          ),
        includeBinary: z
          .boolean()
          .optional()
          .describe(
            "true — вернуть и двоичные поля («…_Base64Data»). Нужно программе, а не модели: они могут занимать " +
              "десятки тысяч знаков",
          ),
        table: z
          .string()
          .min(1)
          .max(100)
          .optional()
          .describe(
            "Только строки этой табличной части (напр. Товары) по страницам, без шапки: offset и limit. Имя — из " +
              "truncatedLists или из полей документа",
          ),
        offset: offsetField.describe("С какой строки табличной части table начать; значение из nextOffset"),
        limit: z
          .number()
          .int()
          .positive()
          .max(1000)
          .default(200)
          .describe("Сколько строк табличной части table вернуть (без table не действует)"),
      }),
      outputSchema: odataEntitySchema,
    },
    ({ database, entitySet, ref, compact, includeBinary, table, offset, limit }) =>
      guard("read.document.get_document", async () => {
        // offset — строка табличной части: без table документ отдаётся с начала, и клиент получил бы ту же страницу.
        if (offset > 0 && table === undefined)
          throw new InputError(
            "offset без table не действует: укажите table — имя табличной части из listField или truncatedLists " +
              "(напр. table=Товары) — и offset=nextOffset.",
          );
        const conn = ctx.db(database);
        await requirePublished(conn, entitySet);
        const path = `${entitySet}(guid'${ref.replace(/[{}']/g, "")}')${buildQuery({})}`;
        const entity = await conn.client.getEntity(path);
        const read = readableFields(entity, includeBinary);
        if (table !== undefined)
          return ok(await tablePage(conn, entitySet, ref, read.entity, { table, offset, limit, compact }));
        // Строки табличных частей — по LineNumber: срез длинного ответа оставляет первые, и продолжение по table и
        // offset (страница тоже по LineNumber) начинается ровно с первой срезанной.
        const ordered = byLineNumber(read.entity);
        const shown = compact ? await compactDocument(conn, ordered) : ordered;
        return ok({
          ...shown,
          ...(read.omitted.length ? { omittedBinary: read.omitted } : {}),
          ...(read.secret.length ? { omittedSecret: read.secret } : {}),
        });
      }),
  );
}

/**
 * Совпавшие по своему номеру — выше совпавших по входящему: «счёт №33» — это обычно свой номер, а
 * входящий «33» бывает у десятков банковских выписок. Внутри — новые сверху.
 */
/**
 * Имя ответственного у документов страницы — одним запросом к справочнику пользователей; сбой — без имён. Только при
 * отборе по ответственному: без него поиск делал бы лишний запрос к 1С на каждый вызов (норма запросов).
 */
async function withResponsibleNames(conn: Connection, rows: DocumentSummary[]): Promise<DocumentSummary[]> {
  const refs = [
    ...new Set(rows.flatMap((r) => (typeof r.responsibleRef === "string" ? [r.responsibleRef] : []))),
  ];
  // Розница и УНФ: ответственный документа — сотрудник.
  const catalog = (await unfRetail(conn)) ? "Catalog_Сотрудники" : USERS;
  if (!refs.length || !(await conn.available()).has(catalog)) return rows;
  const names = await namesOrGap("ответственные", resolveNames(conn, catalog, refs));
  return rows.map((r) => {
    const name = typeof r.responsibleRef === "string" ? names.get(r.responsibleRef) : undefined;
    return name ? { ...r, responsible: name } : r;
  });
}

function byNumberMatchThenDate(a: DocumentSummary, b: DocumentSummary): number {
  const rank = (d: DocumentSummary) => (d["matchedBy"] === "incomingNumber" ? 1 : 0);
  return rank(a) - rank(b) || String(b.date ?? "").localeCompare(String(a.date ?? ""));
}

/** Табличные части документа: массивы строк-объектов в сущности 1С (не omittedBinary — список имён). */
function tableNames(entity: Record<string, unknown>): string[] {
  return Object.keys(entity).filter((k) => {
    const v = entity[k];
    return (
      Array.isArray(v) && v.every((row) => typeof row === "object" && row !== null && !Array.isArray(row))
    );
  });
}

/**
 * Страница строк одной табличной части. Документ читается целиком (1С отдаёт табличные части только с ним или
 * отдельным набором, а не всякий набор опубликован), строки режутся здесь — по LineNumber, как в 1С.
 */
async function tablePage(
  conn: Connection,
  entitySet: string,
  ref: string,
  entity: Record<string, unknown>,
  o: { table: string; offset: number; limit: number; compact?: boolean | undefined },
): Promise<Record<string, unknown>> {
  const names = tableNames(entity);
  const name = names.find((n) => n.toLowerCase() === o.table.toLowerCase());
  if (!name)
    throw new InputError(
      `У документа нет табличной части «${o.table}». Есть: ${names.join(", ") || "нет табличных частей"}.`,
    );
  const rows = sortLines(entity[name] as Array<Record<string, unknown>>);
  const head = { database: conn.cfg.name, entitySet, ref, table: name, count: rows.length };
  const { items, page, note } = pageOf(rows, { offset: o.offset, limit: o.limit, head, unit: "строки" });
  const shown = o.compact
    ? ((await compactDocument(conn, { rows: items })) as { rows?: Array<Record<string, unknown>> }).rows
    : items;
  return { ...head, ...page, ...(note ? { note } : {}), rows: shown ?? [] };
}

const sortLines = (rows: Array<Record<string, unknown>>) =>
  rows.slice().sort((a, b) => Number(a["LineNumber"] ?? 0) - Number(b["LineNumber"] ?? 0));

/** Документ с табличными частями по LineNumber (1С обычно так и отдаёт; порядок важен для продолжения по offset). */
function byLineNumber(entity: Record<string, unknown>): Record<string, unknown> {
  const out = { ...entity };
  for (const name of tableNames(entity))
    out[name] = sortLines(entity[name] as Array<Record<string, unknown>>);
  return out;
}

/** Сотрудники пользователя для отбора по ответственному в Рознице и УНФ; нет сотрудника — отказ, а не тихий ноль. */
async function unfResponsibleEmployees(conn: Connection, ref: string): Promise<string[]> {
  const employees = await unfUserEmployees(conn, ref);
  if (!employees.length)
    throw new InputError(
      `В Рознице и УНФ ответственный документа — сотрудник, а у пользователя ${ref} сотрудника нет: в карточке пользователя ` +
        "не заполнено физическое лицо. Передайте Ref_Key сотрудника — он есть в responsibleRef найденных документов и в " +
        "byManager отчётов о продажах.",
    );
  return employees;
}
