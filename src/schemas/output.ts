/**
 * Zod-схемы structuredContent для outputSchema инструментов (см. src/tools/*.ts).
 *
 * Все схемы — единый плоский объект (.passthrough()), НЕ z.union()/дискриминированные
 * варианты: MCP SDK требует outputSchema.type === "object" на верхнем уровне (иначе
 * при вызове ломается с "Cannot read properties of undefined (reading '_zod')" —
 * проверено вживую). Ветки dry-run/confirmed одного инструмента поэтому описаны как
 * одна схема со всеми полями .optional() — каждая ветка использует своё подмножество.
 * .passthrough() — намеренно: лишнее (забытое здесь или добавленное позже) поле не
 * должно ронять вызов инструмента ошибкой валидации.
 */

import { z } from "zod";
import { TAX_REGIME_KEYS } from "../odata/tax-regime.js";

/** Справочник «Контрагенты» — единая форма для find_counterparty/get_counterparty. */
export const counterpartySchema = z
  .object({
    ref: z.string(),
    name: z.string(),
    code: z.string().optional(),
    inn: z.string().optional(),
    kpp: z.string().optional(),
    fullName: z.string().optional(),
    isFolder: z.boolean().optional(),
    parentRef: z.string().optional(),
    dataVersion: z.string().optional(),
    deletionMark: z.boolean().optional(),
  })
  .passthrough();

/** Сводка по документу (поиск/история взаиморасчётов). */
export const documentSummarySchema = z
  .object({
    ref: z.string(),
    type: z.string(),
    entitySet: z.string(),
    number: z.string().optional(),
    date: z.string().optional(),
    posted: z.boolean().optional(),
    deletionMark: z.boolean().optional(),
    organization: z.string().optional(),
    counterparty: z.string().optional(),
    amount: z.number().optional(),
    responsibleRef: z.string().optional(),
    responsible: z.string().optional(),
    /** Только у регламентных операций: вид операции и состояние выполнения. */
    operation: z.string().optional(),
    state: z.string().optional(),
  })
  .passthrough();

/** Обёртка усечённого списка (withTruncationNote в _shared.ts). */
/** Договор контрагента (list_contracts). */
export const contractSchema = z
  .object({
    ref: z.string(),
    name: z.string(),
    number: z.string().optional(),
    date: z.string().optional(),
    kind: z.string().optional(),
    role: z.string().optional(),
    organization: z.string().optional(),
    organizationRef: z.string().optional(),
    currency: z.string().optional(),
    currencyRef: z.string().optional(),
    partnerRef: z.string().optional(),
    validTo: z.string().optional(),
    status: z.string().optional(),
    closed: z.boolean().optional(),
    deletionMark: z.boolean().optional(),
  })
  .passthrough();

export function truncatedList<T extends z.ZodTypeAny>(item: T) {
  return z
    .object({
      rows: z.array(item),
      count: z.number(),
      truncated: z.boolean(),
      note: z.string().optional(),
    })
    .passthrough();
}

/**
 * Динамическая сущность OData (get_document) — форма зависит от типа документа.
 * НЕ голый z.record(): такой schema на верхнем уровне outputSchema тоже ломает SDK
 * так же, как z.union() — "Cannot read properties of undefined (reading '_zod')"
 * (проверено вживую). z.object({}).passthrough() даёт корректный type:"object".
 */
export const odataEntitySchema = z.object({}).passthrough();

// ─── Запись: общие формы (createOrPreview/createSubordinate, patchOrPreview,
//     mark_for_deletion, post_document) — см. docs плана, все поля optional ───

/** create_* через createOrPreview()/createSubordinate(): dry-run ИЛИ created. */
export const createResultSchema = z
  .object({
    dryRun: z.boolean().optional(),
    database: z.string().optional(),
    writableBase: z.boolean().optional(),
    willCreate: z.string().optional(),
    payload: z.record(z.string(), z.unknown()).optional(),
    created: z.boolean().optional(),
    operationId: z.string().uuid().optional(),
    replayed: z.boolean().optional(),
    /** Исход прошлой попытки был неизвестен, объект найден по назначенной ссылке (1.1). */
    reconciled: z.boolean().optional(),
    /** Исход прошлой попытки был неизвестен, объекта не было — POST повторён с той же ссылкой (1.1). */
    retried: z.boolean().optional(),
    deletionMark: z.boolean().optional(),
    warning: z.string().optional(),
    entitySet: z.string().optional(),
    /** Ссылка объекта; в предпросмотре — назначенная будущему объекту (1.1). */
    ref: z.string().optional(),
    code: z.string().optional(),
    description: z.string().optional(),
    notes: z.array(z.string()).optional(),
    note: z.string().optional(),
  })
  .passthrough();

/** update_* через patchOrPreview(): dry-run ИЛИ updated. */
export const patchResultSchema = z
  .object({
    dryRun: z.boolean().optional(),
    database: z.string().optional(),
    willPatch: z.string().optional(),
    /** Версия объекта в предпросмотре: вернуть её в expectedDataVersion при подтверждении. */
    dataVersion: z.string().optional(),
    fields: z.record(z.string(), z.unknown()).optional(),
    updated: z.boolean().optional(),
    verified: z.boolean().optional(),
    readbackNote: z.string().optional(),
    operationId: z.string().uuid().optional(),
    replayed: z.boolean().optional(),
    entitySet: z.string().optional(),
    ref: z.string().optional(),
    description: z.string().optional(),
    notes: z.array(z.string()).optional(),
    note: z.string().optional(),
  })
  .passthrough();

/** write.entity.mark_for_deletion: свой вариант (без entitySet/description, есть deletionMark). */
export const markForDeletionResultSchema = z
  .object({
    dryRun: z.boolean().optional(),
    database: z.string().optional(),
    operationId: z.string().uuid().optional(),
    willPatch: z.string().optional(),
    payload: z.record(z.string(), z.unknown()).optional(),
    note: z.string().optional(),
    updated: z.boolean().optional(),
    ref: z.string().optional(),
    deletionMark: z.boolean().optional(),
  })
  .passthrough();

/** write.document.post_document: свой вариант (willCall/done/action). */
export const postDocumentResultSchema = z
  .object({
    dryRun: z.boolean().optional(),
    database: z.string().optional(),
    operationId: z.string().uuid().optional(),
    willCall: z.string().optional(),
    note: z.string().optional(),
    done: z.boolean().optional(),
    verified: z.boolean().optional(),
    verificationScope: z.enum(["document_state", "journal_receipt"]).optional(),
    accountingMovementsVerified: z.boolean().optional(),
    readbackFetched: z.boolean().optional(),
    readback: z.record(z.string(), z.unknown()).optional(),
    readbackNote: z.string().optional(),
    ref: z.string().optional(),
    action: z.string().optional(),
    postings: z
      .object({
        count: z.number(),
        debitTotal: z.number(),
        creditTotal: z.number(),
        byCorrespondence: z.array(z.record(z.string(), z.unknown())),
      })
      .optional(),
    postingsNote: z.string().optional(),
    movementsVerified: z.boolean().optional(),
    /** Пояснение, когда движения не сверялись: пересчёт товаров их не делает, статус перемещения неизвестен. */
    movementsNote: z.string().optional(),
    movements: z
      .object({
        /** Механизм цен — у документа цен; регистр — у складских документов УТ. */
        mechanism: z.string().optional(),
        register: z.string().optional(),
        expected: z.number().optional(),
        found: z.number(),
        mismatches: z.array(z.string()).optional(),
      })
      .passthrough()
      .optional(),
  })
  .passthrough();

// ─── Чтение: по одной bespoke-схеме на инструмент ───

export const dataFreshnessResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    asOf: z.string(),
    windowDays: z.number(),
    documents: z.array(
      z
        .object({
          entitySet: z.string(),
          title: z.string(),
          lastDate: z.string().nullable(),
          countInWindow: z.number(),
          unpostedInWindow: z.number(),
          futureDatedUntil: z.string().optional(),
        })
        .passthrough(),
    ),
    closing: z
      .array(z.object({ organization: z.string().optional(), lastClosedMonth: z.string() }))
      .optional(),
    scan: z.object({ elapsedMs: z.number() }).passthrough(),
  })
  .passthrough();

export const listDatabasesResultSchema = z
  .object({
    default: z.string().optional(),
    databases: z.array(
      z.object({ name: z.string(), label: z.string().optional(), isDefault: z.boolean() }).passthrough(),
    ),
  })
  .passthrough();

export const healthCheckResultSchema = z
  .object({
    status: z.string(),
    serverVersion: z.string(),
    database: z.string(),
    label: z.string().optional(),
    odataVersion: z.string().optional(),
    entityCount: z.number(),
    baseUrl: z.string().optional(),
    publication: z.string().optional(),
    login: z.string().optional(),
    organizations: z.array(z.object({ name: z.string(), inn: z.string().optional() })).optional(),
    passwordNotice: z.string().optional(),
    /** Настройки, которые, похоже, действуют не так, как задумано. */
    configWarnings: z.array(z.string()).optional(),
    /** Версия Node.js, поддержка которой заканчивается. */
    runtimeNotice: z.string().optional(),
    readOnly: z.boolean(),
    writeEnabled: z.boolean().optional(),
    allowedOnly: z.boolean().optional(),
    previewMaxAgeMinutes: z.number().optional(),
    regulatedCurrency: z.object({ code: z.string(), source: z.enum(["database", "global", "default"]) }),
    writeJournal: z
      .object({
        dir: z.string().optional(),
        writable: z.boolean(),
        uncertainOperations: z.number(),
        uncertainIds: z.array(z.string()).optional(),
        error: z.string().optional(),
        note: z.string(),
      })
      .optional(),
  })
  .passthrough();

export const listOrganizationsResultSchema = z
  .object({
    count: z.number(),
    organizations: z.array(
      z.object({ ref: z.string(), name: z.string(), inn: z.string().optional() }).passthrough(),
    ),
  })
  .passthrough();

export const listEntitiesResultSchema = z
  .object({
    database: z.string(),
    odataVersion: z.string().optional(),
    total: z.number(),
    countsByClass: z.record(z.string(), z.number()),
    offset: z.number(),
    returned: z.number(),
    truncated: z.boolean(),
    nextOffset: z.number().optional(),
    groups: z.record(
      z.string(),
      z.array(z.object({ entitySet: z.string(), name: z.string() }).passthrough()),
    ),
  })
  .passthrough();

export const describeEntityResultSchema = z
  .object({
    entitySet: z.string(),
    class: z.string(),
    keys: z.array(z.string()),
    fields: z.array(z.object({ name: z.string(), type: z.string(), nullable: z.boolean() }).passthrough()),
    relations: z.array(z.string()),
  })
  .passthrough();

/** read_register: строки регистра как есть. */
export const readRegisterResultSchema = z
  .object({
    database: z.string(),
    register: z.string(),
    matched: z.number(),
    offset: z.number(),
    returned: z.number(),
    truncated: z.boolean(),
    nextOffset: z.number().optional(),
    snapshot: z.string(),
    dataChanged: z.boolean().optional(),
    note: z.string(),
    rows: z.array(z.object({}).passthrough()),
  })
  .passthrough();

export const readCatalogResultSchema = readRegisterResultSchema
  .omit({ register: true })
  .extend({ catalog: z.string() });

/** get_customer_history/get_supplier_history: {counterparty, period} + спред truncatedList. */
export const counterpartyHistoryResultSchema = z
  .object({
    counterparty: z.string(),
    period: z.object({ from: z.string().optional(), to: z.string().optional() }).passthrough(),
    rows: z.array(documentSummarySchema),
    count: z.number(),
    truncated: z.boolean(),
    note: z.string().optional(),
  })
  .passthrough();

/** search_documents: спред truncatedList + опциональная заметка о клиентском фильтре контрагента. */
export const searchDocumentsResultSchema = z
  .object({
    rows: z.array(documentSummarySchema),
    count: z.number(),
    offset: z.number(),
    returned: z.number(),
    truncated: z.boolean(),
    nextOffset: z.number().optional(),
    note: z.string().optional(),
    counterpartyFilter: z.string().optional(),
  })
  .passthrough();

const scanSchema = z
  .object({
    documentsScanned: z.number().optional(),
    rowsScanned: z.number().optional(),
    windows: z.number().optional(),
    elapsedMs: z.number(),
  })
  .passthrough();

export const getSalesResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    period: z.object({ from: z.string(), to: z.string() }),
    total: z.number(),
    byDocument: z.record(z.string(), z.number()),
    scan: scanSchema,
  })
  .passthrough();

export const getCashflowResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    period: z.object({ from: z.string(), to: z.string() }),
    inflow: z.number(),
    outflow: z.number(),
    net: z.number(),
    byDocument: z.record(z.string(), z.number()),
    note: z.string().optional(),
    scan: scanSchema,
  })
  .passthrough();

export const getDebtorsResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    asOf: z.string().optional(),
    accounts: z.array(z.string()),
    totalReceivable: z.number(),
    count: z.number(),
    debtors: z.array(
      z.object({ counterparty: z.string(), ref: z.string(), amount: z.number() }).passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const getCreditorsResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    asOf: z.string().optional(),
    accounts: z.array(z.string()),
    totalPayable: z.number(),
    count: z.number(),
    creditors: z.array(
      z.object({ counterparty: z.string(), ref: z.string(), amount: z.number() }).passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const unpaidInvoicesResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    period: z.object({ from: z.string(), to: z.string() }),
    status: z.string(),
    count: z.number(),
    totalAmount: z.number(),
    totalPaid: z.number(),
    totalUnpaid: z.number(),
    otherCurrencies: z
      .array(z.object({ currency: z.string(), documents: z.number(), amount: z.number() }))
      .optional(),
    invoices: z.array(
      z
        .object({
          number: z.string(),
          date: z.string(),
          counterparty: z.string(),
          amount: z.number(),
          paid: z.number(),
          unpaid: z.number(),
          status: z.string(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const cashBalanceResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    asOf: z.string().optional(),
    accounts: z.array(z.string()),
    available: z.number(),
    special: z.number(),
    inTransit: z.number(),
    balances: z.array(z.object({ account: z.string(), kind: z.string(), amount: z.number() }).passthrough()),
    scan: scanSchema,
  })
  .passthrough();

export const monthCloseResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    month: z.string(),
    period: z.object({ from: z.string(), to: z.string() }),
    status: z.enum(["ok", "warnings", "errors"]),
    summary: z.object({
      errors: z.number(),
      warnings: z.number(),
      ok: z.number(),
      notApplicable: z.number(),
      skipped: z.number(),
    }),
    checks: z.array(
      z
        .object({
          id: z.string(),
          title: z.string(),
          status: z.enum(["ok", "warning", "error", "not_applicable", "skipped"]),
          message: z.string(),
          items: z.array(z.object({}).passthrough()).optional(),
          itemsMore: z.number().optional(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const accountCardResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    account: z.string(),
    period: z.object({ from: z.string(), to: z.string() }),
    openingBalance: z.number(),
    debitTurnover: z.number(),
    creditTurnover: z.number(),
    closingBalance: z.number(),
    consistent: z.boolean(),
    balanceTracked: z.boolean().optional(),
    count: z.number(),
    offset: z.number(),
    returned: z.number(),
    truncated: z.boolean(),
    nextOffset: z.number().optional(),
    snapshot: z.string().optional(),
    dataChanged: z.boolean().optional(),
    groups: z
      .array(z.object({ debit: z.number(), credit: z.number(), count: z.number() }).passthrough())
      .optional(),
    entries: z.array(z.object({ date: z.string(), balance: z.number() }).passthrough()),
    scan: scanSchema,
  })
  .passthrough();

export const balanceOriginResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    account: z.string(),
    asOf: z.string(),
    balance: z.number(),
    side: z.enum(["debit", "credit"]),
    method: z.enum(["documents", "movements", "none"]),
    since: z.string().optional(),
    count: z.number(),
    items: z.array(z.object({ date: z.string(), amount: z.number() }).passthrough()),
    scan: scanSchema,
  })
  .passthrough();

const favorSchema = z.object({
  amount: z.number(),
  inFavorOf: z.enum(["организации", "контрагента"]).nullable(),
});

export const reconciliationResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    counterparty: z.string(),
    counterpartyRef: z.string(),
    period: z.object({ from: z.string(), to: z.string() }),
    opening: favorSchema,
    debitTurnover: z.number(),
    creditTurnover: z.number(),
    closing: favorSchema,
    consistent: z.boolean(),
    count: z.number(),
    offset: z.number(),
    returned: z.number(),
    truncated: z.boolean(),
    nextOffset: z.number().optional(),
    lines: z.array(z.object({ date: z.string() }).passthrough()),
    byContract: z.array(z.object({ contract: z.string() }).passthrough()),
    scan: scanSchema,
  })
  .passthrough();

const warehouseFilterSchema = z
  .array(z.object({ ref: z.string(), name: z.string(), type: z.string().optional() }).passthrough())
  .optional();

export const listWarehousesResultSchema = z
  .object({
    database: z.string(),
    count: z.number(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          ref: z.string(),
          name: z.string(),
          type: z.string().optional(),
          path: z.string().optional(),
          isFolder: z.boolean(),
          deletionMark: z.boolean(),
          retailPriceType: z.string().optional(),
          retailPriceTypeRef: z.string().optional(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const getPricesResultSchema = z
  .object({
    database: z.string(),
    mechanism: z.enum(["legacy", "2.5", "bp", "unf"]),
    asOf: z.string().optional(),
    priceKinds: z.array(z.object({ name: z.string(), ref: z.string() }).passthrough()),
    count: z.number(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          item: z.string(),
          ref: z.string(),
          article: z.string().optional(),
          characteristic: z.string().optional(),
          characteristicRef: z.string().optional(),
          priceKind: z.string(),
          priceKindRef: z.string(),
          price: z.number(),
          since: z.string(),
          recorderRef: z.string().optional(),
          matchedGroupRef: z.string().optional(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

/** Хвост периода без себестоимости: get_sales_report и get_sales_register. */
const uncostedSalesSchema = z
  .object({
    from: z.string(),
    to: z.string(),
    revenue: z.number(),
    sharePercent: z.number(),
    reportSharePercent: z.number().optional(),
    complete: z.boolean(),
  })
  .passthrough()
  .optional();

const salesReportMetrics = {
  quantity: z.number(),
  revenue: z.number(),
  revenueExVat: z.number().optional(),
  cost: z.number().optional(),
  costExVat: z.number().optional(),
  margin: z.number().optional(),
  marginExVat: z.number().optional(),
  discount: z.number().optional(),
};

export const salesReportResultSchema = z
  .object({
    database: z.string(),
    configuration: z.enum(["trade", "accounting"]),
    from: z.string(),
    to: z.string(),
    groupBy: z.array(z.string()),
    period: z.string().optional(),
    organization: z.string().optional(),
    itemGroup: z
      .object({ name: z.string(), ref: z.string(), includesSubgroups: z.boolean() })
      .passthrough()
      .optional(),
    itemGroups: z
      .array(
        z
          .object({ name: z.string(), ref: z.string(), path: z.string(), includesSubgroups: z.boolean() })
          .passthrough(),
      )
      .optional(),
    ...salesReportMetrics,
    excluded: z.object(salesReportMetrics).passthrough().optional(),
    compare: z
      .object({
        from: z.string(),
        to: z.string(),
        ...salesReportMetrics,
        excluded: z.object(salesReportMetrics).passthrough().optional(),
      })
      .passthrough()
      .optional(),
    uncostedSales: uncostedSalesSchema,
    costReadiness: z
      .object({
        running: z.boolean().optional(),
        failed: z
          .array(
            z
              .object({
                month: z.string(),
                organization: z.string().optional(),
                organizationRef: z.string().optional(),
                finishedAt: z.string().optional(),
              })
              .passthrough(),
          )
          .optional(),
        failedCount: z.number().optional(),
        pendingDocuments: z.number().optional(),
        pendingMayIncludeLater: z.boolean().optional(),
        pendingFrom: z.string().optional(),
        pendingMonths: z.array(z.string()).optional(),
      })
      .passthrough()
      .optional(),
    count: z.number(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          ...salesReportMetrics,
          prev: z.object(salesReportMetrics).passthrough().nullable().optional(),
          growth: z.number().nullable().optional(),
          itemGroupPath: z.string().optional(),
          abcClass: z.enum(["A", "B", "C"]).optional(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

const purchasesReportMetrics = {
  quantity: z.number(),
  amount: z.number(),
  amountExVat: z.number().optional(),
  discount: z.number().optional(),
};

export const purchasesReportResultSchema = z
  .object({
    database: z.string(),
    configuration: z.literal("trade"),
    from: z.string(),
    to: z.string(),
    groupBy: z.array(z.string()),
    period: z.string().optional(),
    organization: z.string().optional(),
    itemGroup: z
      .object({ name: z.string(), ref: z.string(), includesSubgroups: z.boolean() })
      .passthrough()
      .optional(),
    itemGroups: z
      .array(
        z
          .object({ name: z.string(), ref: z.string(), path: z.string(), includesSubgroups: z.boolean() })
          .passthrough(),
      )
      .optional(),
    ...purchasesReportMetrics,
    excluded: z.object(purchasesReportMetrics).passthrough().optional(),
    compare: z
      .object({
        from: z.string(),
        to: z.string(),
        ...purchasesReportMetrics,
        excluded: z.object(purchasesReportMetrics).passthrough().optional(),
      })
      .passthrough()
      .optional(),
    count: z.number(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          ...purchasesReportMetrics,
          prev: z.object(purchasesReportMetrics).passthrough().nullable().optional(),
          growth: z.number().nullable().optional(),
          itemGroupPath: z.string().optional(),
          abcClass: z.enum(["A", "B", "C"]).optional(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const listUsersResultSchema = z
  .object({
    database: z.string(),
    query: z.string().optional(),
    missing: z.array(z.string()).optional(),
    count: z.number(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          ref: z.string(),
          name: z.string(),
          inactive: z.boolean(),
          service: z.boolean(),
          deletionMark: z.boolean(),
          department: z.string().optional(),
          departmentRef: z.string().optional(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const listItemsResultSchema = z
  .object({
    database: z.string(),
    itemGroups: z
      .array(
        z
          .object({ name: z.string(), ref: z.string(), path: z.string(), includesSubgroups: z.boolean() })
          .passthrough(),
      )
      .optional(),
    query: z.string().optional(),
    count: z.number(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          ref: z.string(),
          name: z.string(),
          article: z.string().optional(),
          code: z.string().optional(),
          groupRef: z.string().optional(),
          path: z.string().optional(),
          isFolder: z.boolean(),
          deletionMark: z.boolean(),
          characteristicsUsage: z.string().optional(),
          characteristics: z.array(z.object({ name: z.string(), ref: z.string() }).passthrough()).optional(),
          characteristicsMore: z.boolean().optional(),
          matchedGroupRef: z.string().optional(),
          barcodeMatches: z
            .array(
              z
                .object({
                  characteristicRef: z.string().optional(),
                  characteristic: z.string().optional(),
                  packageRef: z.string().optional(),
                })
                .passthrough(),
            )
            .optional(),
        })
        .passthrough(),
    ),
    barcode: z.string().optional(),
    scan: scanSchema,
  })
  .passthrough();

export const partnerSettlementsResultSchema = z
  .object({
    schedule: z
      .object({
        from: z.string(),
        to: z.string(),
        step: z.string(),
        overdue: z.number(),
        periods: z.array(
          z.object({ period: z.string(), from: z.string(), to: z.string(), debt: z.number() }),
        ),
        beyondHorizon: z.number(),
        noDueDate: z.number(),
      })
      .optional(),
    managerFilter: z
      .array(z.object({ ref: z.string(), name: z.string().nullable() }).passthrough())
      .optional(),
    byManager: z
      .array(
        z
          .object({
            manager: z.string().nullable(),
            managerRef: z.string().optional(),
            debt: z.number(),
            prepayment: z.number(),
            net: z.number(),
            overdue: z.number(),
          })
          .passthrough(),
      )
      .optional(),
    database: z.string(),
    side: z.enum(["clients", "suppliers"]),
    on: z.string(),
    asOf: z.string().optional(),
    organization: z.string().optional(),
    debt: z.number(),
    prepayment: z.number(),
    net: z.number(),
    overdue: z.number(),
    aging: z.object({
      notDue: z.number(),
      days1to30: z.number(),
      days31to90: z.number(),
      days91to180: z.number(),
      over180: z.number(),
      noDueDate: z.number(),
    }),
    count: z.number(),
    note: z.string().optional(),
    partners: z.array(
      z
        .object({
          partner: z.string().nullable(),
          partnerRef: z.string().optional(),
          debt: z.number(),
          prepayment: z.number(),
          net: z.number(),
          overdue: z.number(),
          maxOverdueDays: z.number().optional(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

const itemGroupsSchema = z
  .array(
    z
      .object({ name: z.string(), ref: z.string(), path: z.string(), includesSubgroups: z.boolean() })
      .passthrough(),
  )
  .optional();

export const getItemSalesResultSchema = z
  .object({
    database: z.string(),
    uncostedSales: uncostedSalesSchema,
    from: z.string(),
    to: z.string(),
    groupBy: z.string().optional(),
    cost: z.number().optional(),
    costExVat: z.number().optional(),
    margin: z.number().optional(),
    marginExVat: z.number().optional(),
    departmentFilter: z
      .array(z.object({ ref: z.string(), name: z.string().nullable() }).passthrough())
      .optional(),
    byDepartment: z
      .array(
        z
          .object({
            department: z.string().nullable(),
            departmentRef: z.string().optional(),
            quantity: z.number(),
            revenue: z.number(),
            revenueExVat: z.number(),
          })
          .passthrough(),
      )
      .optional(),
    managerFilter: z
      .array(z.object({ ref: z.string(), name: z.string().nullable() }).passthrough())
      .optional(),
    byManager: z
      .array(
        z
          .object({
            manager: z.string().nullable(),
            managerRef: z.string().optional(),
            quantity: z.number(),
            revenue: z.number(),
            revenueExVat: z.number(),
          })
          .passthrough(),
      )
      .optional(),
    warehouseFilter: warehouseFilterSchema,
    itemGroup: z.object({ name: z.string(), ref: z.string() }).passthrough().optional(),
    itemGroups: itemGroupsSchema,
    byGroup: z
      .array(
        z
          .object({
            name: z.string(),
            ref: z.string(),
            path: z.string(),
            positions: z.number(),
            quantity: z.number(),
            sold: z.number(),
            returns: z.number(),
            revenue: z.number(),
            revenueExVat: z.number(),
          })
          .passthrough(),
      )
      .optional(),
    query: z.string().optional(),
    otherSimilar: z
      .object({ count: z.number(), quantity: z.number(), examples: z.array(z.string()) })
      .passthrough()
      .optional(),
    excludedOwnOrganizations: z
      .object({
        quantity: z.number(),
        revenue: z.number(),
        revenueExVat: z.number(),
        counterparties: z.array(
          z.object({ ref: z.string(), name: z.string(), inn: z.string() }).passthrough(),
        ),
        organizationsWithoutInn: z.number().optional(),
      })
      .passthrough()
      .optional(),
    totalQuantity: z.number(),
    sold: z.number(),
    returns: z.number(),
    revenue: z.number(),
    revenueExVat: z.number(),
    count: z.number(),
    snapshot: z.string().optional(),
    dataChanged: z.boolean().optional(),
    byOperation: z
      .array(
        z
          .object({
            operation: z.string(),
            quantity: z.number(),
            sold: z.number(),
            returns: z.number(),
            revenue: z.number(),
            revenueExVat: z.number(),
          })
          .passthrough(),
      )
      .optional(),
    byWarehouse: z
      .array(
        z
          .object({
            warehouse: z.string().nullable(),
            warehouseRef: z.string().optional(),
            type: z.string().optional(),
            positions: z.number(),
            quantity: z.number(),
            revenue: z.number(),
          })
          .passthrough(),
      )
      .optional(),
    retailReports: z
      .object({
        warehouses: z.number(),
        latest: z.string().nullable(),
        completeThrough: z.string().nullable(),
        unknown: z.number().optional(),
      })
      .passthrough()
      .optional(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          item: z.string(),
          ref: z.string(),
          article: z.string().optional(),
          group: z.string().optional(),
          groupRef: z.string().optional(),
          characteristic: z.string().optional(),
          characteristicRef: z.string().optional(),
          matchedGroupRef: z.string().optional(),
          warehouse: z.string().optional(),
          warehouseRef: z.string().optional(),
          quantity: z.number(),
          sold: z.number(),
          returns: z.number(),
          revenue: z.number(),
          revenueExVat: z.number(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const getStockResultSchema = z
  .object({
    database: z.string(),
    asOf: z.string().optional(),
    groupBy: z.string().optional(),
    warehouseFilter: warehouseFilterSchema,
    itemGroup: z.object({ name: z.string(), ref: z.string() }).passthrough().optional(),
    itemGroups: itemGroupsSchema,
    byGroup: z
      .array(
        z
          .object({
            name: z.string(),
            ref: z.string(),
            path: z.string(),
            positions: z.number(),
            inStock: z.number(),
            toShip: z.number(),
            expected: z.number().optional(),
            inTransit: z.number().optional(),
            onOrder: z.number().optional(),
            onOrderOverdue: z.number().optional(),
            reserved: z.number().optional(),
            available: z.number().optional(),
          })
          .passthrough(),
      )
      .optional(),
    query: z.string().optional(),
    otherSimilar: z
      .object({ count: z.number(), inStock: z.number(), examples: z.array(z.string()) })
      .passthrough()
      .optional(),
    totalInStock: z.number(),
    totalToShip: z.number(),
    totalExpected: z.number().optional(),
    totalInTransit: z.number().optional(),
    totalOnOrder: z.number().optional(),
    totalOnOrderOverdue: z.number().optional(),
    totalReserved: z.number().optional(),
    totalAvailable: z.number().optional(),
    count: z.number(),
    snapshot: z.string().optional(),
    dataChanged: z.boolean().optional(),
    byWarehouse: z
      .array(
        z
          .object({
            warehouse: z.string().nullable(),
            warehouseRef: z.string().optional(),
            type: z.string().optional(),
            positions: z.number(),
            inStock: z.number(),
            toShip: z.number(),
            expected: z.number().optional(),
            inTransit: z.number().optional(),
            onOrder: z.number().optional(),
            onOrderOverdue: z.number().optional(),
            reserved: z.number().optional(),
            available: z.number().optional(),
          })
          .passthrough(),
      )
      .optional(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          item: z.string(),
          ref: z.string(),
          article: z.string().optional(),
          group: z.string().optional(),
          groupRef: z.string().optional(),
          characteristic: z.string().optional(),
          characteristicRef: z.string().optional(),
          matchedGroupRef: z.string().optional(),
          warehouse: z.string().optional(),
          warehouseRef: z.string().optional(),
          inStock: z.number(),
          expected: z.number().optional(),
          inTransit: z.number().optional(),
          onOrder: z.number().optional(),
          onOrderOverdue: z.number().optional(),
          reserved: z.number().optional(),
          available: z.number().optional(),
          expectedDate: z.string().optional(),
          toShip: z.number(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const commissionPendingResultSchema = z
  .object({
    database: z.string(),
    to: z.string().optional(),
    count: z.number(),
    totalAmount: z.number(),
    principals: z.array(
      z.object({
        principal: z.string(),
        principalRef: z.string().optional(),
        amount: z.number(),
        lines: z.number(),
        oldestSale: z.string().optional(),
      }),
    ),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          kind: z.enum(["services", "goods"]),
          principal: z.string(),
          item: z.string().optional(),
          itemRef: z.string().optional(),
          quantity: z.number().optional(),
          amount: z.number(),
          saleRef: z.string().optional(),
          saleNumber: z.string().optional(),
          saleDate: z.string().optional(),
          partial: z.boolean().optional(),
          agreementRef: z.string().optional(),
        })
        .passthrough(),
    ),
  })
  .passthrough();

export const dealsResultSchema = z
  .object({
    database: z.string(),
    today: z.string(),
    count: z.number(),
    totalAmount: z.number(),
    customer: z.string().optional(),
    customerRef: z.string().optional(),
    byStage: z.array(z.object({ stage: z.string(), count: z.number(), amount: z.number() })),
    history: z
      .array(
        z.object({
          stage: z.string(),
          stageRef: z.string(),
          from: z.string().optional(),
          to: z.string().optional(),
          days: z.number().optional(),
          result: z.string(),
        }),
      )
      .optional(),
    nextStages: z.array(z.object({ ref: z.string(), name: z.string() })).optional(),
    files: z.array(z.object({ name: z.string(), date: z.string().optional() })).optional(),
    ordersAmount: z.number().optional(),
    otherCurrencies: z
      .array(z.object({ currency: z.string(), documents: z.number(), amount: z.number() }))
      .optional(),
    orders: z
      .array(
        z.object({
          ref: z.string(),
          number: z.string(),
          date: z.string(),
          posted: z.boolean(),
          status: z.string(),
          amount: z.number(),
          currency: z.string().optional(),
          dealRef: z.string().optional(),
        }),
      )
      .optional(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          ref: z.string(),
          code: z.string(),
          name: z.string(),
          customer: z.string().optional(),
          customerRef: z.string().optional(),
          kind: z.string().optional(),
          status: z.string(),
          stage: z.string().optional(),
          stageRef: z.string().optional(),
          stageSince: z.string().optional(),
          daysOnStage: z.number().optional(),
          amount: z.number(),
          manager: z.string().optional(),
          managerRef: z.string().optional(),
          startDate: z.string().optional(),
          endDate: z.string().optional(),
          lossReason: z.string().optional(),
          comment: z.string().optional(),
        })
        .passthrough(),
    ),
  })
  .passthrough();

export const getOpenSupplierOrdersResultSchema = z
  .object({
    database: z.string(),
    today: z.string(),
    count: z.number(),
    orders: z.number(),
    totalOrdered: z.number(),
    totalNotReceived: z.number(),
    totalAmount: z.number(),
    totalOverdue: z.number(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          orderRef: z.string(),
          orderNumber: z.string(),
          orderDate: z.string().optional(),
          partner: z.string().optional(),
          partnerRef: z.string().optional(),
          counterpartyRef: z.string().optional(),
          item: z.string().optional(),
          itemRef: z.string().optional(),
          characteristic: z.string().optional(),
          characteristicRef: z.string().optional(),
          warehouse: z.string().optional(),
          warehouseRef: z.string().optional(),
          ordered: z.number(),
          notReceived: z.number(),
          amount: z.number(),
          expectedDate: z.string().optional(),
          overdue: z.boolean(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const getOpenCustomerOrdersResultSchema = z
  .object({
    database: z.string(),
    today: z.string(),
    count: z.number(),
    orders: z.number(),
    totalOrdered: z.number(),
    totalNotShipped: z.number(),
    totalAmount: z.number(),
    totalOverdue: z.number(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          orderRef: z.string(),
          orderNumber: z.string(),
          orderDate: z.string().optional(),
          partner: z.string().optional(),
          partnerRef: z.string().optional(),
          counterpartyRef: z.string().optional(),
          item: z.string().optional(),
          itemRef: z.string().optional(),
          characteristic: z.string().optional(),
          characteristicRef: z.string().optional(),
          warehouse: z.string().optional(),
          warehouseRef: z.string().optional(),
          ordered: z.number(),
          notShipped: z.number(),
          amount: z.number(),
          expectedDate: z.string().optional(),
          overdue: z.boolean(),
        })
        .passthrough(),
    ),
    scan: scanSchema,
  })
  .passthrough();

export const getLastPurchasePricesResultSchema = z
  .object({
    database: z.string(),
    from: z.string(),
    to: z.string().optional(),
    skippedZero: z.number(),
    note: z.string().optional(),
    items: z.array(
      z
        .object({
          item: z.string(),
          itemRef: z.string(),
          characteristic: z.string().optional(),
          characteristicRef: z.string().optional(),
          price: z.number(),
          priceExVat: z.number(),
          quantity: z.number(),
          date: z.string(),
          partner: z.string().optional(),
          partnerRef: z.string().optional(),
          documentRef: z.string(),
          documentType: z.string(),
          operation: z.string(),
        })
        .passthrough(),
    ),
    notFound: z.array(z.string()),
    scan: scanSchema,
  })
  .passthrough();

export const getInventoryResultSchema = z
  .object({
    byItemGroup: z
      .array(
        z
          .object({
            group: z.string().nullable(),
            groupRef: z.string().optional(),
            positions: z.number(),
            quantity: z.number(),
            amount: z.number(),
          })
          .passthrough(),
      )
      .optional(),
    database: z.string(),
    organization: z.string().optional(),
    asOf: z.string().optional(),
    accounts: z.array(z.string()),
    totalAmount: z.number(),
    count: z.number(),
    items: z.array(
      z
        .object({
          item: z.string(),
          ref: z.string(),
          article: z.string().optional(),
          group: z.string().optional(),
          groupRef: z.string().optional(),
          warehouse: z.string().optional(),
          warehouseRef: z.string().optional(),
          quantity: z.number(),
          amount: z.number(),
        })
        .passthrough(),
    ),
    groupBy: z.string().optional(),
    warehouseTracked: z.boolean().optional(),
    query: z.string().optional(),
    otherSimilar: z
      .object({ count: z.number(), amount: z.number(), examples: z.array(z.string()) })
      .passthrough()
      .optional(),
    itemGroup: z.object({ name: z.string(), ref: z.string() }).passthrough().optional(),
    withoutNomenclature: z.object({ quantity: z.number(), amount: z.number() }).passthrough().optional(),
    byWarehouse: z
      .array(
        z
          .object({
            warehouse: z.string().nullable(),
            warehouseRef: z.string().optional(),
            positions: z.number(),
            amount: z.number(),
          })
          .passthrough(),
      )
      .optional(),
    note: z.string().optional(),
    scan: scanSchema,
  })
  .passthrough();

/** Сальдо/обороты ОСВ в рублях (Dr/Cr раздельно, развёрнуто по аналитике). */
const turnoverSumsSchema = z
  .object({
    openingDebit: z.number(),
    openingCredit: z.number(),
    debitTurnover: z.number(),
    creditTurnover: z.number(),
    closingDebit: z.number(),
    closingCredit: z.number(),
  })
  .passthrough();

export const getAccountTurnoverResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    account: z.string(),
    period: z.object({ from: z.string(), to: z.string() }),
    openingDebit: z.number(),
    openingCredit: z.number(),
    debitTurnover: z.number(),
    creditTurnover: z.number(),
    closingDebit: z.number(),
    closingCredit: z.number(),
    openingNet: z.number().optional(),
    closingNet: z.number().optional(),
    consistent: z.boolean(),
    accounts: z.array(
      turnoverSumsSchema.extend({ code: z.string(), description: z.string(), ref: z.string() }).passthrough(),
    ),
    note: z.string().optional(),
    scan: scanSchema,
  })
  .passthrough();

const postingDimensionSchema = z
  .object({
    index: z.number(),
    type: z.string().optional(),
    ref: z.string().optional(),
    value: z.string().optional(),
  })
  .passthrough();

/** Сторона проводки (Дт или Кт); null — у стороны нет счёта (забалансовая проводка). */
const postingSideSchema = z
  .object({
    accountCode: z.string(),
    accountName: z.string(),
    accountRef: z.string(),
    dimensions: z.array(postingDimensionSchema).optional(),
    dimensionsStatus: z.enum(["present", "empty", "not_in_schema", "not_returned"]).optional(),
    divisionRef: z.string().optional(),
  })
  .passthrough()
  .nullable();

/** get_document_postings: проводки одного регистратора из регистра Хозрасчетный. */
export const getDocumentPostingsResultSchema = z
  .object({
    database: z.string(),
    document: z
      .object({
        entitySet: z.string(),
        ref: z.string(),
        number: z.string().optional(),
        date: z.string().optional(),
        posted: z.boolean().optional(),
        deletionMark: z.boolean().optional(),
        organization: z.string().optional(),
        organizationRef: z.string().optional(),
        operation: z.string().optional(),
        state: z.string().optional(),
        comment: z.string().optional(),
      })
      .passthrough(),
    postingsCount: z.number(),
    debitTotal: z.number(),
    creditTotal: z.number(),
    postings: z.array(
      z
        .object({
          period: z.string(),
          lineNumber: z.number().optional(),
          active: z.boolean().optional(),
          debit: postingSideSchema,
          credit: postingSideSchema,
          amount: z.number(),
          quantityDebit: z.number().optional(),
          quantityCredit: z.number().optional(),
          currencyAmountDebit: z.number().optional(),
          currencyAmountCredit: z.number().optional(),
          organizationRef: z.string().optional(),
          content: z.string().optional(),
        })
        .passthrough(),
    ),
    byCorrespondence: z.array(
      z
        .object({
          debitAccount: z.string().nullable(),
          creditAccount: z.string().nullable(),
          amount: z.number(),
          entries: z.number(),
        })
        .passthrough(),
    ),
    note: z.string().optional(),
    dimensionsNote: z.string().optional(),
    source: z.object({ entitySet: z.string(), filter: z.string() }).passthrough(),
    scan: scanSchema,
  })
  .passthrough();

/** read.audit.get_document_history — хронология документа (только доказуемое). */
const derivedTimestampSchema = z
  .object({
    value: z.string(),
    source: z.string(),
    confidence: z.enum(["verified", "derived", "uncertain"]),
    description: z.string().optional(),
  })
  .passthrough();

export const getDocumentHistoryResultSchema = z
  .object({
    database: z.string(),
    document: z
      .object({
        entitySet: z.string(),
        ref: z.string(),
        number: z.string().optional(),
        posted: z.boolean().optional(),
        deletionMark: z.boolean().optional(),
        organization: z.string().optional(),
        organizationRef: z.string().optional(),
        operation: z.string().optional(),
        state: z.string().optional(),
        dataVersion: z.string().optional(),
      })
      .passthrough(),
    timestamps: z
      .object({
        documentDate: z.string().optional(),
        refCreatedAt: derivedTimestampSchema.optional(),
        // executedAt / modifiedAt через стандартный OData недоступны — в ответе их нет.
      })
      .passthrough(),
    responsible: z
      .object({
        ref: z.string(),
        name: z.string().optional(),
        resolution: z.enum(["resolved", "not_found", "catalog_not_published", "lookup_failed"]),
        source: z.string(),
        detail: z.string().optional(),
      })
      .passthrough()
      .optional(),
    accountingMovements: z
      .object({
        status: z.enum(["exists", "none", "unsupported", "error"]),
        exists: z.boolean().optional(),
        source: z.string().optional(),
        filter: z.string().optional(),
        detail: z.string().optional(),
      })
      .passthrough(),
    evidence: z.array(
      z
        .object({
          sourceEntity: z.string(),
          sourceRef: z.string().optional(),
          sourceField: z.string(),
          timestamp: z.string().optional(),
          description: z.string(),
          details: z.record(z.string(), z.unknown()).optional(),
        })
        .passthrough(),
    ),
    limitations: z.array(z.string()),
    scan: scanSchema,
  })
  .passthrough();

const breakdownGroupSchema = z
  .object({
    label: z.string(),
    count: z.number(),
    sum: z.number(),
    inflow: z.number().optional(),
    outflow: z.number().optional(),
  })
  .passthrough();

/** get_payments_breakdown: приход/расход по виду операции/контрагенту/статье ДДС. */
export const paymentsBreakdownResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    period: z.object({ from: z.string(), to: z.string() }),
    direction: z.string(),
    filters: z.record(z.string(), z.unknown()),
    groupBy: z.string(),
    documents: z.number(),
    inflow: z.number(),
    outflow: z.number(),
    net: z.number(),
    groups: z.array(breakdownGroupSchema),
    scan: scanSchema,
  })
  .passthrough();

/** get_deal_history: хронология по сделке/договору. */
export const dealHistoryResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    period: z.object({ from: z.string().optional(), to: z.string().optional() }).optional(),
    filters: z.record(z.string(), z.unknown()),
    events: z.number(),
    inflow: z.number(),
    outflow: z.number(),
    net: z.number(),
    offset: z.number(),
    returned: z.number(),
    truncated: z.boolean(),
    nextOffset: z.number().optional(),
    items: z.array(
      z
        .object({
          date: z.string(),
          entitySet: z.string(),
          number: z.string().optional(),
          direction: z.string(),
          amount: z.number(),
          operation: z.string().optional(),
          counterparty: z.string().optional(),
          purpose: z.string().optional(),
        })
        .passthrough(),
    ),
    note: z.string().optional(),
    scan: scanSchema,
  })
  .passthrough();

/** get_taxes_paid: уплаченные налоги/взносы за период. */
export const taxesPaidResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    period: z.object({ from: z.string(), to: z.string() }),
    filters: z.record(z.string(), z.unknown()),
    groupBy: z.string(),
    documents: z.number(),
    total: z.number(),
    groups: z.array(breakdownGroupSchema),
    scan: scanSchema,
  })
  .passthrough();

/** get_sales_breakdown/get_purchases_breakdown: общий aggregate() в sales.ts. */
export const salesBreakdownResultSchema = z
  .object({
    database: z.string(),
    organization: z.string().optional(),
    period: z.object({ from: z.string(), to: z.string() }),
    filters: z.record(z.string(), z.unknown()),
    groupBy: z.string(),
    entitySet: z.string(),
    documents: z.number(),
    total: z.number(),
    groups: z.array(breakdownGroupSchema),
    scan: scanSchema,
  })
  .passthrough();

/** get_organization_card: реквизиты организации, почти все поля опциональны. */
export const organizationCardResultSchema = z
  .object({
    database: z.string(),
    ref: z.string(),
    name: z.string().optional(),
    fullName: z.string().optional(),
    shortName: z.string().optional(),
    legalType: z.string().optional(),
    inn: z.string().optional(),
    kpp: z.string().optional(),
    ogrn: z.string().optional(),
    registrationDate: z.string().optional(),
    okved: z.object({ code: z.string(), name: z.string().optional() }).passthrough().optional(),
    taxAuthority: z
      .object({ code: z.string().optional(), name: z.string().optional() })
      .passthrough()
      .optional(),
    contacts: z.array(z.object({ kind: z.string(), value: z.string() }).passthrough()).optional(),
    bankAccount: z
      .object({
        accountNumber: z.string().optional(),
        bank: z.object({ name: z.string(), bik: z.string() }).passthrough().optional(),
        currency: z.object({ name: z.string(), code: z.string() }).passthrough().optional(),
      })
      .passthrough()
      .optional(),
    director: z.object({ fullName: z.string() }).passthrough().optional(),
    accountant: z.object({ fullName: z.string() }).passthrough().optional(),
    /** Коды статистики, номера фондов и префикс: okpo, okopf, okfs, okato, sfr, pfr, fss, prefix. */
    codes: z.record(z.string(), z.string()).optional(),
    taxRegistration: z
      .object({
        ref: z.string(),
        kpp: z.string().optional(),
        oktmo: z.string().optional(),
        registeredOn: z.string().optional(),
      })
      .passthrough()
      .optional(),
    bankAccounts: z
      .array(
        z
          .object({
            ref: z.string(),
            label: z.string().optional(),
            accountNumber: z.string().optional(),
            bank: z.object({ name: z.string(), bik: z.string() }).passthrough().optional(),
            bankDetailsManual: z.literal(true).optional(),
            currency: z.object({ name: z.string(), code: z.string() }).passthrough().optional(),
            main: z.literal(true).optional(),
            closed: z.literal(true).optional(),
          })
          .passthrough(),
      )
      .optional(),
    responsiblePersons: z
      .array(
        z
          .object({
            ref: z.string(),
            role: z.string(),
            fullName: z.string().optional(),
            position: z.string().optional(),
            from: z.string().optional(),
            to: z.string().optional(),
          })
          .passthrough(),
      )
      .optional(),
    taxRegime: z
      .object({
        regimes: z.array(z.enum(TAX_REGIME_KEYS)),
        source: z.enum(["settings", "inferred"]),
        asOf: z.string(),
        system: z.string().optional(),
        ausn: z.literal(true).optional(),
        settingsFrom: z.string().optional(),
        calculatedFor: z.string().optional(),
        vatPayerOnUsn: z.boolean().optional(),
      })
      .passthrough()
      .optional(),
    notes: z.array(z.string()).optional(),
  })
  .passthrough();

const policySection = z
  .object({
    status: z.enum(["set", "not_set", "not_read"]),
    from: z.string().optional(),
    reason: z.string().optional(),
  })
  .passthrough();

/** get_accounting_policy: «не прочитано» и «не задано» различаются в status каждого раздела. */
export const accountingPolicyResultSchema = z
  .object({
    database: z.string(),
    asOf: z.string(),
    organizations: z.array(
      z
        .object({
          ref: z.string(),
          name: z.string(),
          taxRegime: organizationCardResultSchema.shape.taxRegime,
          taxRegimeNotes: z.array(z.string()).optional(),
          sections: z
            .object({
              usn: policySection,
              vat: policySection,
              vatOnUsn: policySection,
              profitTax: policySection,
              accounting: policySection,
              inventory: policySection,
            })
            .passthrough(),
        })
        .passthrough(),
    ),
    notes: z.array(z.string()),
  })
  .passthrough();

export const itemGroupAccountsResultSchema = z
  .object({
    database: z.string(),
    asOf: z.string(),
    groups: z.array(
      z
        .object({
          ref: z.string(),
          name: z.string(),
          accounts: z.array(
            z
              .object({
                accountKind: z.string(),
                account: z.string().optional(),
                accountRef: z.string().optional(),
                organization: z
                  .object({ ref: z.string(), name: z.string().optional() })
                  .passthrough()
                  .optional(),
                place: z
                  .object({ ref: z.string(), type: z.string(), name: z.string().optional() })
                  .passthrough()
                  .optional(),
                from: z.string(),
                longTerm: z.literal(true).optional(),
              })
              .passthrough(),
          ),
        })
        .passthrough(),
    ),
    withoutAccounts: z.array(z.object({ ref: z.string(), name: z.string() }).passthrough()),
    notes: z.array(z.string()),
  })
  .passthrough();

/** get_tax_calendar: суммы и сроки начисленного — из 1С, остальные сроки — из справочника, без сумм. */
export const taxCalendarResultSchema = z
  .object({
    database: z.string(),
    organization: z.object({ ref: z.string(), name: z.string() }).passthrough(),
    taxpayer: z.enum(["ip", "organization"]),
    from: z.string(),
    to: z.string(),
    regime: z
      .object({
        regimes: z.array(z.enum(TAX_REGIME_KEYS)),
        source: z.enum(["settings", "inferred", "user", "unknown"]),
        asOf: z.string(),
        system: z.string().optional(),
        ausn: z.literal(true).optional(),
        calculatedFor: z.string().optional(),
      })
      .passthrough(),
    items: z.array(
      z
        .object({
          kind: z.enum(["payment", "report", "notice"]),
          title: z.string(),
          due: z.string(),
          dueSource: z.enum(["1c", "law"]),
          lawDue: z.string().optional(),
          status: z.enum([
            "accrued",
            "not_accrued",
            "sent",
            "prepared",
            "not_found",
            "unknown",
            "not_required",
          ]),
          amount: z.number().optional(),
          account: z.string().optional(),
          periodEnd: z.string().optional(),
          basis: z.string().optional(),
          condition: z.string().optional(),
          reports: z
            .array(
              z
                .object({
                  signed: z.string().optional(),
                  sent: z.string().optional(),
                  corrective: z.boolean(),
                })
                .passthrough(),
            )
            .optional(),
          notices: z.array(z.object({ date: z.string(), amount: z.number() }).passthrough()).optional(),
          note: z.string().optional(),
        })
        .passthrough(),
    ),
    warnings: z.array(z.string()),
    notes: z.array(z.string()),
    missing: z.array(z.string()),
    rulesCoverage: z
      .object({ years: z.array(z.number()), missing: z.array(z.number()), checkedAt: z.string() })
      .passthrough(),
    notCovered: z.array(z.string()),
    vatThreshold: z
      .array(
        z
          .object({
            year: z.number(),
            through: z.string(),
            limit: z.number(),
            appliesTo: z.string(),
            basis: z.string(),
            incomeUsn: z.number(),
            incomePatent: z.number().optional(),
            income: z.number(),
            exceeded: z.boolean().optional(),
          })
          .passthrough(),
      )
      .optional(),
  })
  .passthrough();

/** write.operation.status: состояние операции создания и результат сверки с 1С. */
export const operationStatusSchema = z
  .object({
    operationId: z.string().uuid(),
    database: z.string().optional(),
    status: z.enum([
      "not_in_journal",
      "prepared",
      "succeeded",
      "rejected",
      "found_reconciled",
      "not_found",
      "not_applied",
      "unverifiable",
    ]),
    entitySet: z.string().optional(),
    ref: z.string().optional(),
    number: z.string().optional(),
    note: z.string().optional(),
    lastError: z.string().optional(),
    /** not_found у создания с назначенной ссылкой (1.1): повтор подтверждения с тем же operationId безопасен. */
    retrySafe: z.boolean().optional(),
    /** Запрос по операции ещё идёт в процессе коннектора: подождать и спросить снова. */
    inProgress: z.boolean().optional(),
  })
  .passthrough();
