import { noteUnknownRef } from "../odata/known-ref.js";
import { currencyField, currencySplit } from "../odata/doc-currency.js";
import { tradeAccounting, unfRetail } from "../odata/configuration.js";
import type { ODataEntity } from "../types/odata.js";
import type { McpServer } from "@modelcontextprotocol/server";
import {
  POLY_NOT_COUNTERPARTY_NOTE,
  POLY_REJECTED_NOTE,
  isCounterparty,
  polyCounterpartyFilter,
  rejectedByOneC,
} from "../odata/poly-counterparty.js";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import {
  ok,
  fail,
  guard,
  databaseField,
  organizationField,
  dateField,
  offsetField,
  pageOf,
  snapshotField,
} from "./_shared.js";
import { and, cmp, contains, odataGuid } from "../odata/query.js";
import { CATALOGS, DOC_FIELDS, DOCUMENTS, UNF_MONEY, resolveEntity } from "../config/mapping.js";
import { resolveOrganization } from "../odata/orgs.js";
import { resolveNames, num } from "../odata/accounting.js";
import { counterpartyRefsByKind, resolveCashflowItems } from "../odata/refilters.js";
import { TAX_PAYMENT_OPERATION, contractField, operationField } from "../odata/doc-fields.js";
import {
  collectDocuments,
  fetchAllForAggregation,
  emptyMeta,
  addMeta,
  type ScanMeta,
} from "../odata/aggregate.js";
import {
  paymentsBreakdownResultSchema,
  dealHistoryResultSchema,
  taxesPaidResultSchema,
} from "../schemas/output.js";

/** Вид операции «уплата налога» в расходе со счёта и из кассы Розницы и УНФ. */
const UNF_TAX_OPERATION = "Налоги";

/** Табличная часть денежного документа с договором и суммой по каждой строке (Розница, УНФ). */
const PAYMENT_ROWS = "РасшифровкаПлатежа";

/** Нормализует GUID-строку для сравнения: без скобок, нижний регистр. */
function normGuid(v: unknown): string {
  return v ? String(v).replace(/[{}]/g, "").trim().toLowerCase() : "";
}

// Деньги копим в ЦЕЛЫХ КОПЕЙКАХ (float-сложение тысяч сумм даёт дрейф) и делим в конце.
const toCents = (v: unknown): number => Math.round(num(v) * 100);
const fromCents = (c: number): number => Math.round(c) / 100;

/** Множество имён полей сущности из $metadata (для детекта полиморфных полей). */
async function propsOf(conn: Connection, set: string): Promise<Set<string>> {
  const meta = await conn.getMetadata();
  return new Set((meta.entities.get(set)?.properties ?? []).map((p) => p.name));
}

/**
 * Имя поля контрагента в документе: типизированное `Контрагент_Key` (голый guid — на сервере) или полиморфное
 * `Контрагент` (рядом Контрагент_Type): его 1С сравнивает только через cast, а cast находит лишь контрагентов —
 * см. poly-counterparty.ts.
 */
function counterpartyField(props: Set<string>): { field: string; serverFilterable: boolean } | undefined {
  if (props.has("Контрагент_Key")) return { field: "Контрагент_Key", serverFilterable: true };
  if (props.has("Контрагент")) return { field: "Контрагент", serverFilterable: false };
  return undefined;
}

/**
 * Поле статьи ДДС в шапке денежного документа: БП и УТ — СтатьяДвиженияДенежныхСредств_Key, Розница и УНФ — Статья_Key
 * (тот же справочник «Статьи движения денежных средств»).
 */
const CFI_FIELDS = ["СтатьяДвиженияДенежныхСредств_Key", "Статья_Key"] as const;
const cfiField = (props: Set<string>): string | undefined => CFI_FIELDS.find((f) => props.has(f));

/** OR-цепочка серверного фильтра по статьям ДДС (поле Edm.Guid — фильтруется). */
function cashflowItemFilter(refs: string[], field = "СтатьяДвиженияДенежныхСредств_Key"): string | undefined {
  if (refs.length === 0) return undefined;
  if (refs.length === 1) return cmp(field, "eq", odataGuid(refs[0]!));
  return `(${refs.map((r) => `${field} eq ${odataGuid(r)}`).join(" or ")})`;
}

const GROUP_BY = ["operation", "month", "counterparty", "cashflowItem", "total"] as const;
const CP_KIND = ["ИП", "ЮрЛицо", "ФизЛицо", "Нерезидент", "Госорган"] as const;

/** Сумма-копилка по ключу разбивки (суммы — в копейках). */
interface Bucket {
  key: string;
  count: number;
  cents: number;
  inCents: number;
  outCents: number;
}

/** УТ, КА, ERP: в обычной оплате договора нет, пустой ответ читался бы как «по договору не платили». */
const CONTRACT_VIA_SETTLEMENT_OBJECT =
  "В Управлении торговлей, КА и ERP обычная оплата связана с договором не напрямую, а через объект расчётов, поэтому по " +
  "договору её здесь не видно. Оплаты контрагента — read.analytics.get_payments_breakdown с counterpartyRef, долг — " +
  "read.analytics.get_partner_settlements.";

export function registerCashflowTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.analytics.get_payments_breakdown",
    {
      title: "Разбивка платежей за период",
      description:
        "Суммирует проведённые банковские и кассовые документы за период с разбивкой по выбранному " +
        "признаку (вид операции / месяц / контрагент / статья ДДС / итог). Фильтры: направление " +
        "(приход/расход), контрагент (Ref_Key), категория контрагента (ИП/ЮрЛицо/ФизЛицо/Нерезидент/" +
        "Госорган), статья ДДС (по коду/имени/Ref), подстрока в назначении платежа (напр. «аренда»), " +
        "вид операции. Отвечает на вопросы вроде «сколько процентов получили за год от такого-то банка», " +
        "«сколько заплатили ИП за год», «куда уходили деньги по статьям ДДС», «приход по месяцам». " +
        "Период — даты YYYY-MM-DD. Контрагент в банковских документах хранится полиморфно — фильтр " +
        "применяется на стороне коннектора; статья ДДС / назначение / период / организация — на сервере 1С. " +
        "Документ «Оплата платёжной картой» сюда не входит: это отражение в учёте, деньги приходят банковским поступлением; пустой ответ по контрагенту-покупателю не значит, что оплат нет (карточка 62). " +
        "Суммы — как зачислено: поступление, из которого банк удержал комиссию, показано за её вычетом. Отдельного поля " +
        "«карта или СБП» нет, различить можно только по формулировке банка в purposeContains. Оборот до комиссии и удержанную " +
        "комиссию по банкам и месяцам даёт read.accounting.get_account_card по счёту 57.03 с groupBy month, counterparty, " +
        "corrAccount: весь кредит — оборот, кредит с корреспонденцией 91.02 — комиссия. Комиссию, которую банк списывает " +
        "отдельным документом (обычно СБП), там не видно: она здесь, direction out, purposeContains с её формулировкой.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        from: dateField("Дата начала периода"),
        to: dateField("Дата конца периода"),
        direction: z
          .enum(["in", "out", "both"])
          .default("both")
          .describe("in — приход, out — расход, both — оба (по умолчанию)"),
        counterpartyRef: z.string().optional().describe("Ref_Key контрагента (из find_counterparty)"),
        counterpartyKind: z
          .enum(CP_KIND)
          .optional()
          .describe(
            "Категория контрагента: ИП, ЮрЛицо, ФизЛицо (без ИП), Нерезидент, Госорган. " +
              "Берётся из справочника по полям ЮридическоеФизическоеЛицо / ИндивидуальныйПредприниматель и т.п.",
          ),
        cashflowItem: z
          .string()
          .optional()
          .describe("Статья ДДС: код (напр. «00-000006»), часть наименования (напр. «Аренда») или Ref_Key"),
        purposeContains: z
          .string()
          .optional()
          .describe("Подстрока в назначении платежа (напр. «процент», «депозит», «аренда»)"),
        operationType: z
          .string()
          .optional()
          .describe("Точный вид операции (ВидОперации), напр. «ПрочееПоступление», «Депозит»"),
        groupBy: z
          .enum(GROUP_BY)
          .default("operation")
          .describe(
            "Разбивка: operation (вид операции), month (месяц), counterparty (контрагент), " +
              "cashflowItem (статья ДДС), total (без разбивки)",
          ),
      }),
      outputSchema: paymentsBreakdownResultSchema,
    },
    ({
      database,
      organization,
      from,
      to,
      direction,
      counterpartyRef,
      counterpartyKind,
      cashflowItem,
      purposeContains,
      operationType,
      groupBy,
    }) =>
      guard("read.analytics.get_payments_breakdown", async () => {
        const t0 = Date.now();
        if (from > to) return fail(`Период задан наоборот: from (${from}) позже to (${to}).`);
        const conn = ctx.db(database);
        const org = organization ? await resolveOrganization(conn, organization) : undefined;
        const available = await conn.available();

        const kindSet = counterpartyKind ? await counterpartyRefsByKind(conn, counterpartyKind) : undefined;
        const itemMatches = cashflowItem ? await resolveCashflowItems(conn, cashflowItem) : [];
        if (cashflowItem && itemMatches.length === 0) {
          return fail(`Статья ДДС «${cashflowItem}» не найдена в справочнике.`);
        }
        const itemRefs = itemMatches.map((m) => m.ref);

        const inKeys: string[] = [...DOCUMENTS.bankIn, ...DOCUMENTS.cashIn, ...UNF_MONEY.in];
        const outKeys: string[] = [...DOCUMENTS.bankOut, ...DOCUMENTS.cashOut, ...UNF_MONEY.out];
        const wantKeys: string[] =
          direction === "in" ? inKeys : direction === "out" ? outKeys : [...inKeys, ...outKeys];
        const inSets = new Set(inKeys);

        const cpRef = counterpartyRef ? normGuid(counterpartyRef) : undefined;
        const opType = operationType?.trim();

        // План по каждому опубликованному виду документа (без даты — её добавит collectDocuments).
        interface Plan {
          set: string;
          isIn: boolean;
          cp: ReturnType<typeof counterpartyField>;
          hasCfi: boolean;
          cfi: string | undefined;
          op: string | undefined;
          baseFilter: string | undefined;
          /** Отбор по полиморфному «Контрагент» на сервере (cast); false — на стороне коннектора, как раньше. */
          polyServer: boolean;
          currency: string | undefined;
          /** Тот же отбор без контрагента — для отбора на стороне коннектора. */
          clientFilter: string | undefined;
          select: string[];
        }
        const plans: Plan[] = [];
        for (const candidate of wantKeys) {
          const set = resolveEntity([candidate], available);
          if (!set) continue;
          const props = await propsOf(conn, set);
          const hasPurpose = props.has("НазначениеПлатежа");
          if (purposeContains && !hasPurpose) continue;
          const cfi = cfiField(props);
          const hasCfi = !!cfi;
          if (cashflowItem && !hasCfi) continue;
          const cp = counterpartyField(props);
          const op = operationField(props);

          const polyServer = !!cpRef && !!cp && !cp.serverFilterable;
          const filterWith = (cpClause: string | undefined) =>
            and(
              org ? cmp(DOC_FIELDS.organization, "eq", odataGuid(org.ref)) : undefined,
              cmp(DOC_FIELDS.posted, "eq", "true"),
              purposeContains && hasPurpose ? contains("НазначениеПлатежа", purposeContains) : undefined,
              cpClause,
              cfi ? cashflowItemFilter(itemRefs, cfi) : undefined,
            ) || undefined;
          const baseFilter = filterWith(
            cpRef && cp
              ? cp.serverFilterable
                ? cmp(cp.field, "eq", odataGuid(cpRef))
                : polyCounterpartyFilter(available, cpRef)
              : undefined,
          );
          const clientFilter = filterWith(undefined);

          const select: string[] = [DOC_FIELDS.date, DOC_FIELDS.amount];
          if (cp) select.push(cp.field);
          if (op) select.push(op);
          if (cfi) select.push(cfi);
          const currency = currencyField(props);
          if (currency) select.push(currency);

          plans.push({
            set,
            isIn: inSets.has(candidate),
            cp,
            hasCfi,
            cfi,
            op,
            baseFilter,
            polyServer,
            currency,
            clientFilter,
            select,
          });
        }
        if (plans.length === 0) {
          return fail("Банковские/кассовые документы не опубликованы в OData. Добавьте их в «Состав OData».");
        }

        const notes = new Set<string>();
        const collect = (p: Plan) =>
          collectDocuments(conn, p.set, {
            baseFilter: p.baseFilter,
            dateField: DOC_FIELDS.date,
            from,
            to,
            select: p.select,
          }).then((r) => ({ plan: p, rows: r.rows, meta: r.meta }));
        // Полиморфный «Контрагент» прежним способом: все документы периода, отбор на стороне коннектора.
        const asClient = (p: Plan, note: string) => {
          notes.add(note);
          return collect({ ...p, polyServer: false, baseFilter: p.clientFilter });
        };
        // Параллельная выборка по видам документов (авто-чанкинг + громкое переполнение внутри).
        let results = await Promise.all(
          plans.map((p) =>
            collect(p).catch((e: unknown) => {
              // 1С не приняла cast — этот вид прежним способом, а не отказ всего отчёта.
              if (p.polyServer && rejectedByOneC(e)) return asClient(p, POLY_REJECTED_NOTE);
              throw e;
            }),
          ),
        );
        // cast находит только контрагентов: пусто везде, а ссылка не контрагент (физлицо, сотрудник) — перечитать.
        // Доказательство «это контрагент» — только строки серверного отбора (cast или Контрагент_Key). Вид после отказа
        // cast читается целиком, его строки ничего не доказывают (ревью: при отказе в одном виде терялись РКО физлица).
        const proves = (r: (typeof results)[number]) =>
          (r.plan.polyServer || !!r.plan.cp?.serverFilterable) && r.rows.length > 0;
        if (
          cpRef &&
          results.some((r) => r.plan.polyServer) &&
          !results.some(proves) &&
          !(await isCounterparty(conn, cpRef))
        )
          results = await Promise.all(
            results.map((r) => (r.plan.polyServer ? asClient(r.plan, POLY_NOT_COUNTERPARTY_NOTE) : r)),
          );

        const buckets = new Map<string, Bucket>();
        const bump = (key: string, cents: number, isIn: boolean): void => {
          const b = buckets.get(key) ?? { key, count: 0, cents: 0, inCents: 0, outCents: 0 };
          b.count += 1;
          b.cents += cents;
          if (isIn) b.inCents += cents;
          else b.outCents += cents;
          buckets.set(key, b);
        };
        let inflowC = 0,
          outflowC = 0,
          docCount = 0,
          matched = 0;
        let meta: ScanMeta = emptyMeta();
        // Банк и касса порознь: «сколько пришло на расчётный счёт» из общего итога не видно.
        const byDocument = new Map<string, { documents: number; cents: number }>();
        const cpKeys = new Set<string>();
        const cfiKeys = new Set<string>();

        // Сначала отбор, потом валюты: чужая валюта в неподходящих строках итог не делит.
        const wanted = (plan: Plan, r: ODataEntity): boolean => {
          const cpNorm = plan.cp ? normGuid(r[plan.cp.field]) : "";
          if (cpRef && !(plan.cp?.serverFilterable || plan.polyServer) && cpNorm !== cpRef) return false;
          if (kindSet && (!cpNorm || !kindSet.has(cpNorm))) return false;
          return !opType || (plan.op ? String(r[plan.op] ?? "") : "") === opType;
        };
        const split = await currencySplit(
          conn,
          results.flatMap(({ plan, rows }) =>
            plan.currency ? rows.filter((r) => wanted(plan, r)).map((r) => r[plan.currency!]) : [],
          ),
        );
        for (const { plan, rows, meta: m } of results) {
          meta = addMeta(meta, m);
          for (const r of rows) {
            if (!wanted(plan, r)) continue;
            matched += 1;
            const cpNorm = plan.cp ? normGuid(r[plan.cp.field]) : "";
            const operation = plan.op ? String(r[plan.op] ?? "") : "";
            const cents = toCents(r[DOC_FIELDS.amount]);
            if (!split.main(plan.currency && r[plan.currency], { cents, isIn: plan.isIn })) continue;
            docCount += 1;
            if (plan.isIn) inflowC += cents;
            else outflowC += cents;
            const own = byDocument.get(plan.set) ?? { documents: 0, cents: 0 };
            byDocument.set(plan.set, { documents: own.documents + 1, cents: own.cents + cents });

            let key: string;
            if (groupBy === "operation") key = operation || "—";
            else if (groupBy === "month") key = String(r[DOC_FIELDS.date] ?? "").slice(0, 7);
            else if (groupBy === "counterparty") {
              key = cpNorm;
              if (key) cpKeys.add(key);
            } else if (groupBy === "cashflowItem") {
              key = String((plan.cfi && r[plan.cfi]) ?? "").toLowerCase();
              if (key) cfiKeys.add(key);
            } else key = "ИТОГО";
            bump(key, cents, plan.isIn);
          }
        }

        if (!matched) await noteUnknownRef(conn, "payer", counterpartyRef);
        const mixed = split.note();
        if (mixed) notes.add(mixed);

        const names = new Map<string, string>();
        if (groupBy === "counterparty" && cpKeys.size) {
          const cpSet = resolveEntity(CATALOGS.counterparties, available);
          if (cpSet) for (const [k, v] of await resolveNames(conn, cpSet, cpKeys)) names.set(normGuid(k), v);
        }
        if (groupBy === "cashflowItem" && cfiKeys.size) {
          const itemSet = resolveEntity(CATALOGS.cashflowItems, available);
          if (itemSet)
            for (const [k, v] of await resolveNames(conn, itemSet, cfiKeys)) names.set(normGuid(k), v);
        }

        const labelOf = (b: Bucket): string => {
          if (groupBy === "counterparty") return b.key ? (names.get(b.key) ?? b.key) : "Без контрагента";
          if (groupBy === "cashflowItem") return b.key ? (names.get(b.key) ?? b.key) : "Без статьи ДДС";
          return b.key || "—";
        };
        const groups = [...buckets.values()]
          .map((b) => ({
            label: labelOf(b),
            count: b.count,
            sum: fromCents(b.cents),
            ...(direction === "both" ? { inflow: fromCents(b.inCents), outflow: fromCents(b.outCents) } : {}),
          }))
          // Месяцы — по порядку: это ряд во времени, а не рейтинг.
          .sort((a, b) =>
            groupBy === "month"
              ? a.label.localeCompare(b.label)
              : b.sum - a.sum || a.label.localeCompare(b.label),
          );

        return ok({
          database: conn.cfg.name,
          organization: org?.name,
          period: { from, to },
          direction,
          filters: {
            ...(counterpartyRef ? { counterpartyRef } : {}),
            ...(counterpartyKind ? { counterpartyKind, counterpartyCount: kindSet?.size ?? 0 } : {}),
            ...(cashflowItem
              ? {
                  cashflowItem,
                  resolvedItems: itemMatches.map((m) => ({ code: m.code, name: m.name, ref: m.ref })),
                }
              : {}),
            ...(purposeContains ? { purposeContains } : {}),
            ...(operationType ? { operationType } : {}),
          },
          groupBy,
          ...(notes.size ? { note: [...notes].join(" ") } : {}),
          documents: docCount,
          inflow: fromCents(inflowC),
          outflow: fromCents(outflowC),
          net: fromCents(inflowC - outflowC),
          ...split.extra(),
          byDocument: Object.fromEntries(
            [...byDocument].map(([set, v]) => [set, { documents: v.documents, sum: fromCents(v.cents) }]),
          ),
          groups,
          scan: { documentsScanned: meta.rowsScanned, windows: meta.chunks, elapsedMs: Date.now() - t0 },
        });
      }),
  );

  // === Класс 5: история по сделке/договору ===
  server.registerTool(
    "read.analytics.get_deal_history",
    {
      title: "Движение денег по договору или коду сделки",
      description:
        "Хронология всех проведённых банковских и кассовых движений по конкретной сделке либо договору: " +
        "приход, расход, итоги и сальдо. Сделку можно задать кодом из назначения платежа (dealKey, " +
        "напр. «CB12812240037987» — банковский идентификатор депозита/займа/контракта в назначении) " +
        "или ссылкой на договор (contractRef, Ref_Key из find_counterparty + договор). Обязателен ровно " +
        "один из них. Период — опционально (без него — всё время). Сделки CRM, их этапы и суммы — read.crm.get_deals.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        dealKey: z
          .string()
          .optional()
          .describe(
            "Код сделки/контракта/документа в назначении платежа (напр. «CB12812240037987»). " +
              "Серверный фильтр substringof по НазначениеПлатежа.",
          ),
        contractRef: z
          .string()
          .optional()
          .describe("Ref_Key договора (для документов с ДоговорКонтрагента_Key)"),
        from: dateField("Дата начала").optional(),
        to: dateField("Дата конца").optional(),
        limit: z.number().int().positive().max(1000).default(200).describe("Сколько событий вернуть"),
        offset: offsetField,
        snapshot: snapshotField,
      }),
      outputSchema: dealHistoryResultSchema,
    },
    ({ database, organization, dealKey, contractRef, from, to, limit, offset, snapshot }) =>
      guard("read.analytics.get_deal_history", async () => {
        const t0 = Date.now();
        if (!dealKey && !contractRef) return fail("Укажите dealKey или contractRef.");
        if (dealKey && contractRef) return fail("dealKey и contractRef взаимоисключающие — оставьте один.");
        if (from && to && from > to) return fail(`Период задан наоборот: from (${from}) позже to (${to}).`);
        const conn = ctx.db(database);
        const org = organization ? await resolveOrganization(conn, organization) : undefined;
        const available = await conn.available();

        const allKeys: string[] = [
          ...DOCUMENTS.bankIn,
          ...DOCUMENTS.cashIn,
          ...DOCUMENTS.bankOut,
          ...DOCUMENTS.cashOut,
          ...UNF_MONEY.in,
          ...UNF_MONEY.out,
        ];
        const inSets = new Set<string>([...DOCUMENTS.bankIn, ...DOCUMENTS.cashIn, ...UNF_MONEY.in]);
        const contractSet = resolveEntity(CATALOGS.contracts, available);

        interface Plan {
          currency: string | undefined;
          set: string;
          isIn: boolean;
          cp: ReturnType<typeof counterpartyField>;
          op: string | undefined;
          filter: string | undefined;
          select: string[];
          /** Договор в строках «Расшифровки платежа» (Розница, УНФ): сумма события — сумма строк этого договора. */
          byRows: boolean;
        }
        const plans: Plan[] = [];
        for (const candidate of allKeys) {
          const set = resolveEntity([candidate], available);
          if (!set) continue;
          const props = await propsOf(conn, set);
          const hasPurpose = props.has("НазначениеПлатежа");
          const contract = contractField(props, contractSet);
          // Розница и УНФ: в шапке денежного документа договора нет — он в строках «Расшифровки платежа»; отбор
          // по строкам 1С выполняет сама (any, проверено на живой базе rtl).
          const byRows = !!contractRef && !contract && available.has(`${set}_${PAYMENT_ROWS}`);
          if (dealKey && !hasPurpose) continue;
          if (contractRef && !contract && !byRows) continue;
          const op = operationField(props);
          const cp = counterpartyField(props);
          // Отбор по строкам (any) 1С выполняет только один: вместе с любым другим условием — 500 «Ожидается выражение»
          // (живая rtl, 17.12.2026). Тогда проведённость, период и организация — в коде: документов договора немного.
          const filter = byRows
            ? `${PAYMENT_ROWS}/any(d: d/Договор_Key eq ${odataGuid(contractRef!)})`
            : and(
                cmp(DOC_FIELDS.posted, "eq", "true"),
                from ? cmp(DOC_FIELDS.date, "ge", `datetime'${from}T00:00:00'`) : undefined,
                to ? cmp(DOC_FIELDS.date, "le", `datetime'${to}T23:59:59'`) : undefined,
                org ? cmp(DOC_FIELDS.organization, "eq", odataGuid(org.ref)) : undefined,
                dealKey ? contains("НазначениеПлатежа", dealKey) : undefined,
                contractRef && contract ? contract.filter(contractRef) : undefined,
              ) || undefined;
          const select: string[] = [DOC_FIELDS.date, DOC_FIELDS.number, DOC_FIELDS.amount];
          if (byRows) select.push(DOC_FIELDS.posted, DOC_FIELDS.organization);
          if (op) select.push(op);
          if (hasPurpose) select.push("НазначениеПлатежа");
          if (cp) select.push(cp.field);
          if (byRows) select.push(PAYMENT_ROWS);
          const currency = currencyField(props);
          if (currency) select.push(currency);
          plans.push({ set, isIn: inSets.has(candidate), cp, op, filter, select, byRows, currency });
        }

        // Сделка/договор узкие по своей природе — одиночная выборка с громким переполнением.
        const results = await Promise.all(
          plans.map((p) =>
            fetchAllForAggregation(
              conn,
              p.set,
              { filter: p.filter, select: p.select, orderby: `${DOC_FIELDS.date} asc` },
              p.set,
            ).then((r) => ({ plan: p, rows: r.rows, meta: r.meta })),
          ),
        );

        interface Event {
          date: string;
          entitySet: string;
          number: string;
          cents: number;
          direction: "in" | "out";
          operation?: string;
          counterpartyRef?: string;
          purpose?: string;
          currency: unknown;
        }
        const events: Event[] = [];
        const cpKeys = new Set<string>();
        let meta: ScanMeta = emptyMeta();
        for (const { plan, rows, meta: m } of results) {
          meta = addMeta(meta, m);
          for (const r of rows) {
            if (plan.byRows) {
              const day = String(r[DOC_FIELDS.date] ?? "").slice(0, 10);
              if (r[DOC_FIELDS.posted] !== true) continue;
              if ((from && day < from) || (to && day > to)) continue;
              if (org && normGuid(r[DOC_FIELDS.organization]) !== normGuid(org.ref)) continue;
            }
            const cpVal = plan.cp ? normGuid(r[plan.cp.field]) : "";
            if (cpVal) cpKeys.add(cpVal);
            events.push({
              date: String(r[DOC_FIELDS.date] ?? ""),
              entitySet: plan.set,
              number: String(r[DOC_FIELDS.number] ?? ""),
              cents: plan.byRows
                ? ((r[PAYMENT_ROWS] as ODataEntity[] | undefined) ?? [])
                    .filter((row) => normGuid(row["Договор_Key"]) === normGuid(contractRef))
                    .reduce((t, row) => t + toCents(row["СуммаПлатежа"]), 0)
                : toCents(r[DOC_FIELDS.amount]),
              direction: plan.isIn ? "in" : "out",
              operation: plan.op && r[plan.op] ? String(r[plan.op]) : undefined,
              counterpartyRef: cpVal || undefined,
              purpose: r["НазначениеПлатежа"] ? String(r["НазначениеПлатежа"]) : undefined,
              currency: plan.currency && r[plan.currency],
            });
          }
        }

        if (!events.length) await noteUnknownRef(conn, "contract", contractRef);

        const cpNames = new Map<string, string>();
        if (cpKeys.size) {
          const cpSet = resolveEntity(CATALOGS.counterparties, available);
          if (cpSet)
            for (const [k, v] of await resolveNames(conn, cpSet, cpKeys)) cpNames.set(k.toLowerCase(), v);
        }

        events.sort(
          (a, b) =>
            a.date.localeCompare(b.date) ||
            a.entitySet.localeCompare(b.entitySet) ||
            String(a.number).localeCompare(String(b.number)),
        );
        const split = await currencySplit(
          conn,
          events.map((e) => e.currency),
        );
        const counted = events.filter((e) =>
          split.main(e.currency, { cents: e.cents, isIn: e.direction === "in" }),
        );
        const inflowC = counted.filter((e) => e.direction === "in").reduce((s, e) => s + e.cents, 0);
        const outflowC = counted.filter((e) => e.direction === "out").reduce((s, e) => s + e.cents, 0);
        const allItems = events.map((e) => ({
          date: e.date.slice(0, 10),
          entitySet: e.entitySet,
          number: e.number,
          direction: e.direction,
          amount: fromCents(e.cents),
          ...(split.label(e.currency) ? { currency: split.label(e.currency) } : {}),
          operation: e.operation,
          counterparty: e.counterpartyRef ? (cpNames.get(e.counterpartyRef) ?? e.counterpartyRef) : undefined,
          purpose: e.purpose,
        }));
        const head = {
          database: conn.cfg.name,
          organization: org?.name,
          ...(from || to ? { period: { from, to } } : {}),
          filters: { ...(dealKey ? { dealKey } : {}), ...(contractRef ? { contractRef } : {}) },
          events: events.length,
          inflow: fromCents(inflowC),
          outflow: fromCents(outflowC),
          net: fromCents(inflowC - outflowC),
          ...split.extra(),
        };
        const { items, page, note } = pageOf(allItems, {
          offset,
          limit,
          head,
          unit: "события",
          snapshot,
          tracksChanges: true,
        });
        return ok({
          ...head,
          ...page,
          items,
          ...(note || split.note()
            ? {
                note: [note && `${note} Итоги посчитаны по всем событиям.`, split.note()]
                  .filter(Boolean)
                  .join(" "),
              }
            : contractRef && !items.length && (await tradeAccounting(conn))
              ? { note: CONTRACT_VIA_SETTLEMENT_OBJECT }
              : {}),
          scan: { documentsScanned: meta.rowsScanned, windows: meta.chunks, elapsedMs: Date.now() - t0 },
        });
      }),
  );

  // === Класс 6: уплаченные налоги/взносы ===
  server.registerTool(
    "read.analytics.get_taxes_paid",
    {
      title: "Уплаченные налоги и взносы за период",
      description:
        "Сумма уплаченных налогов/страховых взносов за период: исходящие банковские списания с " +
        "ВидОперации=«ПеречислениеНалога» (это надёжный маркер уплаты налога в БП 3.0; покрывает " +
        "ЕНП, НДФЛ, страховые взносы, налог УСН/ПСН, налог на прибыль и т.п.). По умолчанию — итог; " +
        "разбивка по статье ДДС / месяцу / получателю (обычно ФНС/Казначейство) / итог. Параметр " +
        "cashflowItem уточняет конкретный вид налога (напр. «УСН», «Страховые», «НДФЛ», «ЕНП»). " +
        "Отвечает на вопросы вроде «сколько налогов мы заплатили в прошлом году», «сколько ушло " +
        "страховых взносов в квартал», «помесячная нагрузка по налогам». Период — даты YYYY-MM-DD.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        from: dateField("Дата начала периода"),
        to: dateField("Дата конца периода"),
        cashflowItem: z
          .string()
          .optional()
          .describe("Уточнить статью ДДС (напр. «УСН», «Страховые», «НДФЛ», «ЕНП», код «00-000010»)"),
        groupBy: z
          .enum(["cashflowItem", "month", "counterparty", "total"])
          .default("cashflowItem")
          .describe("Разбивка: cashflowItem (по налогу) / month / counterparty / total"),
      }),
      outputSchema: taxesPaidResultSchema,
    },
    ({ database, organization, from, to, cashflowItem, groupBy }) =>
      guard("read.analytics.get_taxes_paid", async () => {
        const t0 = Date.now();
        if (from > to) return fail(`Период задан наоборот: from (${from}) позже to (${to}).`);
        const conn = ctx.db(database);
        const org = organization ? await resolveOrganization(conn, organization) : undefined;
        const available = await conn.available();
        const itemMatches = cashflowItem ? await resolveCashflowItems(conn, cashflowItem) : [];
        if (cashflowItem && itemMatches.length === 0) return fail(`Статья ДДС «${cashflowItem}» не найдена.`);
        const itemRefs = itemMatches.map((m) => m.ref);

        interface Plan {
          currency: string | undefined;
          set: string;
          cp: ReturnType<typeof counterpartyField>;
          hasCfi: boolean;
          cfi: string | undefined;
          baseFilter: string | undefined;
          select: string[];
        }
        const plans: Plan[] = [];
        // Розница и УНФ: уплата налога — расход со счёта или из кассы с видом операции «Налоги»; платёжное поручение —
        // распоряжение банку, а не факт оплаты: его сумма повторилась бы в списании со счёта.
        const unf = await unfRetail(conn);
        const candidates = unf ? [...UNF_MONEY.out] : [...DOCUMENTS.bankOut];
        for (const candidate of candidates) {
          const set = resolveEntity([candidate], available);
          if (!set) continue;
          const props = await propsOf(conn, set);
          const op = operationField(props);
          if (!op) continue;
          const taxValue = unf ? UNF_TAX_OPERATION : TAX_PAYMENT_OPERATION[op];
          const cfi = cfiField(props);
          const hasCfi = !!cfi;
          if (cashflowItem && !hasCfi) continue;
          const cp = counterpartyField(props);
          const baseFilter =
            and(
              cmp(DOC_FIELDS.posted, "eq", "true"),
              org ? cmp(DOC_FIELDS.organization, "eq", odataGuid(org.ref)) : undefined,
              // КЛЮЧЕВОЙ маркер уплаты налога: в БП и УТ значение своё.
              cmp(op, "eq", `'${taxValue}'`),
              cfi ? cashflowItemFilter(itemRefs, cfi) : undefined,
            ) || undefined;
          const select: string[] = [DOC_FIELDS.date, DOC_FIELDS.amount];
          if (cfi) select.push(cfi);
          if (cp) select.push(cp.field);
          const currency = currencyField(props);
          if (currency) select.push(currency);
          plans.push({ set, cp, hasCfi, cfi, baseFilter, select, currency });
        }

        const results = await Promise.all(
          plans.map((p) =>
            collectDocuments(conn, p.set, {
              baseFilter: p.baseFilter,
              dateField: DOC_FIELDS.date,
              from,
              to,
              select: p.select,
            }).then((r) => ({ plan: p, rows: r.rows, meta: r.meta })),
          ),
        );

        const buckets = new Map<string, Bucket>();
        const bump = (key: string, cents: number): void => {
          const b = buckets.get(key) ?? { key, count: 0, cents: 0, inCents: 0, outCents: 0 };
          b.count += 1;
          b.cents += cents;
          buckets.set(key, b);
        };
        let totalC = 0,
          docCount = 0;
        let meta: ScanMeta = emptyMeta();
        const cfiKeys = new Set<string>();
        const cpKeys = new Set<string>();
        const split = await currencySplit(
          conn,
          results.flatMap(({ plan, rows }) => (plan.currency ? rows.map((r) => r[plan.currency!]) : [])),
        );
        for (const { plan, rows, meta: m } of results) {
          meta = addMeta(meta, m);
          for (const r of rows) {
            const cents = toCents(r[DOC_FIELDS.amount]);
            if (!split.main(plan.currency && r[plan.currency], { cents, isIn: false })) continue;
            totalC += cents;
            docCount += 1;
            const cfi = plan.cfi ? String(r[plan.cfi] ?? "").toLowerCase() : "";
            const cpVal = plan.cp ? normGuid(r[plan.cp.field]) : "";
            if (cfi) cfiKeys.add(cfi);
            if (cpVal) cpKeys.add(cpVal);
            let key: string;
            if (groupBy === "cashflowItem") key = cfi;
            else if (groupBy === "month") key = String(r[DOC_FIELDS.date] ?? "").slice(0, 7);
            else if (groupBy === "counterparty") key = cpVal;
            else key = "ИТОГО";
            bump(key, cents);
          }
        }

        const names = new Map<string, string>();
        if (groupBy === "cashflowItem" && cfiKeys.size) {
          const itemSet = resolveEntity(CATALOGS.cashflowItems, available);
          if (itemSet)
            for (const [k, v] of await resolveNames(conn, itemSet, cfiKeys)) names.set(k.toLowerCase(), v);
        }
        if (groupBy === "counterparty" && cpKeys.size) {
          const cpSet = resolveEntity(CATALOGS.counterparties, available);
          if (cpSet)
            for (const [k, v] of await resolveNames(conn, cpSet, cpKeys)) names.set(k.toLowerCase(), v);
        }

        const labelOf = (b: Bucket): string => {
          if (groupBy === "cashflowItem") return b.key ? (names.get(b.key) ?? b.key) : "Без статьи ДДС";
          if (groupBy === "counterparty") return b.key ? (names.get(b.key) ?? b.key) : "Без контрагента";
          return b.key || "—";
        };
        const groups = [...buckets.values()]
          .map((b) => ({ label: labelOf(b), count: b.count, sum: fromCents(b.cents) }))
          .sort((a, b) => b.sum - a.sum || a.label.localeCompare(b.label));

        return ok({
          database: conn.cfg.name,
          organization: org?.name,
          period: { from, to },
          filters: {
            ...(cashflowItem
              ? {
                  cashflowItem,
                  resolvedItems: itemMatches.map((m) => ({ code: m.code, name: m.name, ref: m.ref })),
                }
              : {}),
          },
          groupBy,
          documents: docCount,
          total: fromCents(totalC),
          ...split.extra(true),
          ...(unf && !split.note()
            ? {}
            : {
                note: [
                  split.note(),
                  !unf &&
                    "Считаются списания со счёта; платёжные поручения — распоряжения банку, в сумму не входят.",
                ]
                  .filter(Boolean)
                  .join(" "),
              }),
          groups,
          scan: { documentsScanned: meta.rowsScanned, windows: meta.chunks, elapsedMs: Date.now() - t0 },
        });
      }),
  );
}
