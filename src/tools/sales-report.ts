import { traits } from "./traits.js";
import { unfRetail } from "../odata/configuration.js";
import { namesOrGap } from "../odata/gaps.js";
import { unfEmployeeUsers } from "../odata/item-sales.js";
import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import { CATALOGS, resolveEntity } from "../config/mapping.js";
import { InputError } from "../errors.js";
import { resolveNames } from "../odata/accounting.js";
import { callAbortError, callPageStart } from "../odata/call-context.js";
import {
  folderAtLevel,
  groupPath,
  loadItemGroups,
  MAX_ITEM_GROUPS,
  nomenclatureSet,
  readAllItems,
  readItemAttributes,
  selectByItem,
  type ItemGroup,
} from "../odata/inventory.js";
import { departmentTree } from "../odata/departments.js";
import { resolveOrganization } from "../odata/orgs.js";
import { PARTNERS_CATALOG } from "../odata/partner-settlements.js";
import {
  ACCOUNTING_DIMS,
  TRADE_DIMS,
  aggregate,
  buckets,
  isTradeReport,
  minusYear,
  previousPeriod,
  partialBucket,
  bucketDays,
  readAccountingReport,
  readTradeReport,
  readUnfReport,
  UNF_PURCHASE_DIMS,
  UNF_SALES_DIMS,
  type Aggregated,
  type Dim,
  type Granularity,
  type ReportRow,
  PURCHASES_SPEC,
  SALES_SPEC,
  isPurchasesReport,
} from "../odata/sales-report.js";
import { describeWarehouses } from "../odata/stock.js";
import { lastCostCalculation, lastMonthClose, preliminaryCloseNote } from "../odata/trade-cost.js";
import { findUncostedSales, UNCOSTED_MAX_DAYS, uncostedBudget } from "../odata/uncosted-sales.js";
import { USERS } from "../odata/users.js";
import { purchasesReportResultSchema, salesReportResultSchema } from "../schemas/output.js";
import { databaseField, dateField, guard, ok } from "./_shared.js";

const GUID = /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/;
/** Ref_Key без скобок и регистра букв — для сравнения. */
const bare = (ref: string) => ref.replace(/[{}]/g, "").toLowerCase();
const refs = (label: string) =>
  z
    .array(z.string().trim().regex(GUID, `Ref_Key (${label}, GUID)`))
    .min(1)
    .max(50)
    .optional();
const DEPARTMENT_SETS = ["Catalog_СтруктураПредприятия", "Catalog_ПодразделенияОрганизаций"] as const;
/** В регистре продаж УТ, КА и ERP подразделение — из «Структуры предприятия». */
const TRADE_DEPARTMENT_SETS = ["Catalog_СтруктураПредприятия"] as const;
/** В Бухгалтерии измерение проводок — подразделение организации. */
const ACCOUNTING_DEPARTMENT_SETS = ["Catalog_ПодразделенияОрганизаций"] as const;
/** Розница и УНФ: склады и подразделения — «Структурные единицы». */
const UNF_UNITS = "Catalog_СтруктурныеЕдиницы";
const ITEM_GROUP_SETS_BP = ["Catalog_НоменклатурныеГруппы"] as const;

type Kind = "sales" | "purchases";
type Metric = "revenue" | "revenueExVat" | "margin" | "marginExVat" | "quantity" | "discount";

/** Рубли из копеек; undefined — метрика в этом разрезе не считается. */
const rub = (c: number | undefined) => (c === undefined ? undefined : c / 100);

type Sums = Pick<
  Aggregated,
  "quantity" | "revenueCents" | "revenueExVatCents" | "costCents" | "costExVatCents" | "discountCents"
>;

/** Метрики строки. В закупках выручки и маржи нет: amount — сумма закупки, amountExVat — без НДС. */
function metrics(a: Sums, kind: Kind = "sales") {
  const discount = a.discountCents !== undefined ? { discount: rub(a.discountCents) } : {};
  if (kind === "purchases")
    return {
      quantity: Math.round(a.quantity * 1000) / 1000,
      amount: a.revenueCents / 100,
      ...(a.revenueExVatCents !== undefined ? { amountExVat: a.revenueExVatCents / 100 } : {}),
      ...discount,
    };
  const margin = a.costCents === undefined ? undefined : a.revenueCents - a.costCents;
  const marginExVat =
    a.costExVatCents === undefined || a.revenueExVatCents === undefined
      ? undefined
      : a.revenueExVatCents - a.costExVatCents;
  return {
    quantity: Math.round(a.quantity * 1000) / 1000,
    revenue: a.revenueCents / 100,
    ...(a.revenueExVatCents !== undefined ? { revenueExVat: a.revenueExVatCents / 100 } : {}),
    ...(a.costCents !== undefined ? { cost: rub(a.costCents) } : {}),
    ...(a.costExVatCents !== undefined ? { costExVat: rub(a.costExVatCents) } : {}),
    ...(margin !== undefined ? { margin: margin / 100 } : {}),
    ...(marginExVat !== undefined ? { marginExVat: marginExVat / 100 } : {}),
    ...discount,
  };
}

function metricOf(a: Aggregated, m: Metric): number {
  if (m === "quantity") return a.quantity;
  if (m === "revenue") return a.revenueCents / 100;
  if (m === "revenueExVat") return (a.revenueExVatCents ?? 0) / 100;
  if (m === "discount") return (a.discountCents ?? 0) / 100;
  const x = metrics(a) as { margin?: number; marginExVat?: number };
  return x[m] ?? 0;
}

/** Метрика считается по строкам (в итоге не undefined). */
function hasMetric(t: Sums, m: Metric): boolean {
  if (m === "quantity" || m === "revenue") return true;
  if (m === "revenueExVat") return t.revenueExVatCents !== undefined;
  if (m === "discount") return t.discountCents !== undefined;
  if (m === "margin") return t.costCents !== undefined;
  return t.costExVatCents !== undefined && t.revenueExVatCents !== undefined;
}

function total(rows: readonly Aggregated[]): Aggregated {
  const add = (a: number | undefined, b: number | undefined) =>
    a === undefined || b === undefined ? undefined : a + b;
  const first = rows[0];
  return rows.reduce<Aggregated>(
    (t, r) => ({
      key: "",
      dims: {},
      quantity: t.quantity + r.quantity,
      revenueCents: t.revenueCents + r.revenueCents,
      revenueExVatCents: add(t.revenueExVatCents, r.revenueExVatCents),
      costCents: add(t.costCents, r.costCents),
      costExVatCents: add(t.costExVatCents, r.costExVatCents),
      discountCents: add(t.discountCents, r.discountCents),
    }),
    {
      key: "",
      dims: {},
      quantity: 0,
      revenueCents: 0,
      // Пустой отбор: метрики, которых у этого регистра нет, не выводятся и как ноль.
      revenueExVatCents: first ? 0 : 0,
      costCents: first && first.costCents === undefined ? undefined : 0,
      costExVatCents: first && first.costExVatCents === undefined ? undefined : 0,
      discountCents: first && first.discountCents === undefined ? undefined : 0,
    },
  );
}

/** Названия значений разрезов страницы: справочник каждого разреза — одним запросом. */
async function dimNames(
  conn: Connection,
  trade: boolean,
  unf: boolean,
  dims: readonly Dim[],
  page: readonly Aggregated[],
  groups: Map<string, string>,
): Promise<Map<Dim, Map<string, string>>> {
  const available = await conn.available();
  const values = (d: Dim) => [...new Set(page.flatMap((a) => (a.dims[d] ? [a.dims[d]!] : [])))];
  const out = new Map<Dim, Map<string, string>>();
  const safe = (p: Promise<Map<string, string>>) => namesOrGap("разрезы отчёта", p);
  for (const d of dims) {
    const v = values(d);
    if (!v.length) continue;
    if (d === "item") {
      const set = await nomenclatureSet(conn);
      out.set(
        d,
        set
          ? new Map([...(await readItemAttributes(conn, set, v))].map(([k, a]) => [k, a.name ?? k]))
          : new Map(),
      );
    } else if (d === "itemGroup") {
      if (trade) out.set(d, new Map(v.map((k) => [k, groups.get(k) ?? k])));
      else {
        const set = resolveEntity(ITEM_GROUP_SETS_BP, available);
        out.set(d, set ? await safe(resolveNames(conn, set, v)) : new Map());
      }
    } else if (d === "warehouse")
      out.set(d, new Map([...(await describeWarehouses(conn, v))].map(([k, w]) => [k, w.name ?? k])));
    else if (d === "department") {
      const set = unf ? resolveEntity([UNF_UNITS], available) : resolveEntity(DEPARTMENT_SETS, available);
      out.set(d, set ? await safe(resolveNames(conn, set, v)) : new Map());
    } else if (d === "manager") {
      const users = available.has(USERS)
        ? await safe(resolveNames(conn, USERS, v))
        : new Map<string, string>();
      // Розница и УНФ: сотрудник без пользователя — название из справочника сотрудников.
      if (unf)
        for (const [k, n] of (
          await unfEmployeeUsers(
            conn,
            v.filter((x) => !users.has(x)),
          )
        ).names)
          users.set(k, n);
      out.set(d, users);
    } else if (d === "partner") {
      const set = unf ? CATALOGS.counterparties[0] : PARTNERS_CATALOG;
      out.set(d, available.has(set) ? await safe(resolveNames(conn, set, v)) : new Map());
    } else if (d === "organization") {
      const set = resolveEntity(CATALOGS.organizations, available);
      out.set(d, set ? await safe(resolveNames(conn, set, v)) : new Map());
    }
  }
  return out;
}

export function registerSalesReportTools(server: McpServer, ctx: ServerContext): void {
  registerReport(server, ctx, "sales");
  registerReport(server, ctx, "purchases");
}

const PURCHASES_DESCRIPTION =
  "Закупки за период в разрезах на выбор (Управление торговлей, КА, ERP — регистр «Закупки», возвраты поставщикам вычитаются; в Рознице 3.0 и УНФ — свой регистр " +
  "«Закупки» без склада, подразделения и менеджера: разрезы item, itemGroup, partner (из документа), organization, period; " +
  "в Бухгалтерии закупки по " +
  "документам — get_purchases_breakdown). groupBy — до трёх разрезов: item (товар), itemGroup (группа товара), warehouse " +
  "(склад), department, manager, partner (поставщик), organization, operation, period. period — day, week, month (по " +
  "умолчанию), quarter. У строки: quantity, amount и amountExVat (сумма закупки с НДС и без), discount (скидка поставщика). " +
  "compareWith — previousPeriod или previousYear: у строки prev и growth (рост суммы в %), итог сравнения — в compare. " +
  "sortBy — amount (по умолчанию), amountExVat, quantity, discount; abc=true — класс A/B/C по накопленной доле. Отборы: " +
  "organization, warehouses, departments, managers, partners (Ref_Key поставщиков); exclude… — всё, кроме них (сумма — в excluded); includeSubdepartments — подразделения вместе с подчинёнными; group или groups — папка товаров с подпапками, itemGroupLevel — свёртка папок до уровня дерева. count — всего строк; длинный список — " +
  "с offset=nextOffset.";

function registerReport(server: McpServer, ctx: ServerContext, kind: Kind): void {
  const name = kind === "sales" ? "read.analytics.get_sales_report" : "read.analytics.get_purchases_report";
  const sortEnum =
    kind === "sales"
      ? (["revenue", "revenueExVat", "margin", "marginExVat", "quantity", "discount"] as const)
      : (["amount", "amountExVat", "quantity", "discount"] as const);
  server.registerTool(
    name,
    {
      title: kind === "sales" ? "Продажи в разрезах" : "Закупки в разрезах",
      _meta: traits({ page: { list: "items", countIsTotal: true } }),
      description:
        kind === "purchases"
          ? PURCHASES_DESCRIPTION
          : "Продажи за период в разрезах на выбор — один инструмент для Управления торговлей и Бухгалтерии. groupBy — до " +
            "трёх разрезов: в УТ item (товар), itemGroup (группа товара), warehouse (склад или магазин), department " +
            "(подразделение), manager (менеджер), partner (клиент), organization, operation (хозяйственная операция), period; " +
            "в Рознице 3.0 и УНФ — те же разрезы по регистру «Продажи» (partner — контрагент, operation одной строкой, без costExVat и marginExVat); " +
            "в Бухгалтерии item, itemGroup (номенклатурная группа), department, organization, period — по счёту 90 (покупателя у " +
            "счёта нет: разрез по контрагенту и договору — get_sales_breakdown). period — day, week, month (по умолчанию), quarter. " +
            "У строки: quantity, revenue и revenueExVat (выручка с НДС и без), cost, costExVat, margin, marginExVat " +
            "(себестоимость и валовая прибыль; до расчёта себестоимости за месяц — предварительные, дату называет note). uncostedSales — в УТ, КА и ERP: с какого дня у проданных товаров ещё нет себестоимости и какая " +
            "выручка из-за этого целиком попала в маржу. " +
            "Метрика, которую нельзя разделить по разрезу (в Бухгалтерии себестоимость и НДС без номенклатуры), не выводится — " +
            "сказано в note. compareWith — previousPeriod (такой же период перед этим; целые месяцы — столько же месяцев назад, месяц «по сегодня» — те же числа прошлого месяца) или previousYear: у строки prev и " +
            "growth (рост выручки в %), итог сравнения — в compare. sortBy — по чему сортировать (по умолчанию revenue); abc=true — " +
            "класс A/B/C по накопленной доле этой метрики (80 % / 95 %). Отборы: organization, а в УТ ещё warehouses, " +
            "departments, managers, partners (Ref_Key); excludeWarehouses, excludeDepartments, excludeManagers, excludePartners — " +
            "всё, кроме них (сумма исключённого — в excluded); group или groups — папка товаров с подпапками; в Бухгалтерии — только " +
            "подразделения. includeSubdepartments — подразделения вместе с подчинёнными. itemGroupLevel — свернуть itemGroup до уровня дерева (1 — корневые папки), itemGroupPath — путь папки. count — всего строк; длинный список — с offset=nextOffset." +
            " Штуки с розницей и возвратами по регистру УТ — read.analytics.get_sales_register.",
      inputSchema: z.object({
        database: databaseField,
        from: dateField("Начало периода (включительно)"),
        to: dateField("Конец периода (включительно)"),
        groupBy: z
          .array(
            z.enum([
              "item",
              "itemGroup",
              "warehouse",
              "department",
              "manager",
              "partner",
              "organization",
              "operation",
              "period",
            ]),
          )
          .min(1)
          .max(3)
          .describe('Разрезы по порядку, до трёх: напр. ["department", "period"]'),
        period: z
          .enum(["day", "week", "month", "quarter"])
          .optional()
          .describe("Шаг разреза period (по умолчанию month)"),
        compareWith: z
          .enum(["previousPeriod", "previousYear"])
          .optional()
          .describe("Сравнить с таким же периодом перед этим или с тем же периодом год назад"),
        sortBy: z
          .enum(sortEnum as unknown as [string, ...string[]])
          .default(sortEnum[0])
          .describe("Сортировка по убыванию (и метрика для abc)"),
        abc: z
          .boolean()
          .default(false)
          .describe("Класс A/B/C по накопленной доле sortBy: A — до 80 %, B — до 95 %"),
        organization: z
          .string()
          .trim()
          .min(1)
          .optional()
          .describe("Организация: часть названия, ИНН или Ref_Key"),
        warehouses: refs("склада").describe("УТ: только эти склады"),
        departments: refs("подразделения").describe("Только эти подразделения"),
        managers: refs("пользователя").describe("УТ: только эти менеджеры (read.catalog.list_users)"),
        partners: refs("партнёра").describe(
          kind === "sales" ? "УТ: только эти клиенты (партнёры)" : "Только эти поставщики (партнёры)",
        ),
        includeSubdepartments: z
          .boolean()
          .default(false)
          .describe("departments и excludeDepartments — вместе с подчинёнными подразделениями"),
        group: z
          .string()
          .trim()
          .min(1)
          .max(500)
          .optional()
          .describe("Папка товаров с подпапками: Ref_Key, название или путь «Телефоны/Смартфоны»"),
        groups: z
          .array(z.string().trim().min(1).max(500))
          .min(1)
          .max(MAX_ITEM_GROUPS)
          .optional()
          .describe(`Несколько папок (до ${MAX_ITEM_GROUPS}) вместо group; товар входит один раз`),
        itemGroupLevel: z
          .number()
          .int()
          .min(1)
          .max(20)
          .optional()
          .describe(
            "Свернуть itemGroup до уровня дерева папок: 1 — корневые; папка выше уровня остаётся собой",
          ),
        excludeWarehouses: refs("склада").describe("Кроме этих складов"),
        excludeDepartments: refs("подразделения").describe("Кроме этих подразделений"),
        excludeManagers: refs("пользователя").describe("Кроме этих менеджеров"),
        excludePartners: refs("партнёра").describe(
          "Кроме этих партнёров; строки без партнёра остаются. Исключённая сумма — в excluded",
        ),
        limit: z.number().int().positive().max(1000).default(100).describe("Сколько строк вернуть"),
      }),
      outputSchema: kind === "sales" ? salesReportResultSchema : purchasesReportResultSchema,
    },
    (a) =>
      guard(name, async () => {
        const t0 = Date.now();
        const conn = ctx.db(a.database);
        const dims = [...new Set(a.groupBy)] as Dim[];
        // Розница и УНФ: свои регистры «Продажи» и «Закупки» (readUnfReport), разрезы — как у УТ, у закупок без склада.
        const unf = await unfRetail(conn);
        const trade = unf || (kind === "sales" ? await isTradeReport(conn) : await isPurchasesReport(conn));
        if (kind === "purchases" && !trade)
          throw new InputError(
            "Закупки в разрезах — по регистру «Закупки» Управления торговлей; в этой базе его нет. В Бухгалтерии закупки по документам — read.analytics.get_purchases_breakdown.",
          );
        const allowed = unf
          ? kind === "sales"
            ? UNF_SALES_DIMS
            : UNF_PURCHASE_DIMS
          : trade
            ? TRADE_DIMS
            : ACCOUNTING_DIMS;
        const bad = dims.filter((d) => !allowed.includes(d));
        const excludes = {
          warehouses: a.excludeWarehouses,
          departments: a.excludeDepartments,
          managers: a.excludeManagers,
          partners: a.excludePartners,
        };
        const uses = (f: keyof typeof excludes) => !!(a[f] ?? excludes[f]);
        if (unf && kind === "purchases" && (uses("warehouses") || uses("departments") || uses("managers")))
          throw new InputError(
            "Закупки в Рознице и УНФ: в регистре «Закупки» нет склада, подразделения и менеджера — отборы warehouses, departments, managers и их исключения недоступны.",
          );
        for (const f of ["warehouses", "departments", "managers", "partners"] as const) {
          const only = new Set(a[f]?.map(bare));
          const both = (excludes[f] ?? []).map(bare).filter((r) => only.has(r));
          if (both.length)
            throw new InputError(
              `Одна и та же ссылка и в отборе ${f}, и в исключении: ${[...new Set(both)].join(", ")}. Оставьте её в одном из них.`,
            );
        }
        if (bad.length)
          throw new InputError(
            unf
              ? `Разрезы ${bad.join(", ")} для закупок в Рознице и УНФ недоступны: в регистре «Закупки» нет склада, подразделения и менеджера.`
              : trade
                ? `Разрезы ${bad.join(", ")} в Управлении торговлей не поддержаны.`
                : `Разрезы ${bad.join(", ")} в Бухгалтерии недоступны: у счёта 90 есть только номенклатурная группа, номенклатура, подразделение и организация. По контрагенту и договору — read.analytics.get_sales_breakdown.`,
          );
        if (!trade && (uses("warehouses") || uses("managers") || uses("partners")))
          throw new InputError(
            "Отборы warehouses, managers и partners и их исключения — для Управления торговлей.",
          );
        const byFolder = !!(a.group ?? a.groups);
        if (!trade && (byFolder || a.itemGroupLevel))
          throw new InputError(
            "group, groups и itemGroupLevel — папки справочника товаров; в Бухгалтерии itemGroup — номенклатурная группа счёта 90, вложенности и папок у неё нет. Без них отчёт работает.",
          );
        if (a.itemGroupLevel && !dims.includes("itemGroup"))
          throw new InputError("itemGroupLevel сворачивает папки: добавьте itemGroup в groupBy.");
        if (a.includeSubdepartments && !uses("departments"))
          throw new InputError(
            "includeSubdepartments действует на departments и excludeDepartments: укажите подразделение.",
          );
        const granularity: Granularity | undefined = dims.includes("period")
          ? (a.period ?? "month")
          : undefined;
        const org = a.organization ? await resolveOrganization(conn, a.organization) : undefined;
        const notes: string[] = [];
        if (unf && kind === "sales")
          notes.push(
            "Себестоимость без НДС в регистре «Продажи» Розницы заполнена не во всех строках, поэтому costExVat и marginExVat не показываются.",
          );

        // Подчинённые добавляются после сверки отбора с исключением: «папка, кроме одной точки» — законный отбор.
        const tree = a.includeSubdepartments
          ? await departmentTree(
              conn,
              unf ? [UNF_UNITS] : trade ? TRADE_DEPARTMENT_SETS : ACCOUNTING_DEPARTMENT_SETS,
            )
          : undefined;
        const departments = tree ? tree.expand(a.departments) : a.departments;
        const excludeDepartments = tree ? tree.expand(a.excludeDepartments) : a.excludeDepartments;
        if (tree)
          notes.push(
            `Подразделения — вместе с подчинёнными: ${(
              [
                ["в отборе", departments],
                ["в исключении", excludeDepartments],
              ] as const
            )
              .flatMap(([label, refs]) => {
                if (!refs) return [];
                const deleted = tree.deleted(refs);
                return [
                  `${label} ${refs.length}${deleted ? ` (из них помечены на удаление ${deleted})` : ""}`,
                ];
              })
              .join(", ")}.`,
          );
        // Папки с подпапками — тем же выбором, что в get_sales_register.
        const nomSet = byFolder || dims.includes("itemGroup") ? await nomenclatureSet(conn) : undefined;
        const folders = byFolder
          ? await selectByItem(conn, nomSet, [], { group: a.group, groups: a.groups })
          : undefined;
        const tradeFilter = {
          warehouses: a.warehouses,
          departments,
          managers: a.managers,
          partners: a.partners,
          excludeWarehouses: a.excludeWarehouses,
          excludeDepartments,
          excludeManagers: a.excludeManagers,
          excludePartners: a.excludePartners,
          orgKey: org?.ref,
          items: folders && new Set(folders.attributes.keys()),
        };
        const read = async (from: string, to: string) => {
          const parts = buckets(from, to, granularity);
          if (unf)
            return {
              parts,
              ...(await readUnfReport(conn, dims, parts, tradeFilter, kind)),
              missing: [] as string[],
              uncosted: [] as { from: string; to: string }[],
            };
          if (trade)
            return {
              parts,
              ...(await readTradeReport(
                conn,
                dims,
                parts,
                tradeFilter,
                kind === "sales" ? SALES_SPEC : PURCHASES_SPEC,
              )),
              missing: [] as string[],
              uncosted: [] as { from: string; to: string }[],
            };
          return {
            parts,
            ...(await readAccountingReport(conn, dims, parts, {
              orgKey: org?.ref,
              departments,
              excludeDepartments,
            })),
          };
        };
        const cur = await read(a.from, a.to);
        // Группа товара в УТ — папка номенклатуры (справочник читается один раз и кэшируется).
        let groupOf: ((item: string | undefined) => string | undefined) | undefined;
        let allGroups: readonly ItemGroup[] = folders?.groups ?? [];
        if (trade && dims.includes("itemGroup") && nomSet) {
          const items = folders?.attributes ?? (await readAllItems(conn, nomSet));
          if (!folders) allGroups = await loadItemGroups(conn, nomSet);
          const roll = a.itemGroupLevel ? folderAtLevel(allGroups, a.itemGroupLevel) : (ref: string) => ref;
          groupOf = (i) => {
            const folder = i ? items.get(i)?.groupRef : undefined;
            return folder && roll(folder);
          };
        }
        const groupNames = new Map(allGroups.map((g) => [g.ref, g.name]));
        const rows = aggregate(cur.rows as ReportRow[], dims, groupOf);
        // Итог для ответа: метрик, которых у регистра нет вовсе, нет и при пустом результате — не «0». В Бухгалтерии нет
        // скидок (ревью 1.1), в продажах Розницы — себестоимости без НДС (ревью Розницы 1.1, второй раунд).
        const noDiscount = !trade;
        const noCostExVat = unf && kind === "sales";
        const totalOf = (rs: readonly Aggregated[]) => {
          const t = total(rs);
          return {
            ...t,
            ...(noDiscount ? { discountCents: undefined } : {}),
            ...(noCostExVat ? { costExVatCents: undefined } : {}),
          };
        };
        // Исключённое названо и в ответе, и в сравнении: иначе итог не сверить с отчётом без исключений.
        const excluding = Object.values(excludes).some(Boolean);
        const excludedOf = (rs: readonly ReportRow[]) =>
          excluding ? { excluded: metrics(totalOf(aggregate(rs, [])), kind) } : {};
        if (excluding && !cur.excluded.length && callPageStart() === 0)
          notes.push(
            "Под исключение не попала ни одна строка: проверьте, что ссылки из этой базы и того справочника (в УТ клиент — партнёр, а не контрагент).",
          );
        // Метрики, которой в этом разрезе нет (Бухгалтерия: себестоимость и НДС без субконто разреза), сортировать нечем:
        // раньше все строки шли нулями — порядок по ключу и класс C у всех. Отказ, как на неподдерживаемый разрез.
        const wanted = (
          a.sortBy === "amount" ? "revenue" : a.sortBy === "amountExVat" ? "revenueExVat" : a.sortBy
        ) as Metric | undefined;
        if (wanted && rows.length && !hasMetric(total(rows), wanted)) {
          // Причина — только субконто, нужные этой метрике: скидки в Бухгалтерии нет вовсе (ревью 1.1, второй раунд).
          const needs: Record<Metric, string[]> = {
            revenue: [],
            quantity: [],
            discount: [],
            revenueExVat: ["vat"],
            margin: ["cost"],
            marginExVat: ["vat", "cost"],
          };
          const why = cur.missing.filter((m) => needs[wanted].includes(m));
          throw new InputError(
            `sortBy: ${a.sortBy} — этой метрики в выбранном разрезе нет (${why.length ? `${why.map((m) => (m === "vat" ? "НДС (90.03)" : "себестоимость (90.02)")).join(" и ")} — без субконто этого разреза` : "не считается по этому регистру"}). Сортируйте по ${kind === "sales" ? "revenue" : "amount"} или quantity${why.length ? " либо возьмите другой разрез" : ""}.`,
          );
        }

        // Сравнение: тот же разрез за прошлый период; period-разрез сопоставляется по номеру части.
        let prevByKey: Map<string, Aggregated> | undefined;
        let compare: Record<string, unknown> | undefined;
        if (a.compareWith) {
          const range =
            a.compareWith === "previousYear"
              ? { from: minusYear(a.from), to: minusYear(a.to, true) }
              : previousPeriod(a.from, a.to);
          const prev = await read(range.from, range.to);
          // Части прошлого периода без пары (в марте недель больше, чем в апреле) — своей меткой с пометкой: голая
          // метка могла совпасть с меткой текущей части и сложиться с чужой (ревью 1.1: неделя «30.03» = 1.03 + 30–31.03).
          const labelMap = new Map(
            prev.parts.map((p, i) => [p.label, cur.parts[i]?.label ?? `${p.label} (прошлый период)`]),
          );
          // Неполные части (край периода) сравниваются по номеру — называем, какие дни с какими, если длины разные:
          // 1–4 октября против 1–6 сентября (ревью 1.1).
          if (granularity) {
            const uneven = cur.parts.flatMap((c, i) => {
              const p = prev.parts[i];
              return p &&
                (partialBucket(c, granularity) || partialBucket(p, granularity)) &&
                bucketDays(c) !== bucketDays(p)
                ? [
                    `${c.label}: ${c.from}…${c.to} (${bucketDays(c)} дн.) против ${p.from}…${p.to} (${bucketDays(p)} дн.)`,
                  ]
                : [];
            });
            if (uneven.length)
              notes.push(
                `Неполные части периода сравниваются по номеру, дней в них разное число — ${uneven.join("; ")}.`,
              );
          }
          const shifted = (prev.rows as ReportRow[]).map((r) =>
            r.dims.period
              ? { ...r, dims: { ...r.dims, period: labelMap.get(r.dims.period) ?? r.dims.period } }
              : r,
          );
          const prevRows = aggregate(shifted, dims, groupOf);
          prevByKey = new Map(prevRows.map((r) => [r.key, r]));
          const now = new Set(rows.map((r) => r.key));
          const gone = prevRows.filter((r) => !now.has(r.key));
          if (gone.length)
            notes.push(
              `${gone.length} строк разреза были только в прошлом периоде (${kind === "sales" ? "выручка" : "сумма"} ${total(gone).revenueCents / 100}): в items их нет, в compare они учтены.`,
            );
          compare = {
            from: range.from,
            to: range.to,
            ...metrics(totalOf(prevRows), kind),
            ...excludedOf(prev.excluded),
          };
        }

        const sortBy = (
          a.sortBy === "amount" ? "revenue" : a.sortBy === "amountExVat" ? "revenueExVat" : a.sortBy
        ) as Metric;
        const sorted = rows.sort(
          (x, y) => metricOf(y, sortBy) - metricOf(x, sortBy) || x.key.localeCompare(y.key),
        );
        // ABC — по накопленной доле положительной метрики (возвраты и минусовые строки — в C).
        const abcOf = new Map<string, string>();
        if (a.abc) {
          const sum = sorted.reduce((t, r) => t + Math.max(metricOf(r, sortBy), 0), 0);
          let acc = 0;
          for (const r of sorted) {
            const v = Math.max(metricOf(r, sortBy), 0);
            const share = sum > 0 ? (acc + v) / sum : 1;
            abcOf.set(r.key, v <= 0 ? "C" : share <= 0.8 || acc === 0 ? "A" : share <= 0.95 ? "B" : "C");
            acc += v;
          }
        }
        const shown = sorted.slice(0, a.limit);
        const page = shown.slice(callPageStart());
        const names = await dimNames(conn, trade, unf, dims, page, groupNames);
        const growth = (now: number, was: number) =>
          was === 0 ? null : Math.round(((now - was) / Math.abs(was)) * 1000) / 10;

        // Путь папки — вместе с новыми параметрами: прежний ответ без них не меняется.
        const withPath = dims.includes("itemGroup") && (byFolder || !!a.itemGroupLevel);
        const pathOf = new Map(
          (withPath ? [...new Set(page.flatMap((r) => r.dims.itemGroup ?? []))] : []).flatMap((ref) => {
            const g = allGroups.find((x) => x.ref === ref);
            return g ? [[ref, groupPath(g, allGroups)] as const] : [];
          }),
        );
        const items = shown.map((r) => {
          const out: Record<string, unknown> = {};
          for (const d of dims) {
            const v = r.dims[d];
            if (d === "period" || d === "operation") out[d] = v ?? null;
            else {
              out[d] = v ? (names.get(d)?.get(v) ?? v) : null;
              if (v) out[`${d}Ref`] = v;
              if (d === "itemGroup" && v && pathOf.has(v)) out["itemGroupPath"] = pathOf.get(v);
            }
          }
          const p = prevByKey?.get(r.key);
          return {
            ...out,
            ...metrics(r, kind),
            ...(prevByKey
              ? {
                  prev: p ? metrics(p, kind) : null,
                  growth: p ? growth(r.revenueCents, p.revenueCents) : null,
                }
              : {}),
            ...(a.abc ? { abcClass: abcOf.get(r.key) } : {}),
          };
        });

        if (cur.uncosted.length)
          notes.push(
            `За ${cur.uncosted.map((b) => `${b.from}…${b.to}`).join(", ")} по 90.02 нет себестоимости при выручке: месяц, вероятно, ещё не закрыт — маржа там равна выручке и не окончательна.`,
          );
        if (cur.missing.length)
          notes.push(
            `В Бухгалтерии ${cur.missing.map((m) => (m === "vat" ? "НДС (90.03)" : "себестоимость (90.02)")).join(" и ")} ведётся без нужного субконто — в этом разрезе не делится и не выводится; итог по ней — при разрезе без номенклатуры.`,
          );
        const calc =
          kind === "sales"
            ? await (unf ? lastMonthClose(conn, a.to) : lastCostCalculation(conn, a.to)).catch(
                () => undefined,
              )
            : undefined;
        notes.push(
          unf
            ? kind === "purchases"
              ? "Розница/УНФ: регистр «Закупки» (поставщик — из документа поступления); суммы — в валюте управленческого учёта."
              : `Розница/УНФ: регистр «Продажи» — отчёты о розничных продажах (чеки — после закрытия смены), накладные, возвраты; суммы — в валюте управленческого учёта; разрез operation — одной строкой.${calc ? ` Себестоимость — по закрытию месяца ${calc}, продажи после него — предварительно.` : " Закрытие месяца не найдено: себестоимость предварительная."}`
            : kind === "purchases"
              ? "Регистр «Закупки» Управления торговлей; возвраты поставщикам вычтены; суммы — в валюте управленческого учёта."
              : trade
                ? `Регистр продаж Управления торговлей; суммы — в валюте управленческого учёта.${calc ? ` Себестоимость — по расчёту на ${calc}, продажи после него — предварительно.` : " Расчёт себестоимости не найден: себестоимость предварительная."}`
                : "Бухгалтерия: выручка — Кт 90.01, НДС — Дт 90.03, себестоимость — Дт 90.02 (себестоимость появляется после закрытия месяца).",
        );
        const preliminary =
          kind === "sales" && trade && !unf && callPageStart() === 0
            ? await preliminaryCloseNote(conn, a.from, a.to, org?.ref)
            : undefined;
        if (preliminary) notes.push(preliminary);
        // Продажи последних дней без себестоимости: вся их выручка попала в маржу. Сбой проверки отчёт не отменяет.
        let uncosted: Record<string, unknown> | undefined;
        if (kind === "sales" && trade && !unf && callPageStart() === 0 && rows.length) {
          try {
            const { found: u, stopped } = await findUncostedSales(
              conn,
              { from: a.from, to: a.to },
              tradeFilter,
              "production" in cur && cur.production,
              uncostedBudget(Date.now() - t0, conn.behavior.toolDeadlineMs),
            );
            if (!u && stopped)
              notes.push(
                stopped === "time"
                  ? "Есть ли себестоимость у последних продаж, проверить не успели: 1С отвечает долго. Если её нет, маржа завышена; проверьте отчётом за последние дни."
                  : `Себестоимость проверена за последние ${UNCOSTED_MAX_DAYS} дня периода: продаж товаров в них нет, более ранние дни не проверялись.`,
              );
            if (u) {
              const percent = (part: number, whole: number) => Math.round((part / whole) * 1000) / 10;
              const whole = total(rows).revenueCents;
              const share = percent(u.revenueCents, u.goodsCents);
              // При крупных возвратах выручка отчёта меньше выручки без себестоимости: доля больше 100 % ни о чём не говорит.
              const reportShare = whole >= u.revenueCents ? percent(u.revenueCents, whole) : undefined;
              uncosted = {
                from: u.from,
                to: u.to,
                revenue: u.revenueCents / 100,
                sharePercent: share,
                ...(reportShare !== undefined ? { reportSharePercent: reportShare } : {}),
                complete: u.complete,
              };
              notes.push(
                `ВНИМАНИЕ: маржа завышена. С ${u.from} у проданных товаров на ${u.revenueCents / 100} нет себестоимости ` +
                  `(${share} % выручки товаров за эти дни${reportShare !== undefined ? `, ${reportShare} % выручки отчёта` : ""}): эта выручка целиком вошла в margin.` +
                  (u.complete
                    ? ""
                    : ` Рассчитанный день не найден: проверка идёт с конца периода не дальше ${UNCOSTED_MAX_DAYS} дней и ограничена по времени, продажи без себестоимости могут быть и раньше ${u.from}.`),
              );
            }
          } catch (e) {
            if (callAbortError()) throw e;
            notes.push(
              `Не удалось проверить, есть ли себестоимость у последних продаж (${e instanceof Error ? e.message : String(e)}): если её нет, маржа завышена.`,
            );
          }
        }
        if (a.compareWith)
          notes.push(
            kind === "sales"
              ? "growth — рост выручки к прошлому периоду в процентах; null — в прошлом периоде продаж не было."
              : "growth — рост суммы закупок к прошлому периоду в процентах; null — в прошлом периоде закупок не было.",
          );

        return ok({
          database: conn.cfg.name,
          configuration: trade ? "trade" : "accounting",
          from: a.from,
          to: a.to,
          groupBy: dims,
          ...(granularity ? { period: granularity } : {}),
          ...(org ? { organization: org.name } : {}),
          ...(folders?.selectedGroup
            ? {
                itemGroup: {
                  name: folders.selectedGroup.name,
                  ref: folders.selectedGroup.ref,
                  includesSubgroups: true,
                },
              }
            : {}),
          ...(folders?.selectedGroups
            ? {
                itemGroups: folders.selectedGroups.map((g) => ({
                  name: g.name,
                  ref: g.ref,
                  path: groupPath(g, allGroups),
                  includesSubgroups: true,
                })),
              }
            : {}),
          ...metrics(totalOf(rows), kind),
          ...excludedOf(cur.excluded),
          ...(compare ? { compare } : {}),
          ...(uncosted ? { uncostedSales: uncosted } : {}),
          count: sorted.length,
          note: notes.join(" "),
          items,
          scan: { rowsScanned: cur.scanned, elapsedMs: Date.now() - t0 },
        });
      }),
  );
}
