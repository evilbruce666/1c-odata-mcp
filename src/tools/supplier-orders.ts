import { traits } from "./traits.js";
import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import { CATALOGS, resolveEntity } from "../config/mapping.js";
import { resolveNames } from "../odata/accounting.js";
import { callPageStart } from "../odata/call-context.js";
import { PARTNERS_CATALOG } from "../odata/partner-settlements.js";
import { localToday } from "../odata/settlements-aging.js";
import { CHARACTERISTICS, describeWarehouses, qty } from "../odata/stock.js";
import {
  MAX_SUPPLIER_ORDER_FILTER,
  compareSupplierOrderLines,
  isOverdue,
  normRef,
  readSupplierOrderLines,
  type SupplierOrderLine,
} from "../odata/supplier-orders.js";
import { ordersAsInvoices, readCustomerOrderLines } from "../odata/customer-orders.js";
import { getOpenCustomerOrdersResultSchema, getOpenSupplierOrdersResultSchema } from "../schemas/output.js";
import { databaseField, guard, ok } from "./_shared.js";

const GUID = /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/;

const refs = (what: string) =>
  z
    .array(z.string().trim().regex(GUID, `Ref_Key ${what} (GUID)`))
    .min(1)
    .max(MAX_SUPPLIER_ORDER_FILTER)
    .optional();

/** Ответ по строкам незакрытых заказов: отборы, порядок, названия, итоги. left — имя поля остатка. */
async function openOrdersResult(
  conn: Connection,
  all: readonly SupplierOrderLine[],
  q: {
    warehouses?: readonly string[] | undefined;
    partners?: readonly string[] | undefined;
    overdueOnly: boolean;
    limit: number;
  },
  left: "notReceived" | "notShipped",
  t0: number,
  notes: string[] = [],
) {
  const { warehouses, partners, overdueOnly, limit } = q;
  const today = localToday();
  const partnerSet = partners ? new Set(partners.map(normRef)) : undefined;
  const lines = all
    .filter((l) => !partnerSet || (!!l.partnerRef && partnerSet.has(normRef(l.partnerRef))))
    .filter((l) => !overdueOnly || isOverdue(l, today))
    .sort(compareSupplierOrderLines);

  const sum = (pick: (l: (typeof lines)[number]) => number, only = (_l: (typeof lines)[number]) => true) =>
    lines.filter(only).reduce((t, l) => t + pick(l), 0);
  const shown = lines.slice(0, limit);
  // Строки до начала страницы обёртка отбросит: названия для них у 1С не запрашиваем.
  const page = shown.slice(callPageStart());
  const available = await conn.available();
  const namesOf = async (set: string | undefined, found: Iterable<string | undefined>) =>
    set ? await resolveNames(conn, set, [...new Set([...found].flatMap((r) => r ?? []))]) : new Map();
  // Поставщик: в УТ — партнёр, в Рознице и УНФ — контрагент заказа.
  const partnerSet1 = resolveEntity([PARTNERS_CATALOG, "Catalog_Контрагенты"], available);
  const nomSet = resolveEntity(CATALOGS.nomenclature, available);
  const charSet = resolveEntity(CHARACTERISTICS, available);
  const partnerNames = await namesOf(
    partnerSet1,
    page.map((l) => l.partnerRef),
  );
  const itemNames = await namesOf(
    nomSet,
    page.map((l) => l.itemRef),
  );
  const charNames = await namesOf(
    charSet,
    page.map((l) => l.characteristicRef),
  );
  const warehouseNames = await describeWarehouses(conn, [
    ...new Set(page.flatMap((l) => l.warehouseRef ?? [])),
  ]);

  const items = shown.map((l) => ({
    orderRef: l.orderRef,
    orderNumber: l.orderNumber ?? "",
    ...(l.orderDate ? { orderDate: l.orderDate } : {}),
    ...(l.partnerRef
      ? { partner: partnerNames.get(l.partnerRef) ?? l.partnerRef, partnerRef: l.partnerRef }
      : {}),
    ...(l.counterpartyRef ? { counterpartyRef: l.counterpartyRef } : {}),
    ...(l.itemRef ? { item: itemNames.get(l.itemRef) ?? l.itemRef, itemRef: l.itemRef } : {}),
    ...(l.characteristicRef
      ? {
          characteristic: charNames.get(l.characteristicRef) ?? l.characteristicRef,
          characteristicRef: l.characteristicRef,
        }
      : {}),
    ...(l.warehouseRef
      ? {
          warehouse: warehouseNames.get(l.warehouseRef)?.name ?? l.warehouseRef,
          warehouseRef: l.warehouseRef,
        }
      : {}),
    ordered: l.ordered,
    [left]: l.notReceived,
    amount: l.amount,
    ...(l.expectedDate ? { expectedDate: l.expectedDate } : {}),
    overdue: isOverdue(l, today),
  }));

  const noHeader = lines.filter((l) => l.noHeader).length;
  if (noHeader) {
    notes.push(
      `У ${noHeader} строк шапка заказа не прочитана (удалён или недоступен): номер, партнёр и срок не заданы.`,
    );
  }
  if (!charSet && page.some((l) => l.characteristicRef)) {
    notes.push(
      "Справочник характеристик не опубликован в OData: у строк с характеристикой только characteristicRef.",
    );
  }
  if (!lines.length && (warehouses || partners || overdueOnly)) {
    notes.push("По заданному отбору незакрытых заказов нет.");
  }

  return ok({
    database: conn.cfg.name,
    today,
    count: lines.length,
    orders: new Set(lines.map((l) => l.orderRef.toLowerCase())).size,
    totalOrdered: qty(sum((l) => l.ordered)),
    [left === "notReceived" ? "totalNotReceived" : "totalNotShipped"]: qty(sum((l) => l.notReceived)),
    totalAmount: Math.round(sum((l) => l.amount) * 100) / 100,
    totalOverdue: qty(
      sum(
        (l) => l.notReceived,
        (l) => isOverdue(l, today),
      ),
    ),
    ...(notes.length ? { note: notes.join(" ") } : {}),
    items,
    scan: { rowsScanned: all.length, elapsedMs: Date.now() - t0 },
  });
}

export function registerSupplierOrdersTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.analytics.get_open_supplier_orders",
    {
      title: "Незакрытые заказы поставщикам (УТ 11, КА 2, ERP 2, Розница 3.0)",
      _meta: traits({ page: { list: "items", countIsTotal: true } }),
      description:
        "Что заказано у поставщиков и ещё не поступило, по строкам заказов (Управление торговлей 11, КА 2, ERP 2; в Рознице 3.0 и УНФ — " +
        "остаток регистра «Заказы поставщикам», заказано и сумма — из строк заказа, partner — контрагент; проверено на " +
        "УТ 11.5 и КА 2.6): остатки регистра «Заказы поставщикам» плюс шапки документов «Заказ поставщику». Поля строки: " +
        "ordered — остаток заказанного по незакрытому заказу, notReceived — сколько ещё должно поступить (заказано и " +
        "не оформлено поступлением), amount — сумма незакрытого остатка; orderNumber, orderDate, partner (партнёр " +
        "заказа), counterpartyRef (контрагент, юрлицо поставщика), item, characteristic, warehouse. expectedDate — " +
        "ожидаемая дата поступления: ДатаПоступления заказа, а если она не заполнена, желаемая дата; overdue — " +
        "expectedDate раньше сегодняшнего дня (заказ не закрыт, а срок прошёл); без даты — expectedDate нет и " +
        "overdue=false. Порядок: сначала самые ранние ожидаемые даты, без даты — в конце. Итоги по всему отбору: " +
        "totalOrdered, totalNotReceived, totalAmount, totalOverdue (notReceived по просроченным строкам), orders — " +
        "число заказов, count — число строк. warehouses — Ref_Key складов (до 100, склад строки регистра), partners — " +
        "Ref_Key партнёров (до 100, партнёр шапки заказа), overdueOnly=true — только просроченные строки. Это не " +
        "«Ожидается» склада: сколько товара придёт на склад с учётом перемещений в пути — get_warehouse_stock с " +
        "includeExpected. Запросов к 1С: регистр один, шапки заказов — пачками по 20, названия партнёров, " +
        "номенклатуры, характеристик и складов — по запросу на справочник; длинный список читайте с offset=nextOffset, " +
        "пока он есть: следующие страницы в течение минуты берут строки первой. В Бухгалтерии регистра нет — отказ.",
      inputSchema: z.object({
        database: databaseField,
        warehouses: refs("склада").describe(
          `Ref_Key складов (до ${MAX_SUPPLIER_ORDER_FILTER}): только строки заказов на этих складах; без параметра — все`,
        ),
        partners: refs("партнёра").describe(
          `Ref_Key партнёров (до ${MAX_SUPPLIER_ORDER_FILTER}): только заказы этих партнёров; без параметра — все`,
        ),
        overdueOnly: z
          .boolean()
          .default(false)
          .describe("true — только строки с ожидаемой датой раньше сегодняшней"),
        limit: z.number().int().positive().max(1000).default(200).describe("Сколько строк вернуть"),
      }),
      outputSchema: getOpenSupplierOrdersResultSchema,
    },
    ({ database, warehouses, partners, overdueOnly, limit }) =>
      guard("read.analytics.get_open_supplier_orders", async () => {
        const t0 = Date.now();
        const conn = ctx.db(database);
        const all = await readSupplierOrderLines(conn, { warehouses });
        return openOrdersResult(conn, all, { warehouses, partners, overdueOnly, limit }, "notReceived", t0);
      }),
  );

  server.registerTool(
    "read.analytics.get_open_customer_orders",
    {
      title: "Незакрытые заказы клиентов (УТ 11, КА 2, ERP 2, Розница 3.0)",
      _meta: traits({ page: { list: "items", countIsTotal: true } }),
      description:
        "Что клиенты заказали и ещё не отгружено, по строкам заказов. Управление торговлей, КА, ERP — регистр «Распоряжения " +
        "на отгрузку и возврат»: заказано минус отгружено любым документом, а не статус заказа (он остаётся «К обеспечению» и " +
        "после отгрузки); закрытые заказы не входят. Розница и УНФ — остаток регистра «Заказы покупателей», partner — " +
        "контрагент. Поля: ordered — заказано по строке, notShipped — осталось отгрузить, amount — сумма остатка; orderNumber, " +
        "orderDate, partner, counterpartyRef, item, characteristic, warehouse; expectedDate — дата отгрузки заказа, overdue — она " +
        "раньше сегодняшней. Порядок: сначала самые ранние даты. Итоги по всему отбору: totalOrdered, totalNotShipped, " +
        "totalAmount, totalOverdue, orders, count. Отгрузка без ссылки на заказ его не закрывает: такой заказ останется в " +
        "списке. Это не долг: кто не заплатил — get_debtors и get_unpaid_invoices. Длинный список — offset=nextOffset. " +
        "В Бухгалтерии заказов нет — отказ.",
      inputSchema: z.object({
        database: databaseField,
        warehouses: refs("склада").describe("Ref_Key складов: только строки с этими складами"),
        partners: refs("партнёра").describe("Ref_Key партнёров (в Рознице — контрагентов): только их заказы"),
        from: z
          .string()
          .regex(/^\d{4}-\d{2}-\d{2}$/, "дата — YYYY-MM-DD")
          .optional()
          .describe(
            "Заказы не раньше этой даты YYYY-MM-DD: на большой базе ускоряет чтение; без параметра — все",
          ),
        overdueOnly: z.boolean().default(false).describe("true — только с датой отгрузки раньше сегодняшней"),
        limit: z.number().int().positive().max(1000).default(200).describe("Сколько строк вернуть"),
      }),
      outputSchema: getOpenCustomerOrdersResultSchema,
    },
    ({ database, ...q }) =>
      guard("read.analytics.get_open_customer_orders", async () => {
        const t0 = Date.now();
        const conn = ctx.db(database);
        const all = await readCustomerOrderLines(conn, q);
        const notes =
          callPageStart() === 0 && (await ordersAsInvoices(conn))
            ? [
                "В базе есть заказы в режиме «заказ как счёт»: отгрузку по ним 1С не отслеживает, в этом списке их нет.",
              ]
            : [];
        return openOrdersResult(conn, all, q, "notShipped", t0, notes);
      }),
  );
}
