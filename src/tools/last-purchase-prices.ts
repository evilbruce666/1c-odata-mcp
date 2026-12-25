import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { ServerContext } from "../context.js";
import { CATALOGS, resolveEntity } from "../config/mapping.js";
import { resolveNames } from "../odata/accounting.js";
import { LAST_PRICE_BATCH, readLastPurchases, resolvePeriod } from "../odata/last-purchase-prices.js";
import { PARTNERS_CATALOG } from "../odata/partner-settlements.js";
import { localToday } from "../odata/settlements-aging.js";
import { normRef } from "../odata/supplier-orders.js";
import { getLastPurchasePricesResultSchema } from "../schemas/output.js";
import { databaseField, guard, ok } from "./_shared.js";
import { CHARACTERISTICS_SET } from "./characteristic.js";

const GUID = /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/;
const DATE = /^\d{4}-\d{2}-\d{2}$/;
const MAX_ITEMS = 100;

export function registerLastPurchasePricesTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.analytics.get_last_purchase_prices",
    {
      title: "Последняя цена закупки по позициям (УТ 11, КА 2, ERP 2, Розница 3.0)",
      description:
        "По какой цене, когда и у кого последний раз покупали товар (Управление торговлей 11, КА 2, ERP 2; в Рознице 3.0 и УНФ — регистр " +
        "«Закупки», поставщик — контрагент документа поступления; проверено на УТ 11.5 и КА 2.6): " +
        "по каждой позиции из items — последняя закупка по регистру «Закупки». Поля: price — цена за единицу с НДС " +
        "(сумма записи / количество), priceExVat — без НДС, quantity — количество в этой записи, date — день закупки, " +
        "partner — поставщик (партнёр), documentRef и documentType — документ-основание, operation — хозяйственная " +
        "операция; у позиции с характеристикой — characteristic и characteristicRef. Берётся самая поздняя запись с положительными " +
        "количеством и суммой и без сторно, возвраты поставщику не в счёт; при равном моменте — с большим количеством, затем по документу и номеру " +
        "строки. Записи с нулевой суммой (приём на комиссию, безвозмездное поступление) и сторно цену не задают: " +
        "они пропускаются, их число — skippedZero, с пояснением в note. Позиция без подходящей закупки за период — " +
        "в notFound. Порядок items — как во входном списке. from — начало периода (по умолчанию год назад: историю " +
        "целиком не читаем), to — конец (включительно): «цена на дату». Это фактические поступления, а не вид цен " +
        "«Закупочные цены» — тот отдаёт get_prices. Запросов к 1С: регистр — один на каждые " +
        `${LAST_PRICE_BATCH} позиций, названия номенклатуры и партнёров — по запросу на справочник на каждые 20 ` +
        "найденных (характеристики — только если они есть). В Бухгалтерии регистра «Закупки» нет — отказ.",
      inputSchema: z.object({
        database: databaseField,
        items: z
          .array(z.string().trim().regex(GUID, "Ref_Key номенклатуры (GUID)"))
          .min(1)
          .max(MAX_ITEMS)
          .describe(
            `Ref_Key номенклатуры (1–${MAX_ITEMS}); повторы сворачиваются, порядок ответа — как здесь`,
          ),
        from: z
          .string()
          .regex(DATE, "YYYY-MM-DD")
          .optional()
          .describe("Начало периода, YYYY-MM-DD; по умолчанию 365 дней назад от сегодняшней даты"),
        to: z
          .string()
          .regex(DATE, "YYYY-MM-DD")
          .optional()
          .describe(
            "Конец периода включительно, YYYY-MM-DD: цена на эту дату; по умолчанию — без верхней границы",
          ),
      }),
      outputSchema: getLastPurchasePricesResultSchema,
    },
    ({ database, items, from, to }) =>
      guard("read.analytics.get_last_purchase_prices", async () => {
        const t0 = Date.now();
        const conn = ctx.db(database);
        const period = resolvePeriod(localToday(), from, to);
        // Повторы — одна позиция; ссылка без скобок, порядок первого появления.
        const wanted = new Map<string, string>();
        for (const ref of items) {
          const key = normRef(ref);
          if (!wanted.has(key)) wanted.set(key, ref.replace(/[{}]/g, ""));
        }
        const { found, skipped, rowsScanned } = await readLastPurchases(conn, [...wanted.values()], period);

        const available = await conn.available();
        const nomSet = resolveEntity(CATALOGS.nomenclature, available);
        // Поставщик: в УТ — партнёр, в Рознице и УНФ — контрагент документа поступления.
        const partnerSet = resolveEntity([PARTNERS_CATALOG, CATALOGS.counterparties[0]], available);
        const itemNames = nomSet
          ? await resolveNames(
              conn,
              nomSet,
              [...found.values()].map((f) => f.itemRef),
            )
          : new Map<string, string>();
        const partnerRefs = [...found.values()].flatMap((f) => f.partnerRef ?? []);
        const partnerNames =
          partnerSet && partnerRefs.length
            ? await resolveNames(conn, partnerSet, partnerRefs)
            : new Map<string, string>();

        const charRefs = [...found.values()].flatMap((f) => f.characteristicRef ?? []);
        const charNames =
          charRefs.length && available.has(CHARACTERISTICS_SET)
            ? await resolveNames(conn, CHARACTERISTICS_SET, charRefs)
            : new Map<string, string>();

        const rows = [];
        const notFound: string[] = [];
        for (const [key, ref] of wanted) {
          const f = found.get(key);
          if (!f) {
            notFound.push(ref);
            continue;
          }
          rows.push({
            item: itemNames.get(f.itemRef) ?? f.itemRef,
            itemRef: f.itemRef,
            ...(f.characteristicRef && charNames.get(f.characteristicRef)
              ? { characteristic: charNames.get(f.characteristicRef)! }
              : {}),
            ...(f.characteristicRef ? { characteristicRef: f.characteristicRef } : {}),
            price: f.price,
            priceExVat: f.priceExVat,
            quantity: f.quantity,
            date: f.date,
            ...(f.partnerRef
              ? { partner: partnerNames.get(f.partnerRef) ?? f.partnerRef, partnerRef: f.partnerRef }
              : {}),
            documentRef: f.documentRef,
            documentType: f.documentType,
            operation: f.operation,
          });
        }

        return ok({
          database: conn.cfg.name,
          from: period.from,
          ...(period.to ? { to: period.to } : {}),
          skippedZero: skipped,
          ...(skipped
            ? {
                note:
                  `Пропущено записей закупки: ${skipped} — с нулевой суммой (приём на комиссию, безвозмездное ` +
                  "поступление), сторно или без количества: они не задают цену.",
              }
            : {}),
          items: rows,
          notFound,
          scan: { rowsScanned, elapsedMs: Date.now() - t0 },
        });
      }),
  );
}
