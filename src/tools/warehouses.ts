import { traits } from "./traits.js";
import type { McpServer } from "@modelcontextprotocol/server";
import { namesOrGap } from "../odata/gaps.js";
import { z } from "zod";
import type { ServerContext } from "../context.js";
import { CATALOGS } from "../config/mapping.js";
import { resolveNames } from "../odata/accounting.js";
import { fetchAllForAggregation } from "../odata/aggregate.js";
import { groupPath, strictText, type ItemGroup } from "../odata/inventory.js";
import { callPageStart } from "../odata/call-context.js";
import { requireEntity } from "../odata/publication.js";
import { refOf } from "../odata/settlements-aging.js";
import { listWarehousesResultSchema } from "../schemas/output.js";
import { databaseField, guard, ok } from "./_shared.js";

/** Розничный вид цены магазина: поле склада (УТ — РозничныйВидЦены_Key, Розница и УНФ — РозничныйВидЦен_Key). */
const RETAIL_PRICE_FIELDS = ["РозничныйВидЦены_Key", "РозничныйВидЦен_Key"] as const;
const PRICE_KINDS = "Catalog_ВидыЦен";
/** Тип склада: УТ — ТипСклада, Розница и УНФ — ТипСтруктурнойЕдиницы. */
const TYPE_FIELDS = ["ТипСклада", "ТипСтруктурнойЕдиницы"] as const;
/**
 * Розница и УНФ: склады — справочник «Структурные единицы», где рядом со складами и магазинами лежат подразделения
 * (тип «Подразделение»): это не склад, в список складов по умолчанию не входят. Магазин — элемент
 * «МагазинГруппаСкладов», его склады подчинены ему (Parent_Key): папок в справочнике нет, путь — по цепочке элементов.
 */
const UNF_WAREHOUSES = "Catalog_СтруктурныеЕдиницы";
const UNF_NOT_WAREHOUSE = "Подразделение";

/** Страница чтения справочника складов: короткие строки, обычно сотни записей — один запрос. */
const PAGE = 5000;

/**
 * Склады справочника для собственного отбора: Ref_Key, название, тип, путь папки. Набор складов (например, только
 * основные склады магазинов) собирает вызывающий по этим фактам: правило отбора в ядре было бы эвристикой с дорогой
 * ошибкой — новый склад молча выпадал бы из итога или попадал в него.
 */
export function registerWarehouseTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.catalog.list_warehouses",
    {
      title: "Склады",
      _meta: traits({ page: { list: "items", countIsTotal: true } }),
      description:
        "Список складов справочника (в Рознице 3.0 и УНФ — «Структурные единицы» без подразделений): ref (Ref_Key — для warehouses в get_warehouse_stock и get_sales_register), name, " +
        "type (ТипСклада: РозничныйМагазин, ОптовыйСклад… — если поле есть в базе), path — путь папки, isFolder, " +
        "deletionMark, retailPriceType и retailPriceTypeRef — розничный вид цены магазина (в УТ, если задан: по нему " +
        "магазин продаёт, цены — get_prices с этим видом). Отбор: query — часть названия (без учёта регистра, ё как е), type — точный тип, kind — " +
        "warehouses (по умолчанию), folders или all; помеченные на удаление не показываются без includeDeleted=true. " +
        "Здесь все склады, в том числе без остатка и продаж. Набор складов (например, основные склады магазинов) " +
        "собирайте по этим полям сами. count — всего; длинный список читайте с offset=nextOffset.",
      inputSchema: z.object({
        database: databaseField,
        query: z.string().trim().min(1).max(200).optional().describe("Часть названия склада"),
        type: z
          .string()
          .trim()
          .min(1)
          .max(100)
          .optional()
          .describe("Тип склада, точно: РозничныйМагазин, ОптовыйСклад…"),
        kind: z
          .enum(["warehouses", "folders", "all"])
          .default("warehouses")
          .describe("warehouses — склады (по умолчанию), folders — папки, all — всё"),
        includeDeleted: z.boolean().default(false).describe("Показывать помеченные на удаление"),
        limit: z.number().int().positive().max(1000).default(500).describe("Сколько строк вернуть"),
      }),
      outputSchema: listWarehousesResultSchema,
    },
    ({ database, query, type, kind, includeDeleted, limit }) =>
      guard("read.catalog.list_warehouses", async () => {
        const t0 = Date.now();
        const conn = ctx.db(database);
        const set = await requireEntity(
          conn,
          [...CATALOGS.warehouses, UNF_WAREHOUSES],
          "Справочник «Склады»",
        );
        const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
        const typeField = TYPE_FIELDS.find((f) => props.has(f));
        const retailPrice = RETAIL_PRICE_FIELDS.find((f) => props.has(f));
        const unf = set === UNF_WAREHOUSES;
        const optional = [typeField, "IsFolder", "Parent_Key", "DeletionMark", retailPrice].filter(
          (f): f is string => !!f && props.has(f),
        );
        const { rows } = await fetchAllForAggregation(
          conn,
          set,
          { select: ["Ref_Key", "Description", ...optional] },
          "справочник складов",
          PAGE,
        );
        const all = rows.map((r) => {
          const parent = refOf(r["Parent_Key"]);
          const rawType = typeField ? r[typeField] : undefined;
          const typeValue = typeof rawType === "string" && rawType ? rawType : undefined;
          const priceType = retailPrice ? refOf(r[retailPrice]) : undefined;
          return {
            ref: String(r["Ref_Key"]),
            name: String(r["Description"] ?? ""),
            ...(typeValue ? { type: typeValue } : {}),
            ...(parent ? { parent } : {}),
            isFolder: r["IsFolder"] === true,
            deletionMark: r["DeletionMark"] === true,
            ...(priceType ? { retailPriceTypeRef: priceType } : {}),
          };
        });
        // Без папок (Розница, УНФ) путь строится по цепочке элементов: склад магазина — «Магазин/Склад».
        const folders: ItemGroup[] = all
          .filter((w) => w.isFolder || (unf && all.some((x) => x.parent === w.ref)))
          .map((w) => ({ ref: w.ref, name: w.name, ...(w.parent ? { parent: w.parent } : {}) }));
        const folderOf = new Map(folders.map((f) => [f.ref, f]));
        const pathOf = (w: { parent?: string }) => {
          const parent = w.parent ? folderOf.get(w.parent) : undefined;
          return parent ? groupPath(parent, folders) : undefined;
        };
        const needle = query ? strictText(query) : undefined;
        const selected = all
          .filter((w) => kind === "all" || (kind === "folders" ? w.isFolder : !w.isFolder))
          .filter((w) => kind === "all" || !unf || w.type !== UNF_NOT_WAREHOUSE)
          .filter((w) => includeDeleted || !w.deletionMark)
          .filter((w) => !type || w.type === type)
          .filter((w) => !needle || strictText(w.name).includes(needle))
          .map((w) => {
            const path = pathOf(w);
            return {
              ref: w.ref,
              name: w.name,
              ...(w.type ? { type: w.type } : {}),
              ...(path ? { path } : {}),
              isFolder: w.isFolder,
              deletionMark: w.deletionMark,
              ...(w.retailPriceTypeRef ? { retailPriceTypeRef: w.retailPriceTypeRef } : {}),
            };
          })
          // Вторичный ключ обязателен: каждая страница считается заново.
          .sort(
            (a, b) =>
              (a.path ?? "").localeCompare(b.path ?? "") ||
              a.name.localeCompare(b.name) ||
              a.ref.localeCompare(b.ref),
          );

        // Названия видов цен — только для строк этой страницы, одним запросом и если виды цен есть; сбой — без
        // названий, ref остаётся.
        const page = selected.slice(0, limit);
        const priceRefs = [
          ...new Set(page.slice(callPageStart()).flatMap((w) => w.retailPriceTypeRef ?? [])),
        ];
        const priceNames =
          priceRefs.length && (await conn.available()).has(PRICE_KINDS)
            ? await namesOrGap("виды цен", resolveNames(conn, PRICE_KINDS, priceRefs))
            : new Map<string, string>();
        const items = page.map((w) => {
          const name = w.retailPriceTypeRef ? priceNames.get(w.retailPriceTypeRef) : undefined;
          if (!name) return w;
          // Название — рядом со ссылкой, перед ней: порядок полей как в описании.
          const { retailPriceTypeRef, ...rest } = w;
          return { ...rest, retailPriceType: name, retailPriceTypeRef };
        });
        const notes: string[] = [];
        if (type && !typeField)
          notes.push("В справочнике складов этой базы нет поля ТипСклада: отбор по типу ничего не нашёл.");
        if (unf)
          notes.push(
            "Склады — справочник «Структурные единицы» (Розница, УНФ): type — ТипСтруктурнойЕдиницы (Склад, Розница, " +
              "РозницаСуммовойУчет, МагазинГруппаСкладов); подразделения — только при kind=all; склад магазина — в path.",
          );
        else if (!props.has("IsFolder")) notes.push("Справочник складов без папок.");
        return ok({
          database: conn.cfg.name,
          // Всего, а не на странице: сколько в этом ответе — длина списка и returned.
          count: selected.length,
          ...(notes.length ? { note: notes.join(" ") } : {}),
          items,
          scan: { rowsScanned: rows.length, elapsedMs: Date.now() - t0 },
        });
      }),
  );
}
