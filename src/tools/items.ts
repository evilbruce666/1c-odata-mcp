import { traits } from "./traits.js";
import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { readByRefs } from "../odata/accounting.js";
import { buildQuery, cmp, odataString } from "../odata/query.js";
import { callPageStart } from "../odata/call-context.js";
import { refOf } from "../odata/settlements-aging.js";
import { CATALOGS } from "../config/mapping.js";
import { InputError } from "../errors.js";
import {
  CHARACTERISTICS_FLAG,
  CHARACTERISTICS_USAGE,
  MAX_ITEM_GROUPS,
  articlePublished,
  foldText,
  groupOwners,
  groupPath,
  loadItemGroups,
  matchesItemQuery,
  readAllItems,
  readItemAttributes,
  readItemsInGroups,
  resolveItemGroup,
  strictText,
  type ItemAttributes,
  type ItemGroup,
} from "../odata/inventory.js";
import { requireEntity } from "../odata/publication.js";
import { listItemsResultSchema } from "../schemas/output.js";
import { databaseField, elementChars, guard, ok, pageCharsLimit } from "./_shared.js";
import { itemCharacteristics } from "./characteristic.js";

interface Row {
  ref: string;
  name: string;
  article?: string;
  code?: string;
  groupRef?: string;
  path?: string;
  isFolder: boolean;
  deletionMark: boolean;
  characteristicsUsage?: string;
  characteristics?: Array<{ name: string; ref: string }>;
  characteristicsMore?: boolean;
  matchedGroupRef?: string;
  barcodeMatches?: BarcodeMatch[];
}

interface BarcodeMatch {
  characteristicRef?: string;
  characteristic?: string;
  packageRef?: string;
}

/** Характеристик на позицию и позиций в одной порции чтения. */
const MAX_CHARACTERISTICS = 50;
const CHARACTERISTICS_CHUNK = 40;

/**
 * Характеристики позиций страницы — порциями, пока страница не заполнится: позиции за её пределом обёртка отбросит, и
 * читать их характеристики незачем.
 */
async function withCharacteristicsOf(conn: Connection, page: readonly Row[]): Promise<Row[]> {
  const out: Row[] = [];
  let used = 0;
  for (let i = 0; i < page.length; i += CHARACTERISTICS_CHUNK) {
    if (used > pageCharsLimit()) {
      out.push(...page.slice(i));
      break;
    }
    const chunk = page.slice(i, i + CHARACTERISTICS_CHUNK);
    const refs = chunk.filter((r) => !r.isFolder).map((r) => r.ref);
    const found = await itemCharacteristics(conn, refs, MAX_CHARACTERISTICS);
    for (const r of chunk) {
      const c = found.get(r.ref.toLowerCase());
      const row: Row = c
        ? { ...r, characteristics: c.characteristics, ...(c.more ? { characteristicsMore: true } : {}) }
        : r;
      used += elementChars(row);
      out.push(row);
    }
  }
  return out;
}

const BARCODES = "InformationRegister_ШтрихкодыНоменклатуры";

/**
 * Позиции по штрихкоду — регистр сведений «Штрихкоды номенклатуры» (есть в БП, УТ и Рознице; в OData его включают в
 * «Составе»). Точное совпадение; у пары — характеристика и упаковка, если они в регистре этой конфигурации есть.
 */
async function readBarcode(conn: Connection, barcode: string): Promise<Map<string, BarcodeMatch[]>> {
  const register = await requireEntity(conn, [BARCODES], "Регистр сведений «Штрихкоды номенклатуры»");
  const props = new Set((await conn.getMetadata()).entities.get(register)?.properties.map((p) => p.name));
  const itemField = props.has("Номенклатура_Key")
    ? "Номенклатура_Key"
    : props.has("Номенклатура")
      ? "Номенклатура"
      : undefined;
  if (!itemField)
    throw new InputError(
      "В регистре «Штрихкоды номенклатуры» этой базы нет поля номенклатуры: поиск по штрихкоду невозможен.",
    );
  const extra = ["Характеристика_Key", "Упаковка_Key"].filter((f) => props.has(f));
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${register}${buildQuery({ filter: cmp("Штрихкод", "eq", odataString(barcode)), select: [itemField, ...extra], top: 50 })}`,
  );
  const out = new Map<string, BarcodeMatch[]>();
  for (const r of value) {
    const item = refOf(r[itemField]);
    if (!item) continue;
    const characteristicRef = refOf(r["Характеристика_Key"]);
    const packageRef = refOf(r["Упаковка_Key"]);
    out.set(item, [
      ...(out.get(item) ?? []),
      { ...(characteristicRef ? { characteristicRef } : {}), ...(packageRef ? { packageRef } : {}) },
    ]);
  }
  // Названия характеристик — если справочник опубликован; без него остаются ссылки.
  const chars = [...out.values()].flat().flatMap((m) => m.characteristicRef ?? []);
  if (chars.length && (await conn.available()).has("Catalog_ХарактеристикиНоменклатуры")) {
    const names = await readByRefs(conn, "Catalog_ХарактеристикиНоменклатуры", chars, [
      "Ref_Key",
      "Description",
    ]);
    const byLower = new Map([...names].map(([k, v]) => [k.toLowerCase(), String(v["Description"] ?? "")]));
    for (const m of [...out.values()].flat())
      if (m.characteristicRef && byLower.get(m.characteristicRef.toLowerCase()))
        m.characteristic = byLower.get(m.characteristicRef.toLowerCase())!;
  }
  return out;
}

/**
 * Позиции и папки справочника номенклатуры — все, в том числе без остатка и продаж: остатки и продажи показывают только
 * позиции с движением, и ноль там нельзя отличить от позиции, которой в базе нет. Отбор по группам и поиск — те же,
 * что у остатков и продаж (одни функции), поэтому список и остатки по одной группе сопоставляются по ref.
 */
export function registerItemTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.catalog.list_items",
    {
      title: "Номенклатура",
      _meta: traits({ page: { list: "items", countIsTotal: true } }),
      description:
        "Список номенклатуры справочника — все позиции, в том числе без остатка и продаж (get_warehouse_stock, " +
        "get_sales_register и get_inventory показывают только позиции с движением). Поля: ref (Ref_Key — как ref в " +
        "остатках и продажах), name, article, code, groupRef и path — папка позиции и её путь (у папки — её собственный " +
        "путь), isFolder, deletionMark, characteristicsUsage — реквизит ИспользованиеХарактеристик как есть (УТ, КА, " +
        "ERP; «ОбщиеДляВидаНоменклатуры» — характеристики задаются видом номенклатуры; в Рознице и УНФ — «Используются» или " +
        "«НеИспользуются» по флагу карточки). Отбор: group или groups — группа " +
        "или несколько групп с подгруппами, как в get_warehouse_stock (у позиции matchedGroupRef); query — части слов " +
        "названия или артикул; kind — items (по умолчанию), folders или all; помеченные на удаление не показываются без " +
        "includeDeleted=true. withCharacteristics=true — характеристики позиций (название и ref). count — всего; длинный список читайте с offset=nextOffset, пока он есть.",
      inputSchema: z.object({
        database: databaseField,
        group: z
          .string()
          .trim()
          .min(1)
          .max(500)
          .optional()
          .describe("Группа номенклатуры: Ref_Key, название или путь через «/». Подгруппы входят"),
        groups: z
          .array(z.string().trim().min(1).max(500))
          .min(1)
          .max(MAX_ITEM_GROUPS)
          .optional()
          .describe(
            `Несколько групп (до ${MAX_ITEM_GROUPS}), каждая как group, с подгруппами; вместо group. ` +
              "У вложенных групп позиция относится к самой глубокой (matchedGroupRef)",
          ),
        query: z
          .string()
          .trim()
          .min(1)
          .max(200)
          .optional()
          .describe("Части слов из названия или артикул; у папок — из названия"),
        barcode: z
          .string()
          .trim()
          .min(1)
          .max(200)
          .optional()
          .describe(
            "Штрихкод — точное совпадение по регистру «Штрихкоды номенклатуры»; у позиции barcodeMatches — " +
              "характеристика и упаковка. Без group, groups и query",
          ),
        kind: z
          .enum(["items", "folders", "all"])
          .default("items")
          .describe("items — позиции (по умолчанию), folders — папки (при group — подгруппы), all — всё"),
        includeDeleted: z.boolean().default(false).describe("Показывать помеченные на удаление"),
        withCharacteristics: z
          .boolean()
          .default(false)
          .describe(
            "Показать характеристики найденных позиций — characteristics: name и ref (для characteristicRef в документах " +
              "и ценах), до 50 на позицию, непомеченные. Сужайте отбор: это отдельные запросы к 1С",
          ),
        limit: z.number().int().positive().max(1000).default(500).describe("Сколько строк вернуть"),
      }),
      outputSchema: listItemsResultSchema,
    },
    ({
      database,
      group,
      groups: groupList,
      query,
      barcode,
      kind,
      includeDeleted,
      withCharacteristics,
      limit,
    }) =>
      guard("read.catalog.list_items", async () => {
        const t0 = Date.now();
        const conn = ctx.db(database);
        const set = await requireEntity(conn, CATALOGS.nomenclature, "Справочник «Номенклатура»");
        if (group && groupList?.length) throw new InputError("Укажите group или groups, не оба сразу.");
        if (barcode && (group || groupList?.length || query))
          throw new InputError("barcode — точный поиск по штрихкоду: без group, groups и query.");
        const byBarcode = barcode ? await readBarcode(conn, barcode) : undefined;
        const groups = await loadItemGroups(conn, set);
        const folderOf = new Map(groups.map((g) => [g.ref, g]));
        const pathOf = (ref: string | undefined) => {
          const folder = ref ? folderOf.get(ref) : undefined;
          return folder ? groupPath(folder, groups) : undefined;
        };

        const wanted = groupList?.length ? groupList : group ? [group] : [];
        const selected = [
          ...new Map(wanted.map((q) => resolveItemGroup(q, groups)).map((g) => [g.ref, g])).values(),
        ];
        const owner = selected.length ? groupOwners(selected, groups) : undefined;
        const items: Map<string, ItemAttributes> =
          kind === "folders"
            ? new Map()
            : byBarcode
              ? await readItemAttributes(conn, set, byBarcode.keys())
              : owner
                ? await readItemsInGroups(conn, set, owner.keys())
                : await readAllItems(conn, set);
        const roots = new Set(selected.map((g) => g.ref));
        const folders: ItemGroup[] =
          kind === "items" ? [] : groups.filter((g) => !owner || (owner.has(g.ref) && !roots.has(g.ref)));

        const rows: Row[] = [
          ...[...items].map(([ref, a]): Row => {
            const path = pathOf(a.groupRef);
            const matched = owner && a.groupRef ? owner.get(a.groupRef) : undefined;
            return {
              ref,
              name: a.name ?? "",
              ...(a.article ? { article: a.article } : {}),
              ...(a.code ? { code: a.code } : {}),
              ...(a.groupRef ? { groupRef: a.groupRef } : {}),
              ...(path ? { path } : {}),
              isFolder: false,
              deletionMark: a.deletionMark === true,
              ...(a.characteristicsUsage ? { characteristicsUsage: a.characteristicsUsage } : {}),
              ...(groupList?.length && matched ? { matchedGroupRef: matched } : {}),
              ...(byBarcode ? { barcodeMatches: byBarcode.get(ref) ?? [] } : {}),
            };
          }),
          ...(byBarcode ? [] : folders).map((g): Row => {
            const matched = owner?.get(g.ref);
            return {
              ref: g.ref,
              name: g.name,
              ...(g.code ? { code: g.code } : {}),
              ...(g.parent ? { groupRef: g.parent } : {}),
              path: groupPath(g, groups),
              isFolder: true,
              deletionMark: g.deletionMark === true,
              ...(groupList?.length && matched ? { matchedGroupRef: matched } : {}),
            };
          }),
        ].filter((r) => includeDeleted || !r.deletionMark);

        // Как у остатков: сначала буквально, похожие буквы кириллицы и латиницы — только если ничего нет.
        const matching = (fold: (text: string) => string) =>
          rows.filter((r) =>
            matchesItemQuery({ name: r.name, ...(r.article ? { article: r.article } : {}) }, query!, fold),
          );
        const literal = query ? matching(strictText) : rows;
        const found = query && !literal.length ? matching(foldText) : literal;
        const lookalike = !!query && !literal.length && found.length > 0;

        // Вторичные ключи обязательны: каждая страница считается заново.
        const sorted = found.sort(
          (a, b) =>
            (a.path ?? "").localeCompare(b.path ?? "") ||
            Number(b.isFolder) - Number(a.isFolder) ||
            a.name.localeCompare(b.name) ||
            a.ref.localeCompare(b.ref),
        );

        const notes: string[] = [];
        if (lookalike)
          notes.push(
            "Точных совпадений нет: найдено с учётом похожих букв кириллицы и латиницы, проверьте позиции.",
          );
        if (query && kind !== "folders" && !(await articlePublished(conn, set)))
          notes.push("Артикул не опубликован в OData: поиск шёл только по названию.");
        const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
        if (kind !== "folders" && !props.has(CHARACTERISTICS_USAGE) && !props.has(CHARACTERISTICS_FLAG))
          notes.push(
            "В справочнике этой базы нет реквизита ИспользованиеХарактеристик: characteristicsUsage не указан.",
          );
        if (byBarcode && !byBarcode.size) notes.push("Штрихкода нет в регистре «Штрихкоды номенклатуры».");
        if (selected.length && !sorted.length)
          notes.push(
            query
              ? "В выбранных группах ничего не найдено по запросу; вне групп поиск не проверял."
              : "В выбранных группах нет позиций (с учётом includeDeleted и kind).",
          );

        const shown = sorted.slice(0, limit);
        const start = callPageStart();
        const listed = withCharacteristics
          ? [...shown.slice(0, start), ...(await withCharacteristicsOf(conn, shown.slice(start)))]
          : shown;
        if (listed.some((r) => r.characteristicsMore))
          notes.push(
            `characteristicsMore — у позиции показаны не все характеристики (предел ${MAX_CHARACTERISTICS} на позицию).`,
          );

        return ok({
          database: conn.cfg.name,
          ...(selected.length
            ? {
                itemGroups: selected.map((g) => ({
                  name: g.name,
                  ref: g.ref,
                  path: groupPath(g, groups),
                  includesSubgroups: true,
                })),
              }
            : {}),
          ...(query ? { query } : {}),
          ...(barcode ? { barcode } : {}),
          // Всего, а не на странице: сколько в этом ответе — длина списка и returned.
          count: sorted.length,
          ...(notes.length ? { note: notes.join(" ") } : {}),
          items: listed,
          scan: { rowsScanned: items.size + groups.length, elapsedMs: Date.now() - t0 },
        });
      }),
  );
}
