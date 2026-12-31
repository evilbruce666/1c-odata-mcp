import type { Connection } from "../context.js";
import { resolveEntity } from "../config/mapping.js";
import { InputError } from "../errors.js";
import type { ODataEntity } from "../types/odata.js";
import { fetchAllForAggregation } from "./aggregate.js";
import { cached } from "./cache.js";
import { callPageStart } from "./call-context.js";
import { subtreeOf, type ItemGroup } from "./inventory.js";
import { refOf } from "./settlements-aging.js";

/** Подразделения для отборов: выбранные вместе с подчинёнными. */
export interface DepartmentTree {
  /** Ссылки (как передал пользователь) → они сами и все подчинённые, в нижнем регистре. */
  expand: (refs: readonly string[] | undefined) => string[] | undefined;
  /** Сколько из ссылок помечено на удаление: у таких подразделений бывают продажи, из отбора они не выбрасываются. */
  deleted: (refs: readonly string[]) => number;
}

/**
 * Дерево подразделений базы: СтруктураПредприятия (УТ, КА, ERP), ПодразделенияОрганизаций (Бухгалтерия), СтруктурныеЕдиницы
 * (Розница, УНФ). Иерархия у них — из самих элементов. Справочник небольшой и читается целиком одним запросом.
 */
export async function departmentTree(conn: Connection, sets: readonly string[]): Promise<DepartmentTree> {
  const set = resolveEntity(sets, await conn.available());
  if (!set)
    throw new InputError(
      `Справочник подразделений (${sets.map((s) => s.replace(/^Catalog_/, "")).join(", ")}) не опубликован в OData: подчинённые подразделения не узнать. Опубликуйте его или передайте ссылки списком без includeSubdepartments.`,
    );
  const nodes = await cached(
    conn,
    `departments-tree:${set}`,
    async () => {
      const { rows } = await fetchAllForAggregation(
        conn,
        set,
        { select: ["Ref_Key", "Description", "Parent_Key", "DeletionMark"] },
        "подразделения",
        5000,
      );
      return rows.map((r: ODataEntity): ItemGroup => {
        const parent = refOf(r["Parent_Key"])?.toLowerCase();
        return {
          ref: String(r["Ref_Key"]).toLowerCase(),
          name: String(r["Description"] ?? ""),
          ...(parent ? { parent } : {}),
          ...(r["DeletionMark"] === true ? { deletionMark: true } : {}),
        };
      });
    },
    // Как у папок товаров: первая страница читает свежее, следующие — то же самое.
    callPageStart() === 0 ? 0 : 60_000,
  );
  const known = new Map(nodes.map((n) => [n.ref, n]));
  return {
    expand: (refs) => {
      if (!refs) return undefined;
      const roots = refs.map((r) => r.replace(/[{}]/g, "").toLowerCase());
      const missing = roots.filter((r) => !known.has(r));
      if (missing.length)
        throw new InputError(
          `Подразделение не найдено в справочнике этой базы: ${missing.join(", ")}. Ref_Key действуют только в своей базе.`,
        );
      return [...new Set(roots.flatMap((r) => [...subtreeOf(r, nodes)]))];
    },
    deleted: (refs) => refs.filter((r) => known.get(r)?.deletionMark).length,
  };
}
