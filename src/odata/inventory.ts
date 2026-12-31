import type { Connection } from "../context.js";
import { CATALOGS, resolveEntity } from "../config/mapping.js";
import { InputError } from "../errors.js";
import type { ODataEntity } from "../types/odata.js";
import { AggregateOverflowError, fetchAllForAggregation } from "./aggregate.js";
import { callPageStart } from "./call-context.js";
import { cached } from "./cache.js";
import { num, readByRefs, resolveNames, GUID_RE } from "./accounting.js";
import { and, cmp, odataGuid, or } from "./query.js";
import { entitySetOfType, refOf } from "./settlements-aging.js";

/**
 * Остатки по счетам 41/10/43. Субконто идут по порядку плана счетов, и позиция у счетов разная: на 41.01
 * Номенклатура | Партии, на 41.11 Номенклатура | Склады | Партии, на 41.12 только Склады, на 10.07
 * Контрагенты | Номенклатура | Партии. Поэтому значение ищется по типу (ExtDimensionN_Type), а не по номеру.
 */

const SUBCONTO_POSITIONS = [1, 2, 3] as const;

/** Значение субконто из указанных справочников, на какой бы позиции оно ни стояло. */
export function dimensionOf(
  row: ODataEntity,
  sets: readonly string[],
): { ref: string; set: string } | undefined {
  for (const i of SUBCONTO_POSITIONS) {
    const set = entitySetOfType(row[`ExtDimension${i}_Type`]);
    const ref = refOf(row[`ExtDimension${i}`]);
    if (set && ref && sets.includes(set)) return { ref, set };
  }
  return undefined;
}

export interface StockLine {
  itemRef?: string;
  warehouseRef?: string;
  warehouseSet?: string;
  quantity: number;
  cents: number;
}

/** Отдаёт ли 1С типы субконто. Старые конфигурации их не отдают: тогда склад определить нельзя. */
export const hasSubcontoTypes = (row: ODataEntity): boolean =>
  SUBCONTO_POSITIONS.some((i) => `ExtDimension${i}_Type` in row);

/** Сводит строки сальдо по номенклатуре и, при byWarehouse, складу. Копейки — целые, количество — float. */
export function aggregateStock(rows: readonly ODataEntity[], byWarehouse: boolean): StockLine[] {
  const lines = new Map<string, StockLine>();
  for (const r of rows) {
    // Старые конфигурации отдают субконто без _Type: номенклатура там определялась первой позицией, и других данных нет.
    const typed = hasSubcontoTypes(r);
    const legacyRef = typed ? undefined : refOf(r["ExtDimension1"]);
    const item = typed
      ? dimensionOf(r, CATALOGS.nomenclature)
      : legacyRef
        ? { ref: legacyRef, set: "" }
        : undefined;
    const warehouse = byWarehouse ? dimensionOf(r, CATALOGS.warehouses) : undefined;
    const key = `${item?.ref ?? ""}|${warehouse?.ref ?? ""}`;
    const line = lines.get(key) ?? {
      ...(item ? { itemRef: item.ref } : {}),
      ...(warehouse ? { warehouseRef: warehouse.ref, warehouseSet: warehouse.set } : {}),
      quantity: 0,
      cents: 0,
    };
    line.quantity += num(r["КоличествоBalanceDr"]) - num(r["КоличествоBalanceCr"]);
    line.cents += Math.round(num(r["СуммаBalanceDr"]) * 100) - Math.round(num(r["СуммаBalanceCr"]) * 100);
    lines.set(key, line);
  }
  return [...lines.values()].filter((l) => Math.abs(l.quantity) > 0.0001 || l.cents !== 0);
}

export interface ItemGroup {
  ref: string;
  name: string;
  parent?: string;
  code?: string;
  deletionMark?: boolean;
}

/** Все группы (папки) справочника номенклатуры. */
export function loadItemGroups(conn: Connection, set: string): Promise<ItemGroup[]> {
  return readCatalog(() =>
    cached(
      conn,
      `inventory-groups:${set}`,
      async () => {
        const props = await propsOf(conn, set);
        const { rows } = await fetchAllForAggregation(
          conn,
          set,
          {
            filter: cmp("IsFolder", "eq", "true"),
            select: [
              "Ref_Key",
              "Description",
              "Parent_Key",
              ...["Code", "DeletionMark"].filter((f) => props.has(f)),
            ],
          },
          "группы номенклатуры",
          CATALOG_PAGE,
        );
        return rows.map((r) => {
          const parent = refOf(r["Parent_Key"]);
          const code = typeof r["Code"] === "string" ? r["Code"].trim() : "";
          return {
            ref: String(r["Ref_Key"]),
            name: String(r["Description"] ?? ""),
            ...(parent ? { parent } : {}),
            ...(code ? { code } : {}),
            ...(r["DeletionMark"] === true ? { deletionMark: true } : {}),
          };
        });
      },
      itemsTtl(),
    ),
  );
}

/** Разделитель пути группы: «Телефоны/Смартфоны/Apple». */
const PATH_SEPARATOR = "/";

/** Цепочка групп от корня до указанной. Цикл в данных обрывает цепочку, а не зацикливает её. */
function ancestry(group: ItemGroup, byRef: ReadonlyMap<string, ItemGroup>): ItemGroup[] {
  const chain = [group];
  const seen = new Set([group.ref]);
  for (let p = group.parent; p && !seen.has(p);) {
    const parent = byRef.get(p);
    if (!parent) break;
    chain.unshift(parent);
    seen.add(p);
    p = parent.parent;
  }
  return chain;
}

/**
 * Свёртка папок до уровня дерева: 1 — корневые, папка выше уровня остаётся собой. Папки нет в списке — остаётся её
 * ссылка: товар из отчёта не пропадает.
 */
export function folderAtLevel(groups: readonly ItemGroup[], level: number): (ref: string) => string {
  const index = new Map(groups.map((g) => [g.ref, g]));
  const known = new Map<string, string>();
  return (ref) => {
    let out = known.get(ref);
    if (out === undefined) {
      const folder = index.get(ref);
      const chain = folder ? ancestry(folder, index) : [];
      out = chain[Math.min(level, chain.length) - 1]?.ref ?? ref;
      known.set(ref, out);
    }
    return out;
  };
}

/** Путь группы от корня: по нему различаются одноимённые группы в разных ветках. */
export function groupPath(group: ItemGroup, groups: readonly ItemGroup[]): string {
  return pathIn(group, new Map(groups.map((g) => [g.ref, g])));
}

const pathIn = (group: ItemGroup, byRef: ReadonlyMap<string, ItemGroup>): string =>
  ancestry(group, byRef)
    .map((g) => g.name.trim())
    .join(PATH_SEPARATOR);

/**
 * Название без номера в начале: «02. Смартфоны» → «Смартфоны», «1.Комплекты» → «Комплекты». Название из одного номера
 * («1.») остаётся как есть, иначе группа без текста совпала бы с любым пустым запросом.
 */
export function withoutNumber(name: string): string {
  const rest = name.replace(/^\s*\d+(?:\.\d+)*(?:\.\s*|\s+)/, "");
  return rest.trim() ? rest : name;
}

/**
 * Группы, полный путь которых равен запросу или заканчивается им: «Смартфоны/Apple» находит Apple внутри любых
 * «Смартфонов». Сравнивается строка пути, а не части по «/»: в названии группы бывает «/» («Кабели/переходники»), и
 * путь из текста отказа обязан находить ту же группу. Ступени — пока ничего не найдено: буквально, похожие буквы,
 * затем без номеров в начале названий папок («1. Телефоны/02. Смартфоны/Apple» по запросу «Телефоны/Смартфоны/Apple»).
 * Каждая ступень только расширяет поиск; неоднозначность — по-прежнему отказ со списком полных путей.
 */
function byPath(query: string, groups: readonly ItemGroup[]): ItemGroup[] {
  const index = new Map(groups.map((g) => [g.ref, g]));
  const matching = (fold: (text: string) => string, unnumbered: boolean) => {
    const name = (text: string) => (unnumbered ? withoutNumber(text) : text);
    // Номер снимается только с названий групп, запрос сравнивается как есть: иначе «Шины/16 дюймов» находил бы
    // «17 дюймов», а несуществующая «Аксессуары/02. Apple» — «01. Apple» (ревью).
    const q = query
      .split(PATH_SEPARATOR)
      .map((p) => fold(p.trim()).trim())
      .join(PATH_SEPARATOR);
    return groups.filter((g) => {
      // Пробелы вокруг «/» не важны и внутри названия («Кабели / переходники»).
      const full = ancestry(g, index)
        .map((link) => fold(name(link.name.trim())).trim())
        .join(PATH_SEPARATOR)
        .split(PATH_SEPARATOR)
        .map((p) => p.trim())
        .join(PATH_SEPARATOR);
      return full === q || full.endsWith(`${PATH_SEPARATOR}${q}`);
    });
  };
  for (const [fold, unnumbered] of [
    [strictText, false],
    [foldText, false],
    [strictText, true],
    [foldText, true],
  ] as const) {
    const found = matching(fold, unnumbered);
    if (found.length) return found;
  }
  return [];
}

/**
 * Группа по Ref_Key, названию или пути: точное совпадение важнее части, неоднозначность — отказ со списком путей, а не
 * выбор наугад. Название целиком проверяется раньше пути: в названии бывает «/» («Кабели/переходники»).
 */
export function resolveItemGroup(query: string, groups: readonly ItemGroup[]): ItemGroup {
  const q = query.trim();
  const strict = strictText(q);
  const named = (g: ItemGroup) => strictText(g.name.trim());
  const byRef = GUID_RE.test(q) ? groups.find((g) => g.ref.toLowerCase() === q.toLowerCase()) : undefined;
  const exact = groups.filter((g) => named(g) === strict);
  // Похожие буквы только для названия целиком: по части «TP» выбрал бы «Стройматериалы», итог был бы чужой группы.
  const lookalike = groups.filter((g) => foldText(g.name.trim()) === foldText(q));
  const path = q.includes(PATH_SEPARATOR) ? byPath(q, groups) : [];
  const part = groups.filter((g) => named(g).includes(strict));
  const found = byRef
    ? [byRef]
    : exact.length
      ? exact
      : lookalike.length
        ? lookalike
        : path.length
          ? path
          : part;
  if (found.length === 1) return found[0]!;
  const index = new Map(groups.map((g) => [g.ref, g]));
  if (!found.length) throw new InputError(notFoundText(query, groups, index));
  const shown = found
    .map((g) => `${pathIn(g, index)} (${g.ref})`)
    .sort()
    .slice(0, 10)
    .join("; ");
  const more = found.length > 10 ? ` и ещё ${found.length - 10}` : "";
  throw new InputError(
    `Под "${query}" подходит несколько групп (${found.length}): ${shown}${more}. ` +
      `Укажите путь, например «Родитель${PATH_SEPARATOR}Группа», или Ref_Key нужной.`,
  );
}

/** Сколько похожих групп назвать в отказе. */
const HINTS = 10;

/**
 * Отказ «группа не найдена» с похожими путями: последняя часть запроса (сама группа, без номера и без учёта похожих
 * букв) входит в название группы или наоборот. Подсказка ничего не выбирает сама: ошибка в ней стоит одного
 * повторного вызова.
 */
function notFoundText(
  query: string,
  groups: readonly ItemGroup[],
  index: ReadonlyMap<string, ItemGroup>,
): string {
  const last = query.split(PATH_SEPARATOR).at(-1)!.trim();
  const needle = foldText(withoutNumber(last)).trim();
  const words = needle.split(/\s+/).filter((w) => w.length >= 3);
  const close = (g: ItemGroup) => {
    const name = foldText(withoutNumber(g.name.trim())).trim();
    return !!needle && (name.includes(needle) || (name.length >= 3 && needle.includes(name)));
  };
  const byWord = (g: ItemGroup) => {
    const name = foldText(g.name);
    return words.some((w) => name.includes(w));
  };
  const similar = groups.filter(close);
  const hints = (similar.length ? similar : groups.filter(byWord))
    .map((g) => `${pathIn(g, index)} (${g.ref})`)
    .sort();
  const base = `Группа номенклатуры "${query}" не найдена.`;
  if (!hints.length) return `${base} Похожих групп нет: проверьте название или укажите Ref_Key группы.`;
  const more = hints.length > HINTS ? ` и ещё ${hints.length - HINTS}` : "";
  return `${base} Похожие группы: ${hints.slice(0, HINTS).join("; ")}${more}. Укажите путь из списка или Ref_Key.`;
}

/** Группа и все её подгруппы на любой глубине. Цикл в данных не зациклит обход. */
export function subtreeOf(root: string, groups: readonly ItemGroup[]): Set<string> {
  const seen = new Set([root]);
  for (const queue = [root]; queue.length;) {
    const parent = queue.pop()!;
    for (const g of groups) {
      if (g.parent === parent && !seen.has(g.ref)) {
        seen.add(g.ref);
        queue.push(g.ref);
      }
    }
  }
  return seen;
}

export interface ItemAttributes {
  name?: string;
  article?: string;
  groupRef?: string;
  code?: string;
  deletionMark?: boolean;
  /**
   * ИспользованиеХарактеристик (УТ, КА, ERP): значение перечисления как есть. Розница и УНФ: флаг
   * ИспользоватьХарактеристики карточки — «Используются» или «НеИспользуются».
   */
  characteristicsUsage?: string;
  /** Папка, а не позиция: чтение по ссылкам находит и её. */
  isFolder?: boolean;
}

/** Реквизит номенклатуры УТ, КА и ERP: ведутся ли характеристики и откуда их список. */
export const CHARACTERISTICS_USAGE = "ИспользованиеХарактеристик";
/** Тот же признак в Рознице и УНФ — флаг карточки номенклатуры. */
export const CHARACTERISTICS_FLAG = "ИспользоватьХарактеристики";

async function propsOf(conn: Connection, set: string): Promise<Set<string>> {
  const meta = await conn.getMetadata();
  return new Set(meta.entities.get(set)?.properties.map((p) => p.name));
}

/** Поля, которых нет в схеме базы, не запрашиваются: иначе 1С ответит 400. */
async function itemFields(conn: Connection, set: string): Promise<string[]> {
  const props = await propsOf(conn, set);
  const optional = [
    "Артикул",
    "Parent_Key",
    "Code",
    "DeletionMark",
    CHARACTERISTICS_USAGE,
    CHARACTERISTICS_FLAG,
    "IsFolder",
  ];
  return ["Ref_Key", "Description", ...optional.filter((f) => props.has(f))];
}

const toAttributes = (r: ODataEntity): ItemAttributes => {
  const text = (field: string) => (typeof r[field] === "string" ? (r[field] as string).trim() : "");
  const article = text("Артикул");
  const code = text("Code");
  const flag = r[CHARACTERISTICS_FLAG];
  const usage =
    text(CHARACTERISTICS_USAGE) ||
    (typeof flag === "boolean" ? (flag ? "Используются" : "НеИспользуются") : "");
  const groupRef = refOf(r["Parent_Key"]);
  return {
    ...(r["Description"] ? { name: String(r["Description"]) } : {}),
    ...(article ? { article } : {}),
    ...(groupRef ? { groupRef } : {}),
    ...(code ? { code } : {}),
    ...(r["DeletionMark"] === true ? { deletionMark: true } : {}),
    ...(usage ? { characteristicsUsage: usage } : {}),
    ...(r["IsFolder"] === true ? { isFolder: true } : {}),
  };
};

/** Название, артикул и родитель указанных позиций. */
export async function readItemAttributes(
  conn: Connection,
  set: string,
  refs: Iterable<string>,
): Promise<Map<string, ItemAttributes>> {
  const rows = await readByRefs(conn, set, refs, await itemFields(conn, set));
  return new Map([...rows].map(([ref, r]) => [ref, toAttributes(r)]));
}

/**
 * Страница чтения справочника номенклатуры целиком: строки короткие (4 поля), 5000 — около 1 МБ. По 1000 справочник
 * на 15 тыс. позиций читался 15 запросами, около 15 с.
 */
const CATALOG_PAGE = 5000;

/** Сколько держать справочник для соседних страниц одного чтения: на каждую страницу он иначе читался бы заново. */
const ITEMS_TTL_MS = 60_000;

/**
 * Кэш только для продолжения чтения: первая страница читает свежий справочник, иначе только что заведённый товар или
 * группа дали бы ложный ноль, а остатки при этом свежие.
 */
const itemsTtl = (): number => (callPageStart() === 0 ? 0 : ITEMS_TTL_MS);

/** Отказ вместо технического «документов за номенклатура»: периода у справочника нет, сузить его нечем. */
async function readCatalog<T>(load: () => Promise<T>): Promise<T> {
  try {
    return await load();
  } catch (e) {
    if (!(e instanceof AggregateOverflowError)) throw e;
    throw new InputError(
      `В справочнике номенклатуры больше ${e.cap} строк: поиск и отбор по группе требуют прочитать его целиком. ` +
        "Увеличьте ODATA_ANALYTICS_MAX_ROWS или запросите остатки без отбора.",
    );
  }
}

/**
 * Вся номенклатура без групп. Поиск идёт здесь, а не через substringof: ему нужны е/ё и похожие буквы разных раскладок,
 * а 1С сравнивает строки буквально.
 */
export function readAllItems(conn: Connection, set: string): Promise<Map<string, ItemAttributes>> {
  return readCatalog(() =>
    cached(
      conn,
      `inventory-items:${set}`,
      async () => {
        const { rows } = await fetchAllForAggregation(
          conn,
          set,
          { filter: cmp("IsFolder", "eq", "false"), select: await itemFields(conn, set) },
          "номенклатура",
          CATALOG_PAGE,
        );
        return new Map(rows.map((r) => [String(r["Ref_Key"]), toAttributes(r)]));
      },
      itemsTtl(),
    ),
  );
}

/**
 * Больше стольких позиций на странице продолжения — их сведения берутся из справочника целиком, а не пачками по 20
 * ссылок: листание 6000 позиций остатков стоило около 1400 запросов к 1С. Справочник на 15 тыс. позиций — 3 запроса, и
 * следующие страницы в течение минуты берут его из кэша.
 */
const WHOLE_CATALOG_ATTRIBUTES_FROM = 60;

/**
 * Первая страница — по ссылкам до стольких позиций (не больше 10 запросов): следующих страниц может и не быть, а
 * справочник на 100 тыс. позиций ради страницы в 200 позиций — 20 запросов вместо 10 (ревью). Больше — справочник
 * целиком: окно limit=1000 по ссылкам — 50 запросов.
 */
const WHOLE_CATALOG_FIRST_PAGE_FROM = 200;

/**
 * Название, артикул и папка позиций страницы. Справочник, который не помещается в предел выборки, читается по ссылкам,
 * как раньше: отказ здесь сломал бы ответ, который без этой оптимизации работал.
 */
/**
 * Справочник, который уже не поместился в ODATA_ANALYTICS_MAX_ROWS: следующие страницы сразу читают по ссылкам, а не
 * пробуют весь справочник на каждой странице заново (ревью: 408 запросов вместо 378). Помним 10 минут — справочник так
 * быстро не уменьшается.
 */
const catalogTooBig = new WeakMap<object, Map<string, number>>();
const TOO_BIG_TTL_MS = 10 * 60_000;

export async function readPageAttributes(
  conn: Connection,
  set: string,
  refs: Iterable<string>,
): Promise<Map<string, ItemAttributes>> {
  const unique = [...new Set(refs)];
  const from = callPageStart() === 0 ? WHOLE_CATALOG_FIRST_PAGE_FROM : WHOLE_CATALOG_ATTRIBUTES_FROM;
  if (unique.length <= from) return readItemAttributes(conn, set, unique);
  const tooBig = catalogTooBig.get(conn)?.get(set);
  if (tooBig !== undefined && Date.now() - tooBig < TOO_BIG_TTL_MS)
    return readItemAttributes(conn, set, unique);
  let all: Map<string, ItemAttributes>;
  try {
    all = await readAllItems(conn, set);
  } catch (e) {
    if (!(e instanceof InputError)) throw e;
    const marks = catalogTooBig.get(conn) ?? new Map<string, number>();
    marks.set(set, Date.now());
    catalogTooBig.set(conn, marks);
    return readItemAttributes(conn, set, unique);
  }
  const out = new Map(unique.flatMap((ref) => (all.has(ref) ? [[ref, all.get(ref)!] as const] : [])));
  // Позиция, заведённая после чтения справочника (кэш продолжения страниц), — по ссылке.
  const missing = unique.filter((ref) => !out.has(ref));
  if (missing.length) for (const [ref, a] of await readItemAttributes(conn, set, missing)) out.set(ref, a);
  return out;
}

/** Названия папок позиций страницы: на продолжении с многими папками — весь список групп (кэш), иначе по ссылкам. */
export async function pageGroupNames(
  conn: Connection,
  set: string,
  refs: readonly string[],
): Promise<Map<string, string>> {
  if (callPageStart() === 0 || refs.length <= 20) return resolveNames(conn, set, refs);
  const wanted = new Set(refs);
  return new Map(
    (await loadItemGroups(conn, set)).filter((g) => wanted.has(g.ref)).map((g) => [g.ref, g.name]),
  );
}

/** Опубликован ли артикул: иначе поиск идёт только по названию, и ответ должен это сказать. */
export async function articlePublished(conn: Connection, set: string): Promise<boolean> {
  return (await itemFields(conn, set)).includes("Артикул");
}

const LOOKALIKE: Record<string, string> = {
  а: "a",
  в: "b",
  е: "e",
  ё: "e",
  к: "k",
  м: "m",
  н: "h",
  о: "o",
  р: "p",
  с: "c",
  т: "t",
  у: "y",
  х: "x",
};

/** Текст для сравнения: без регистра, ё как е. */
export const strictText = (text: string): string => text.toLowerCase().replace(/ё/g, "е");

/** То же, и похожие буквы кириллицы и латиницы одинаковы («А4» и «A4»). Даёт ложные совпадения, поэтому только вторым шагом. */
export const foldText = (text: string): string =>
  strictText(text).replace(/[авекмнорстух]/g, (c) => LOOKALIKE[c] ?? c);

/** Все части запроса есть в названии или артикуле: «бумаг а4» находит «Бумага офисная (A4)». */
export function matchesItemQuery(item: ItemAttributes, query: string, fold = foldText): boolean {
  const text = fold(`${item.name ?? ""} ${item.article ?? ""}`);
  return fold(query)
    .split(/\s+/)
    .filter(Boolean)
    .every((word) => text.includes(word));
}

/** Групп в одном $filter: длинный or упирается в лимит вложенности условий 1С. */
const GROUP_FILTER_BATCH = 10;

/**
 * Больше стольких групп — справочник читается целиком и отбирается в памяти: на УТ с 1236 папками в ветке пачки по
 * 10 давали 124 запроса и 53 с, а весь справочник на 15 тыс. позиций — 3 страницы.
 */
const WHOLE_CATALOG_FROM = GROUP_FILTER_BATCH * 3;

/**
 * Позиции указанных групп. Запрос идёт по группам, а не по остаткам: иначе отбор на 10 000 позициях стоил бы
 * 500 запросов на каждую страницу.
 */
export async function readItemsInGroups(
  conn: Connection,
  set: string,
  groupRefs: Iterable<string>,
): Promise<Map<string, ItemAttributes>> {
  const refs = [...groupRefs].sort();
  if (refs.length > WHOLE_CATALOG_FROM) {
    const wanted = new Set(refs);
    const all = await readAllItems(conn, set);
    return new Map([...all].filter(([, a]) => !!a.groupRef && wanted.has(a.groupRef)));
  }
  return readCatalog(() =>
    cached(
      conn,
      `inventory-items-in:${set}:${refs.join(",")}`,
      async () => {
        const select = await itemFields(conn, set);
        const out = new Map<string, ItemAttributes>();
        for (let i = 0; i < refs.length; i += GROUP_FILTER_BATCH) {
          const { rows } = await fetchAllForAggregation(
            conn,
            set,
            {
              filter: and(
                or(
                  ...refs
                    .slice(i, i + GROUP_FILTER_BATCH)
                    .map((ref) => cmp("Parent_Key", "eq", odataGuid(ref))),
                ),
                cmp("IsFolder", "eq", "false"),
              ),
              select,
            },
            "номенклатура группы",
          );
          for (const r of rows) out.set(String(r["Ref_Key"]), toAttributes(r));
        }
        return out;
      },
      itemsTtl(),
    ),
  );
}

/** Результат отбора строк остатков по товару: общий для остатков по счетам (БП) и по складам (УТ). */
export interface ItemSelection<L> {
  lines: L[];
  /** Название, артикул и родитель прочитанных позиций; без отбора пусто, его заполняют для страницы. */
  attributes: Map<string, ItemAttributes>;
  groups?: ItemGroup[];
  selectedGroup?: ItemGroup;
  /** Группы из groups[] в порядке запроса, без повторов. */
  selectedGroups?: ItemGroup[];
  /** Позиция → какая из groups[] её отобрала (самая глубокая, если группы вложены). */
  matchedGroup?: Map<string, string>;
  /** Найдено только с учётом похожих букв кириллицы и латиницы. */
  lookalikeMatch: boolean;
  /** Позиции, похожие на запрос другой раскладкой букв, при буквальных совпадениях: в итог не входят. */
  otherSimilar: L[];
}

/** Сколько групп можно передать списком groups. */
export const MAX_ITEM_GROUPS = 50;

/**
 * Группы из списка: каждая со своими подгруппами. Папка вложенных групп («Смартфоны» и «Смартфоны/Бренд») достаётся
 * самой глубокой: она точнее, а позиция попадает в ответ один раз.
 */
export function groupOwners(
  selected: readonly ItemGroup[],
  groups: readonly ItemGroup[],
): Map<string, string> {
  const index = new Map(groups.map((g) => [g.ref, g]));
  const depth = (g: ItemGroup) => ancestry(g, index).length;
  const owner = new Map<string, string>();
  for (const g of [...selected].sort((a, b) => depth(a) - depth(b)))
    for (const folder of subtreeOf(g.ref, groups)) owner.set(folder, g.ref);
  return owner;
}

/** Отбор строк по группе номенклатуры (с подгруппами) или списку групп и поиску по названию или артикулу. */
export async function selectByItem<L extends { itemRef?: string | undefined }>(
  conn: Connection,
  nomSet: string | undefined,
  rows: L[],
  {
    group,
    groups: groupList,
    query,
  }: { group?: string | undefined; groups?: readonly string[] | undefined; query?: string | undefined },
): Promise<ItemSelection<L>> {
  const attributes = new Map<string, ItemAttributes>();
  let lines = rows;
  let groups: ItemGroup[] | undefined;
  let selectedGroup: ItemGroup | undefined;
  let selectedGroups: ItemGroup[] | undefined;
  let matchedGroup: Map<string, string> | undefined;
  let lookalikeMatch = false;
  let otherSimilar: L[] = [];
  if (group && groupList?.length) throw new InputError("Укажите group или groups, не оба сразу.");
  const wanted = groupList?.length ? groupList : group ? [group] : [];
  if (wanted.length) {
    if (!nomSet) throw new InputError("Справочник номенклатуры не опубликован: отбор по группе невозможен.");
    groups = await loadItemGroups(conn, nomSet);
    const all = groups;
    const resolved = [
      ...new Map(wanted.map((q) => resolveItemGroup(q, all)).map((g) => [g.ref, g])).values(),
    ];
    const owner = groupOwners(resolved, groups);
    for (const [ref, a] of await readItemsInGroups(conn, nomSet, owner.keys())) attributes.set(ref, a);
    lines = lines.filter((l) => !!l.itemRef && attributes.has(l.itemRef));
    if (groupList?.length) {
      selectedGroups = resolved;
      matchedGroup = new Map(
        [...attributes].flatMap(([ref, a]) => {
          const g = a.groupRef ? owner.get(a.groupRef) : undefined;
          return g ? [[ref, g] as const] : [];
        }),
      );
    } else selectedGroup = resolved[0];
  }
  if (query) {
    if (!nomSet) throw new InputError("Справочник номенклатуры не опубликован: поиск по товару невозможен.");
    if (!wanted.length) for (const [ref, a] of await readAllItems(conn, nomSet)) attributes.set(ref, a);
    const stock = lines;
    const matching = (fold: (text: string) => string) =>
      stock.filter((l) => {
        const item = l.itemRef ? attributes.get(l.itemRef) : undefined;
        return !!item && matchesItemQuery(item, query, fold);
      });
    // Сначала буквально; похожие буквы только если ничего нет: «3M» иначе находил бы и «Кабель 3м».
    const literal = matching(strictText);
    const similar = matching(foldText);
    lines = literal.length ? literal : similar;
    lookalikeMatch = !literal.length && lines.length > 0;
    // «А4» и «A4» в одной базе: итог только по буквальным занизил бы остаток, поэтому остальные названы.
    otherSimilar = literal.length ? similar.filter((l) => !literal.includes(l)) : [];
  }
  return {
    lines,
    attributes,
    ...(groups ? { groups } : {}),
    ...(selectedGroup ? { selectedGroup } : {}),
    ...(selectedGroups ? { selectedGroups } : {}),
    ...(matchedGroup ? { matchedGroup } : {}),
    lookalikeMatch,
    otherSimilar,
  };
}

/** Примечания к отбору по товару. absent — чего нет у найденного товара: «остатка на складах», «продаж за период». */
export async function selectionNotes(
  conn: Connection,
  nomSet: string | undefined,
  sel: ItemSelection<unknown>,
  {
    group: oneGroup,
    groups: groupList,
    query,
  }: { group?: string | undefined; groups?: readonly string[] | undefined; query?: string | undefined },
  absent: string,
): Promise<string[]> {
  const group = oneGroup ?? (groupList?.length ? groupList.join(", ") : undefined);
  const notes: string[] = [];
  if (query && nomSet && !(await articlePublished(conn, nomSet))) {
    notes.push("Артикул не опубликован в OData: поиск шёл только по названию.");
  }
  if (sel.otherSimilar.length) {
    notes.push(
      "Ещё есть позиции, похожие на запрос другой раскладкой букв (А и A): в итог они не вошли, см. otherSimilar. Чтобы показать их, повторите поиск теми же буквами, что в их названии.",
    );
  }
  if (sel.lookalikeMatch) {
    notes.push(
      "Точных совпадений нет: найдено с учётом похожих букв кириллицы и латиницы, проверьте позиции.",
    );
  }
  if (query && !sel.lines.length) {
    const scope = groupList?.length ? "в выбранных группах" : group ? "в выбранной группе" : "в справочнике";
    const items = [...sel.attributes.values()];
    const known = items.some((a) => matchesItemQuery(a, query, strictText));
    const similar = !known && items.some((a) => matchesItemQuery(a, query));
    notes.push(
      known
        ? `Товар есть ${scope}, но ${absent} нет (с учётом других отборов).`
        : similar
          ? `Товар с похожими буквами другой раскладки (А и A) есть ${scope}, но ${absent} нет (с учётом других отборов).`
          : group
            ? `В ${groupList?.length ? "выбранных группах" : "выбранной группе"} такого товара нет; вне ${groupList?.length ? "них" : "группы"} поиск не проверял.`
            : "В справочнике такого товара не найдено. Попробуйте основу слова (бумаг, а не бумаги) или другую часть названия.",
    );
  }
  return notes;
}

/** Названия складов: справочник берётся из типа значения, в разных конфигурациях он называется по-разному. */
export async function warehouseNames(
  conn: Connection,
  lines: readonly StockLine[],
): Promise<Map<string, string>> {
  const bySet = new Map<string, Set<string>>();
  for (const l of lines) {
    if (l.warehouseRef && l.warehouseSet) {
      bySet.set(l.warehouseSet, (bySet.get(l.warehouseSet) ?? new Set()).add(l.warehouseRef));
    }
  }
  const out = new Map<string, string>();
  for (const [set, refs] of bySet) {
    for (const [ref, name] of await resolveNames(conn, set, refs)) out.set(ref, name);
  }
  return out;
}

export const nomenclatureSet = async (conn: Connection): Promise<string | undefined> =>
  resolveEntity(CATALOGS.nomenclature, await conn.available());
