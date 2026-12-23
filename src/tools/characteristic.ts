import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { readByRefs } from "../odata/accounting.js";
import { readBriefByRefs } from "../odata/catalog-whole.js";
import { unfRetail } from "../odata/configuration.js";
import { CHARACTERISTICS_FLAG, CHARACTERISTICS_USAGE } from "../odata/inventory.js";
import { fetchAll } from "../odata/pagination.js";
import { EMPTY_REF } from "../odata/pricing.js";
import { requireEntity } from "../odata/publication.js";
import { and, odataGuid, or, refGuid } from "../odata/query.js";
import { withContent } from "./_shared.js";

/**
 * Характеристики номенклатуры в Управлении торговлей, КА 2 и ERP 2. Ведутся ли они у позиции и чей у неё список, решает
 * её реквизит «Использование характеристик»: свой, общий для вида или общий с другим видом; владелец характеристики
 * составной — номенклатура или вид. 1С через OData чужую характеристику в строке не проверяет, поэтому проверяет
 * коннектор — до записи. Характеристика не указана — заметка, а не отказ (решение владельца, 23.12.2026).
 */

export const CHARACTERISTICS_SET = "Catalog_ХарактеристикиНоменклатуры";
/** Другой справочник: по нему ведёт цены ценообразование 2.5. */
export const PRICE_CHARACTERISTICS_SET = "Catalog_ХарактеристикиНоменклатурыДляЦенообразования";
export const PRICE_CHARACTERISTIC = "ХарактеристикаНоменклатурыДляЦенообразования_Key";
const FIELD = "Характеристика_Key";
const ITEMS = "Catalog_Номенклатура";
const KINDS = "Catalog_ВидыНоменклатуры";
/** Владелец характеристики в Рознице и УНФ — позиция или её категория. */
const CATEGORIES = "Catalog_КатегорииНоменклатуры";

/** Сколько позиций и сколько характеристик у каждой называть в заметках и отказах. */
const NOTE_ITEMS = 10;
const NOTE_CHARACTERISTICS = 10;
/** Владельцев в одном запросе списка характеристик и предел строк этого запроса. */
const OWNER_CHUNK = 20;
const LIST_ROWS = 1000;

export const NO_CHARACTERISTICS_BP =
  "characteristicRef: в Бухгалтерии характеристик номенклатуры нет. Ничего не записано.";
export const NO_CHARACTERISTICS_RETAIL =
  "characteristicRef: в Рознице и УНФ коннектор пишет характеристику только в строку поступления " +
  "(write.purchase.create_purchase): уберите её или оформите документ в 1С. Ничего не записано.";

type Row = Record<string, unknown>;
export interface CharacteristicLine {
  nomenclatureRef: string;
  characteristicRef?: string | undefined;
}
export const namesCharacteristic = (lines: readonly CharacteristicLine[]): boolean =>
  lines.some((l) => l.characteristicRef !== undefined);

/** Ссылка в нижнем регистре; пустая и отсутствующая — "". */
const refOr = (v: unknown): string => {
  const s = String(v ?? "").toLowerCase();
  return s && s !== EMPTY_REF ? s : "";
};
export const characteristicOf = (r: Row): string => refOr(r[FIELD]);
const itemOf = (r: Row): string => refOr(r["Номенклатура_Key"]);
/** Поле строки документа: пустую характеристику не пишем — строка остаётся прежней. */
export const characteristicField = (ref: string | undefined): Record<string, string> =>
  ref ? { [FIELD]: refGuid(ref) } : {};

const has = async (conn: Connection, set: string, field: string): Promise<boolean> =>
  !!(await conn.getMetadata()).entities.get(set)?.properties.some((p) => p.name === field);

// ─── Владелец и список характеристик ───

export interface Owner {
  ref: string;
  set: string;
}
const ownerKey = (o: Owner): string => `${o.set} ${o.ref}`;

/** Чьи характеристики у позиции УТ; reason — почему их нет. */
export function characteristicOwner(item: ODataEntity): { owner: Owner } | { reason: string } {
  const usage = String(item[CHARACTERISTICS_USAGE] ?? "");
  const kind = (ref: string, reason: string) => (ref ? { owner: { ref, set: KINDS } } : { reason });
  switch (usage) {
    case "ИндивидуальныеДляНоменклатуры":
      return { owner: { ref: refOr(item["Ref_Key"]), set: ITEMS } };
    case "ОбщиеДляВидаНоменклатуры":
      return kind(
        refOr(item["ВладелецХарактеристик_Key"]) || refOr(item["ВидНоменклатуры_Key"]),
        "характеристики общие для вида номенклатуры, а вид в карточке не указан",
      );
    case "ОбщиеСДругимВидомНоменклатуры":
      return kind(
        refOr(item["ВладелецХарактеристик_Key"]),
        "характеристики общие с другим видом номенклатуры, а этот вид в карточке не указан",
      );
    case "":
    case "НеИспользовать":
      return { reason: "учёт по характеристикам не ведётся (включают его в 1С, в виде номенклатуры)" };
    default:
      return { reason: `использование характеристик «${usage}» коннектору неизвестно` };
  }
}

export interface CharacteristicList {
  characteristics: Array<{ name: string; ref: string }>;
  /** Показаны не все: их больше предела или запрос упёрся в предел строк. */
  more: boolean;
}

/** Непомеченные характеристики владельцев, до perOwner у каждого, по названию; ключ — ownerKey. */
async function listByOwner(
  conn: Connection,
  owners: readonly Owner[],
  perOwner: number,
): Promise<Map<string, CharacteristicList>> {
  const unique = [...new Map(owners.map((o) => [ownerKey(o), o])).values()];
  const out = new Map<string, CharacteristicList>(
    unique.map((o) => [ownerKey(o), { characteristics: [], more: false }]),
  );
  for (let i = 0; i < unique.length; i += OWNER_CHUNK) {
    const chunk = unique.slice(i, i + OWNER_CHUNK);
    const { rows, truncated } = await fetchAll<ODataEntity>(
      conn.client,
      CHARACTERISTICS_SET,
      {
        filter: and(
          "DeletionMark eq false",
          `(${or(...chunk.map((o) => `Owner eq cast(${odataGuid(o.ref)}, '${o.set}')`))})`,
        ),
        select: ["Ref_Key", "Description", "Owner", "Owner_Type"],
        orderby: "Description",
      },
      LIST_ROWS,
      LIST_ROWS,
    );
    for (const r of rows) {
      const list = out.get(ownerKey(ownerOfCharacteristic(r)));
      if (!list) continue;
      if (list.characteristics.length < perOwner)
        list.characteristics.push({ name: String(r["Description"] ?? ""), ref: String(r["Ref_Key"]) });
      else list.more = true;
    }
    if (truncated) for (const o of chunk) out.get(ownerKey(o))!.more = true;
  }
  return out;
}
const ownerOfCharacteristic = (c: ODataEntity): Owner => ({
  ref: refOr(c["Owner"]),
  set: String(c["Owner_Type"] ?? "").replace(/^StandardODATA\./, ""),
});

/**
 * Характеристики позиций для list_items (УТ, КА, ERP; Розница и УНФ — позиции и её категории). Позиция без учёта по
 * характеристикам в ответ не входит. Нет справочника или признака учёта — отказ с причиной.
 */
export async function itemCharacteristics(
  conn: Connection,
  refs: readonly string[],
  perItem: number,
): Promise<Map<string, CharacteristicList>> {
  const retail = await unfRetail(conn);
  if (!(await has(conn, ITEMS, retail ? CHARACTERISTICS_FLAG : CHARACTERISTICS_USAGE)))
    throw new InputError(
      "withCharacteristics: в справочнике номенклатуры этой базы нет учёта по характеристикам (в Бухгалтерии их нет " +
        "совсем). Уберите параметр.",
    );
  await requireEntity(conn, [CHARACTERISTICS_SET], "Справочник «Характеристики номенклатуры»");
  const owners = new Map<string, Owner[]>();
  if (retail) {
    const items = await readByRefs(conn, ITEMS, refs, [
      "Ref_Key",
      CHARACTERISTICS_FLAG,
      "КатегорияНоменклатуры_Key",
    ]);
    for (const [ref, item] of items) {
      if (item[CHARACTERISTICS_FLAG] !== true) continue;
      const category = refOr(item["КатегорияНоменклатуры_Key"]);
      owners.set(ref.toLowerCase(), [
        { ref: ref.toLowerCase(), set: ITEMS },
        ...(category ? [{ ref: category, set: CATEGORIES }] : []),
      ]);
    }
  } else
    for (const [ref, item] of await readLineItems(conn, refs)) {
      const o = characteristicOwner(item);
      if ("owner" in o) owners.set(ref, [o.owner]);
    }
  const lists = await listByOwner(conn, [...owners.values()].flat(), perItem);
  return new Map(
    [...owners].map(([ref, own]) => {
      const all = own.map((o) => lists.get(ownerKey(o))!);
      const joined = all.flatMap((l) => l.characteristics);
      return [
        ref,
        {
          characteristics: joined.slice(0, perItem),
          more: joined.length > perItem || all.some((l) => l.more),
        },
      ];
    }),
  );
}

// ─── Проверка строк документа ───

const ITEM_FIELDS = [
  "Ref_Key",
  "Description",
  "ВидНоменклатуры_Key",
  CHARACTERISTICS_USAGE,
  "ВладелецХарактеристик_Key",
];

/** Поля карточки, по которым решается учёт серий и характеристик, — что опубликовано. */
export async function lineItemFields(conn: Connection): Promise<string[]> {
  const props = new Set((await conn.getMetadata()).entities.get(ITEMS)?.properties.map((p) => p.name) ?? []);
  return ITEM_FIELDS.filter((f) => props.has(f));
}
/** Карточки позиций строк: одно чтение на проверку серий и характеристик; ключ — Ref_Key в нижнем регистре. */
export async function readLineItems(
  conn: Connection,
  refs: readonly string[],
): Promise<Map<string, ODataEntity>> {
  return readBriefByRefs(conn, ITEMS, refs, await lineItemFields(conn));
}

/** Есть ли что проверять: признак учёта у номенклатуры и поле характеристики у строки этого документа. */
export async function characteristicsInRows(conn: Connection, set: string): Promise<boolean> {
  return (await has(conn, ITEMS, CHARACTERISTICS_USAGE)) && (await has(conn, `${set}_Товары`, FIELD));
}

const listed = (names: readonly string[], limit: number): string =>
  names.length > limit
    ? `${names.slice(0, limit).join(", ")} и ещё ${names.length - limit}`
    : names.join(", ");
const nameOf = (item: ODataEntity | undefined, ref: string): string =>
  item?.["Description"] ? `«${String(item["Description"])}»` : ref;

/**
 * Характеристики по ссылкам из строк: найдена, не помечена, принадлежит позиции, позиция их ведёт. Иначе — отказ со
 * всеми найденными причинами. Возвращает карточки характеристик по ссылке в нижнем регистре.
 */
export async function requireOwnCharacteristics(
  conn: Connection,
  lines: readonly CharacteristicLine[],
  known?: Map<string, ODataEntity>,
): Promise<Map<string, ODataEntity>> {
  const named = lines.filter((l) => l.characteristicRef !== undefined);
  if (!named.length) return new Map();
  if (!(await has(conn, ITEMS, CHARACTERISTICS_USAGE)))
    throw new InputError(
      "characteristicRef: в справочнике номенклатуры этой базы нет реквизита «Использование характеристик» — " +
        "проверить принадлежность характеристики нельзя. Ничего не записано.",
    );
  await requireEntity(conn, [CHARACTERISTICS_SET], "Справочник «Характеристики номенклатуры»");
  const pairs = [
    ...new Map(
      named.map((l) => {
        const p = {
          item: refGuid(l.nomenclatureRef).toLowerCase(),
          ref: refGuid(l.characteristicRef!).toLowerCase(),
        };
        return [`${p.item} ${p.ref}`, p];
      }),
    ).values(),
  ];
  const items =
    known ??
    (await readLineItems(
      conn,
      pairs.map((p) => p.item),
    ));
  const fields = [
    "Ref_Key",
    "Description",
    "DeletionMark",
    "Owner",
    "Owner_Type",
    ...((await has(conn, CHARACTERISTICS_SET, PRICE_CHARACTERISTIC)) ? [PRICE_CHARACTERISTIC] : []),
  ];
  const found = new Map(
    [
      ...(await readByRefs(
        conn,
        CHARACTERISTICS_SET,
        pairs.map((p) => p.ref),
        fields,
      )),
    ].map(([k, v]) => [k.toLowerCase(), v]),
  );
  const problems: string[] = [];
  for (const { item: itemRef, ref } of pairs) {
    const item = items.get(itemRef);
    const name = nameOf(item, itemRef);
    if (!item) {
      problems.push(`номенклатура ${itemRef} не найдена`);
      continue;
    }
    const o = characteristicOwner(item);
    if ("reason" in o) {
      problems.push(`у ${name} характеристику указать нельзя: ${o.reason}`);
      continue;
    }
    const c = found.get(ref);
    if (!c) problems.push(`характеристика ${ref} (${name}) не найдена`);
    else if (c["DeletionMark"] === true)
      problems.push(`характеристика «${String(c["Description"])}» (${name}) помечена на удаление`);
    else if (ownerKey(ownerOfCharacteristic(c)) !== ownerKey(o.owner))
      problems.push(
        `характеристика «${String(c["Description"])}» не принадлежит ${name} — она другой номенклатуры или вида`,
      );
  }
  if (problems.length)
    throw new InputError(
      `characteristicRef: ${problems.slice(0, NOTE_ITEMS).join("; ")}${problems.length > NOTE_ITEMS ? `; и ещё ${problems.length - NOTE_ITEMS}` : ""}. ` +
        "Характеристики позиции — read.catalog.list_items с withCharacteristics. Ничего не записано.",
    );
  return found;
}

/**
 * Проверка строк документа УТ до записи. Указанные характеристики — requireOwnCharacteristics; не указанные у позиций с
 * учётом по характеристикам — заметка со списком. Чтения: карточки позиций (known — уже прочитаны), характеристики по
 * ссылкам — только если указаны, список владельцев — только для заметки, одним запросом.
 */
export async function characteristicNotes(
  conn: Connection,
  set: string,
  lines: readonly CharacteristicLine[],
  known?: Map<string, ODataEntity>,
): Promise<string[]> {
  if (!(await characteristicsInRows(conn, set))) {
    if (namesCharacteristic(lines))
      throw new InputError(
        `characteristicRef: у строк документа ${set} в этой базе нет характеристики. Ничего не записано.`,
      );
    return [];
  }
  const items =
    known ??
    (await readLineItems(
      conn,
      lines.map((l) => refGuid(l.nomenclatureRef)),
    ));
  const found = await requireOwnCharacteristics(conn, lines, items);
  const notes: string[] = [];
  const named = lines.flatMap((l) =>
    l.characteristicRef
      ? [
          `${nameOf(items.get(refGuid(l.nomenclatureRef).toLowerCase()), l.nomenclatureRef)} — ` +
            `«${String(found.get(refGuid(l.characteristicRef).toLowerCase())?.["Description"] ?? "")}»`,
        ]
      : [],
  );
  // Вид предпросмотра показывает характеристику ссылкой: названия — здесь.
  if (named.length) notes.push(`Характеристики в строках: ${listed([...new Set(named)], NOTE_ITEMS)}.`);

  const bare = new Map<string, { item: ODataEntity; owner: Owner }>();
  for (const l of lines) {
    if (l.characteristicRef) continue;
    const ref = refGuid(l.nomenclatureRef).toLowerCase();
    const item = items.get(ref);
    const o = item && characteristicOwner(item);
    if (o && "owner" in o) bare.set(ref, { item, owner: o.owner });
  }
  if (!bare.size) return notes;
  const shown = [...bare.values()].slice(0, NOTE_ITEMS);
  const published = (await conn.available()).has(CHARACTERISTICS_SET);
  const lists = published
    ? await listByOwner(
        conn,
        shown.map((s) => s.owner),
        NOTE_CHARACTERISTICS,
      )
    : undefined;
  const text = shown.map(({ item, owner }) => {
    const l = lists?.get(ownerKey(owner));
    const of = l?.characteristics.map((c) => `«${c.name}» (${c.ref})`).join(", ");
    return (
      `«${String(item["Description"])}»` +
      (!l
        ? ""
        : of
          ? `: ${of}${l.more ? " и другие" : ""}`
          : l.more
            ? ": список длинный — read.catalog.list_items с withCharacteristics"
            : ": характеристик ещё нет — write.catalog.create_characteristic")
    );
  });
  notes.push(
    "Товар ведётся по характеристикам, а characteristicRef в строке не указан: " +
      text.join("; ") +
      (bare.size > NOTE_ITEMS ? `; и ещё позиций: ${bare.size - NOTE_ITEMS}` : "") +
      ". Без неё остаток встанет на товар без характеристики — уточните у пользователя." +
      (published ? "" : " Справочник «Характеристики номенклатуры» не опубликован: список не показать."),
  );
  return notes;
}

// ─── Правка строк ───

/**
 * Замена строк, при которой характеристика прежней строки потерялась бы: у товара строк без характеристики стало
 * больше, чем было. Отказ с перечнем прежних характеристик.
 */
export async function refuseLostCharacteristics(
  conn: Connection,
  before: readonly Row[],
  lines: readonly CharacteristicLine[],
): Promise<void> {
  const count = (keys: string[]) => {
    const m = new Map<string, number>();
    for (const k of keys) m.set(k, (m.get(k) ?? 0) + 1);
    return m;
  };
  const bareBefore = count(before.filter((r) => !characteristicOf(r)).map(itemOf));
  const bareNow = count(
    lines.filter((l) => !l.characteristicRef).map((l) => refGuid(l.nomenclatureRef).toLowerCase()),
  );
  const lost = before.filter((r) => {
    const item = itemOf(r);
    return characteristicOf(r) && (bareNow.get(item) ?? 0) > (bareBefore.get(item) ?? 0);
  });
  if (!lost.length) return;
  const items = await readLineItems(conn, [...new Set(lost.map(itemOf))]);
  const names = new Map(
    [
      ...(await readByRefs(conn, CHARACTERISTICS_SET, lost.map(characteristicOf), [
        "Ref_Key",
        "Description",
      ])),
    ].map(([k, v]) => [k.toLowerCase(), String(v["Description"] ?? "")]),
  );
  const text = [
    ...new Set(
      lost.map((r) => {
        const c = characteristicOf(r);
        return `${nameOf(items.get(itemOf(r)), itemOf(r))} — ${names.get(c) ? `«${names.get(c)}» (${c})` : c}`;
      }),
    ),
  ];
  throw new InputError(
    `У прежних строк документа есть характеристики, а в новых строках тех же товаров characteristicRef не указан: ${listed(text, NOTE_ITEMS)}. ` +
      "Замена потеряла бы их — укажите characteristicRef в строках. Ничего не записано.",
  );
}

/**
 * Серии без удалённой строки. Серии привязаны не к номеру строки, а к товару и характеристике: undefined — у строки
 * серий нет, "ambiguous" — серии могут относиться и к оставшейся строке.
 */
export function seriesWithout(
  series: readonly Row[],
  removed: Row,
  kept: readonly Row[],
): Row[] | "ambiguous" | undefined {
  const item = itemOf(removed);
  const characteristic = characteristicOf(removed);
  // Серия без характеристики у строки с характеристикой: записана раньше, чья она — видно только по товару.
  const mine = (s: Row) =>
    itemOf(s) === item && (characteristicOf(s) === characteristic || !characteristicOf(s));
  const own = series.filter(mine);
  if (!own.length) return undefined;
  const loose = own.some((s) => characteristicOf(s) !== characteristic);
  if (kept.some((r) => itemOf(r) === item && (loose || characteristicOf(r) === characteristic)))
    return "ambiguous";
  return series.filter((s) => !mine(s));
}

/** Сохранила ли 1С характеристики строк: в ответе на создание — записанный документ. */
export function characteristicsSavedNote(sent: readonly Row[], created: ODataEntity): string | undefined {
  const saved = created["Товары"];
  if (!Array.isArray(saved)) return undefined;
  const count = (rows: readonly Row[]) => rows.filter((r) => characteristicOf(r)).length;
  const [want, got] = [count(sent), count(saved as Row[])];
  return want && got !== want
    ? `1С сохранила характеристику в ${got} строках из ${want}. Проверьте документ в 1С, прежде чем проводить.`
    : undefined;
}

/** Дописывает заметки в успешный ответ. */
export function withNotes(result: CallToolResult, added: readonly string[]): CallToolResult {
  if (!added.length || result.isError || !result.structuredContent) return result;
  const sc = result.structuredContent as Record<string, unknown>;
  return withContent(result, { ...sc, notes: [...((sc["notes"] as string[] | undefined) ?? []), ...added] });
}
