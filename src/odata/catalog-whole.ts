import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { AggregateOverflowError, fetchAllForAggregation } from "./aggregate.js";
import { cached } from "./cache.js";
import { buildQuery, cmp, odataGuid, or } from "./query.js";

/**
 * Справочник целиком или по ссылкам — по цене в запросах к 1С. Документ на 300 строк при справочнике на 60 тыс.
 * позиций читал его целиком (13 страниц по 5000) дороже, чем пачками ссылок (6 запросов названий), а перемещение —
 * дважды: для названий и для проверки серий (ревью пачки Б). Теперь число позиций — одним запросом ($inlinecount,
 * кэш 10 минут), и справочник целиком читается, только если страниц меньше, чем пачек; прочитанный справочник общий
 * для названий и серий одного предпросмотра (кэш 60 секунд). Число не узнать — по ссылкам: ошибка оценки стоит
 * нескольких запросов, а не отказа.
 */

/** Позиций на странице чтения справочника целиком: строки короткие (3–4 поля). */
export const WHOLE_CATALOG_PAGE = 5000;
const COUNT_TTL_MS = 10 * 60_000;
const COUNT_FAILURE_TTL_MS = 60_000;
const countFailedAt = new WeakMap<object, Map<string, number>>();
/**
 * Справочник общий для названий и серий предпросмотра и для вызовов в ближайшие 60 с (подтверждение, следующий
 * документ): прочитанное только показывается (названия, заметка о сериях), позиции вне него — по ссылкам.
 */
const BRIEF_TTL_MS = 60_000;

async function propsOf(conn: Connection, set: string): Promise<Set<string>> {
  return new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name) ?? []);
}

/**
 * Позиций (не папок) в справочнике; undefined — 1С не сказала. Ответ 1С (с числом или без) запоминается на 10 минут.
 * Сбой запроса (таймаут, обрыв) — только на минуту: один сбой не переводит большие документы на пачки ссылок на 10
 * минут (ревью: около 70 запросов вместо 9), а постоянный сбой не повторяется дважды в одном предпросмотре (названия
 * и серии) и не ждёт таймаута на каждом.
 */
export async function catalogItemCount(conn: Connection, set: string): Promise<number | undefined> {
  const failed = countFailedAt.get(conn)?.get(set);
  if (failed !== undefined && Date.now() - failed < COUNT_FAILURE_TTL_MS) return undefined;
  try {
    return await cached(
      conn,
      `catalog-count:${set}`,
      async () => {
        const props = await propsOf(conn, set);
        const page = await conn.client.getCollection<ODataEntity>(
          `${set}${buildQuery({
            ...(props.has("IsFolder") ? { filter: cmp("IsFolder", "eq", "false") } : {}),
            select: ["Ref_Key"],
            top: 1,
            count: true,
          })}`,
        );
        const n = Number(page["odata.count"]);
        return Number.isFinite(n) && page["odata.count"] !== undefined ? n : undefined;
      },
      COUNT_TTL_MS,
    );
  } catch {
    // cached не хранит ошибку загрузки; помним сбой минуту.
    const marks = countFailedAt.get(conn) ?? new Map<string, number>();
    marks.set(set, Date.now());
    countFailedAt.set(conn, marks);
    return undefined;
  }
}

/** Когда справочник прочитан целиком (для кэша readCatalogBrief): свежий — бесплатен. */
const briefAt = new WeakMap<object, Map<string, number>>();

/**
 * Справочник целиком дешевле пачек ссылок по chunk: он уже прочитан (кэш 60 с) или страниц меньше, чем пачек, и
 * справочник помещается в предел.
 */
export async function wholeCatalogCheaper(
  conn: Connection,
  set: string,
  refs: number,
  chunk: number,
): Promise<boolean> {
  const at = briefAt.get(conn)?.get(set);
  if (at !== undefined && Date.now() - at < BRIEF_TTL_MS) return true;
  const n = await catalogItemCount(conn, set);
  if (n === undefined || n > conn.behavior.analyticsMaxRows) return false;
  return Math.floor(n / WHOLE_CATALOG_PAGE) + 1 < Math.ceil(refs / chunk);
}

/** Поля краткого чтения: названия предпросмотра, вид (серии) и признаки характеристик — одним чтением на всех. */
const BRIEF_FIELDS = [
  "Ref_Key",
  "Description",
  "Code",
  "ВидНоменклатуры_Key",
  "ИспользованиеХарактеристик",
  "ВладелецХарактеристик_Key",
];

/**
 * Позиции справочника кратко (BRIEF_FIELDS — что опубликовано); ключ — Ref_Key в нижнем регистре. Переполнение предела выборки — AggregateOverflowError (вызывающий читает по ссылкам).
 */
export function readCatalogBrief(conn: Connection, set: string): Promise<Map<string, ODataEntity>> {
  return cached(
    conn,
    `catalog-brief:${set}`,
    async () => {
      const started = Date.now();
      const props = await propsOf(conn, set);
      const select = BRIEF_FIELDS.filter((f) => props.has(f));
      const { rows } = await fetchAllForAggregation(
        conn,
        set,
        { ...(props.has("IsFolder") ? { filter: cmp("IsFolder", "eq", "false") } : {}), select },
        undefined,
        WHOLE_CATALOG_PAGE,
      );
      const marks = briefAt.get(conn) ?? new Map<string, number>();
      marks.set(set, started); // с начала чтения, как и запись кэша: иначе окно, где метка свежа, а кэш нет
      briefAt.set(conn, marks);
      return new Map(rows.map((r) => [String(r["Ref_Key"]).toLowerCase(), r]));
    },
    BRIEF_TTL_MS,
  );
}

/** Ссылок в одном запросе — как у названий предпросмотра (preview-view): 50 проходит в Scloud и на копии УТ. */
const REF_CHUNK = 50;
/** С этого числа ссылок справочник может читаться целиком — если так дешевле (wholeCatalogCheaper). */
const WHOLE_SET_FROM = 200;

/**
 * Поля строк справочника по ссылкам; ключ — Ref_Key в нижнем регистре. Пачками: длинный отбор «or» 1С не примет (как у
 * цен). Много ссылок — справочник целиком: документ на 1000 позиций читал номенклатуру 50 запросами (около минуты в
 * облачной 1С), справочник на 15 тыс. — 3 запроса, если страниц меньше, чем пачек. select — из BRIEF_FIELDS.
 */
export async function readBriefByRefs(
  conn: Connection,
  set: string,
  refs: readonly string[],
  select: string[],
): Promise<Map<string, ODataEntity>> {
  let list = [...new Set(refs.map((r) => r.toLowerCase()))];
  const out = new Map<string, ODataEntity>();
  if (
    list.length >= WHOLE_SET_FROM &&
    (await wholeCatalogCheaper(conn, set, list.length, REF_CHUNK).catch(() => false))
  )
    try {
      // Справочник целиком — общий с названиями предпросмотра (readCatalogBrief, кэш 60 с).
      const all = await readCatalogBrief(conn, set);
      const missing: string[] = [];
      for (const ref of list) {
        const r = all.get(ref);
        if (r) out.set(ref, r);
        else missing.push(ref); // заведена после чтения справочника — по ссылке
      }
      list = missing;
    } catch (e) {
      // Справочник больше предела выборки — по ссылкам, как раньше.
      if (!(e instanceof AggregateOverflowError)) throw e;
    }
  for (let i = 0; i < list.length; i += REF_CHUNK) {
    const { value } = await conn.client.getCollection<ODataEntity>(
      `${set}${buildQuery({
        filter: or(...list.slice(i, i + REF_CHUNK).map((r) => cmp("Ref_Key", "eq", odataGuid(r)))),
        select,
      })}`,
    );
    for (const r of value) out.set(String(r["Ref_Key"]).toLowerCase(), r);
  }
  return out;
}
