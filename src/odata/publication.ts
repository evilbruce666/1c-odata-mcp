import type { Connection } from "../context.js";
import { resolveEntity } from "../config/mapping.js";
import { SYNONYMS } from "../config/synonyms.js";
import { noAccountingRefusal, unfRetail } from "./configuration.js";

/**
 * Требуемый объект отсутствует в доступной OData-схеме. guard() превращает ошибку
 * в подсказку по «Составу», имени объекта, конфигурации и правам.
 */
export class NotPublishedError extends Error {
  readonly missing: Array<{ label: string; candidates: readonly string[] }>;
  /**
   * Текст вместо совета опубликовать объект: когда объекта нет в самой конфигурации, а данные есть в другом
   * инструменте (в УТ нет Хозрасчётного — остатки в регистре склада).
   */
  readonly instead: string | undefined;
  /** Опубликованные объекты того же вида с похожим именем — когда имя задал пользователь (возможно, угадал). */
  readonly similar: readonly string[];
  constructor(
    missing: Array<{ label: string; candidates: readonly string[] }>,
    instead?: string,
    similar: readonly string[] = [],
  ) {
    super("Требуемые объекты отсутствуют в доступной OData-схеме");
    this.name = "NotPublishedError";
    this.missing = missing;
    this.instead = instead;
    this.similar = similar;
  }
}

/**
 * Возвращает имя опубликованного EntitySet среди кандидатов или бросает
 * NotPublishedError с человекочитаемым ярлыком.
 */
export async function requireEntity(
  conn: Connection,
  candidates: readonly string[],
  label: string,
): Promise<string> {
  const known = resolveEntity(candidates, await conn.available());
  if (known) return known;
  // Регистр бухгалтерии и план счетов в Управлении торговлей отсутствуют в самой конфигурации: совет опубликовать их
  // неверен, отказ ведёт к инструментам, которые в такой базе работают.
  const accounting = candidates.some((c) => /^(AccountingRegister|ChartOfAccounts)_/.test(c));
  const refusal =
    accounting && (await noAccountingRefusal(conn, "Этот инструмент работает по бухгалтерскому учёту."));
  if (refusal) throw new NotPublishedError([{ label, candidates }], refusal);
  const added = await afterRecheck(conn, candidates);
  if (added) return added;
  throw new NotPublishedError([{ label, candidates }]);
}

/** Не чаще раза в минуту: столько после чтения схемы повторный отказ строится на той же. */
export const RECHECK_AFTER_MS = 60_000;

/** Объект, появившийся в «Составе OData» после того, как схему прочитали. */
async function afterRecheck(conn: Connection, candidates: readonly string[]): Promise<string | undefined> {
  if (!(await conn.client?.refreshIfOlderThan?.(RECHECK_AFTER_MS))) return undefined;
  return resolveEntity(candidates, await conn.available());
}

/** Как requireEntity — для имени объекта, которое задал пользователь. */
export async function requirePublished(conn: Connection, entitySet: string, label?: string): Promise<void> {
  const available = await conn.available();
  if (available.has(entitySet) || (await afterRecheck(conn, [entitySet]))) return;
  ensurePublished(available, entitySet, label);
}

/**
 * Отказ инструмента, который построен на объектах Бухгалтерии, в базе без бухучёта (УТ, Розница, УНФ): вместо совета
 * опубликовать их — что в такой базе работает. what — одна фраза: на чём построен инструмент.
 */
export async function refuseOnTrade(conn: Connection, label: string, what: string): Promise<void> {
  const refusal = await noAccountingRefusal(conn, what);
  if (refusal) throw new NotPublishedError([{ label, candidates: [] }], refusal);
}

/**
 * Инструмент, у которого ветки для Розницы и УНФ ещё нет, а одноимённые объекты УТ в такой базе устроены иначе (запрос
 * полей УТ дал бы 400): отказ до запроса. Убирается, когда у инструмента появляется ветка УНФ.
 */
export async function refuseOnUnfPending(conn: Connection, label: string): Promise<void> {
  if (await unfRetail(conn))
    throw new NotPublishedError(
      [{ label, candidates: [] }],
      `${label}: для 1С:Розница и Управления нашей фирмой этот отчёт ещё не поддержан — объекты там устроены иначе, ` +
        "чем в Управлении торговлей.",
    );
}

/** Отказ, если конкретного EntitySet нет в переданном наборе; с перечитыванием схемы — requirePublished. */
function ensurePublished(available: ReadonlySet<string>, entitySet: string, label?: string): void {
  if (!available.has(entitySet)) {
    throw new NotPublishedError(
      [{ label: label ?? entitySet, candidates: [entitySet] }],
      undefined,
      similarNames(available, entitySet),
    );
  }
}

/** Пары соседних букв имени — для сходства имён, которые отличаются окончанием или одним словом. */
function bigrams(s: string): Set<string> {
  const out = new Set<string>();
  for (let i = 0; i < s.length - 1; i++) out.add(s.slice(i, i + 2));
  return out;
}

/**
 * Сходство двух имён от 0 до 1: доля общих пар букв (коэффициент Дайса), а вхождение одного имени длиной от 4 букв
 * в другое — не меньше 0,75. Регистр не важен.
 */
export function nameSimilarity(a: string, b: string): number {
  const x = a.toLowerCase();
  const y = b.toLowerCase();
  const mine = bigrams(x);
  const theirs = bigrams(y);
  let common = 0;
  for (const g of mine) if (theirs.has(g)) common++;
  const dice = mine.size + theirs.size ? (2 * common) / (mine.size + theirs.size) : 0;
  const contains = x.length >= 4 && y.length >= 4 && (y.includes(x) || x.includes(y));
  return contains ? Math.max(dice, 0.75) : dice;
}

/**
 * До трёх опубликованных объектов того же вида (Document_, Catalog_…) с похожим именем: модель часто угадывает имя
 * из другой конфигурации, и без подсказки отказ читается как «нет доступа». Таблицы документов (…_Товары) не
 * предлагаются, если спрашивали не таблицу. Похожесть — общие пары букв (не меньше половины) или вхождение одного
 * имени в другое.
 */
export function similarNames(available: ReadonlySet<string>, entitySet: string): string[] {
  const cut = entitySet.indexOf("_");
  if (cut < 0) return [];
  const kind = entitySet.slice(0, cut + 1);
  const name = entitySet.slice(cut + 1).toLowerCase();
  const wantTable = name.includes("_");
  const scored: Array<[string, number]> = [];
  for (const set of available) {
    if (!set.startsWith(kind) || set === entitySet) continue;
    const other = set.slice(kind.length).toLowerCase();
    if (!wantTable && other.includes("_")) continue;
    const score = nameSimilarity(name, other);
    if (score >= 0.5) scored.push([set, score]);
  }
  return scored
    .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
    .slice(0, 3)
    .map(([set]) => set);
}

const KINDS: Readonly<Record<string, string>> = {
  Catalog: "справочник",
  Document: "документ",
  InformationRegister: "регистр сведений",
  AccumulationRegister: "регистр накопления",
  AccountingRegister: "регистр бухгалтерии",
  ChartOfAccounts: "план счетов",
  ChartOfCharacteristicTypes: "план видов характеристик",
};

/**
 * Объект так, как его искать в «Составе OData»: вид и название, в скобках техническое имя. Таблица записей регистра
 * («…_RecordType») в составе отдельно не отмечается — называется сам регистр. Без проверенного названия — только имя.
 */
export function describeObject(entitySet: string): string {
  const name = entitySet.replace(/_RecordType$/, "");
  const synonym = SYNONYMS[name];
  const kind = KINDS[name.slice(0, name.indexOf("_"))];
  if (!synonym || !kind) return name;
  const title =
    synonym.bp && synonym.ut
      ? `«${synonym.bp}» (в Управлении торговлей — «${synonym.ut}»)`
      : `«${synonym.bp ?? synonym.ut ?? synonym.unf}»`;
  return `${kind} ${title} [${name}]`;
}

/** Собирает текст вежливого фоллбэка по списку недостающих объектов. */
export function publicationHelp(
  missing: NotPublishedError["missing"],
  similar: readonly string[] = [],
): string {
  const guess = similar.length
    ? `Если имя объекта задано неверно — в этой базе есть похожие: ${similar.map(describeObject).join(", ")}. ` +
      "Сверьте имя (read.schema.list_entities); если имя верное, объект не опубликован — см. ниже.\n"
    : "";
  const lines = missing
    .map((m) => `  • ${m.label}: ${[...new Set(m.candidates.map(describeObject))].join(" или ")}`)
    .join("\n");
  return (
    guess +
    "Эти объекты 1С отсутствуют в доступной OData-схеме, поэтому операция недоступна. " +
    "Добавьте их в 1С: «Все функции → Обработки → Настройка стандартного интерфейса OData → вкладка Состав», затем сохраните:\n" +
    lines +
    "\nНазвания — как в типовых конфигурациях; в вашем релизе они могут отличаться, в скобках — техническое имя." +
    "\nПосле сохранения подождите минуту и повторите запрос: перед отказом коннектор перечитывает схему." +
    "\nВозможны также другое имя объекта, его отсутствие в этой конфигурации или ограничения прав."
  );
}
