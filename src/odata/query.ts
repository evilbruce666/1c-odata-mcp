import { InputError } from "../errors.js";

/**
 * Типобезопасный билдер OData-запросов (v3).
 *
 * Пользовательский ввод НИКОГДА не склеивается в $filter напрямую —
 * только через эти хелперы с корректным экранированием. Это защита
 * от инъекций в запрос и от сломанного синтаксиса.
 */

/** Экранирует строковый литерал OData: одинарная кавычка удваивается. */
export function odataString(value: string): string {
  return `'${value.replace(/'/g, "''")}'`;
}

const GUID_RE = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;
/** Тип составного поля, значение которого — Ref_Key объекта (не перечисление и не примитив). */
const REF_TYPE_RE =
  /^StandardODATA\.(Catalog|Document|ChartOfAccounts|ChartOfCharacteristicTypes|ChartOfCalculationTypes|ExchangePlan|BusinessProcess|Task)_/;
const REF_HINT = "нужен Ref_Key (GUID); найдите его инструментом чтения (find_counterparty, list_items…)";

/** GUID-литерал OData v3: guid'xxxxxxxx-...'. Не GUID — InputError: значение пришло от вызывающего. */
export function odataGuid(value: string): string {
  const v = value.trim().replace(/[{}]/g, "");
  if (!GUID_RE.test(v)) throw new InputError(`Ссылка «${value}» — ${REF_HINT}.`);
  return `guid'${v}'`;
}

/**
 * Ref_Key из входа инструмента для записи в 1С: снимает фигурные скобки, кавычки и пробелы. Не GUID — InputError до
 * записи (ревью 16.12.2026: проверка там, где ссылка попадает в запись, а не по имени поля — часть полей «…Ref»
 * принимает и название).
 */
export function refGuid(value: string): string {
  const v = value.replace(/[{}']/g, "").trim();
  if (!GUID_RE.test(v)) throw new InputError(`Ссылка «${value}» — ${REF_HINT}. Ничего не записано.`);
  return v;
}

/**
 * Ссылки тела записи (поля «…_Key» и составные «Поле» + «Поле_Type»), значение которых не GUID: «Договор_Key «Ромашка»». Пустые строки не проверяются. Клиент
 * отказывает по ним до POST/PATCH: такая ссылка в 1С — мусор, а не объект.
 */
export function invalidKeyFields(body: unknown): string[] {
  const out = new Set<string>();
  const visit = (v: unknown) => {
    if (Array.isArray(v)) return v.forEach(visit);
    if (!v || typeof v !== "object") return;
    const o = v as Record<string, unknown>;
    for (const [k, x] of Object.entries(o)) {
      if (typeof x === "string") {
        // «…_Key» и составная ссылка «Поле» + «Поле_Type» на объект (Контрагент, ДокументОснование): значение —
        // Ref_Key. Перечисление в составном поле (субконто «Виды платежей в бюджет»: «Налог») — не ссылка.
        const isRef = k.endsWith("_Key") || REF_TYPE_RE.test(String(o[`${k}_Type`] ?? ""));
        if (isRef && x.trim() && !GUID_RE.test(x.trim())) out.add(`${k} «${x}»`);
      } else visit(x);
    }
  };
  visit(body);
  return [...out];
}

/** InputError по полям «…_Key» тела записи, если они не GUID; иначе ничего. */
export function assertKeyFields(body: unknown): void {
  const bad = invalidKeyFields(body);
  if (bad.length)
    throw new InputError(`Неверная ссылка: ${bad.join("; ")} — ${REF_HINT}. Ничего не записано.`);
}

/**
 * Условие «поле содержит подстроку» (OData v3: substringof). 1С выполняет его как ПОДОБНО: % и _ совпадают с чем
 * угодно, [...] — класс символов, а обратная косая черта без пары даёт 400. На живой базе запрос «_» вернул всех
 * контрагентов, поэтому такие символы экранируются: их совпадения были бы ложными и молчаливыми.
 */
export function contains(field: string, substr: string): string {
  const literal = substr.replace(/\\/g, "\\\\").replace(/[%_[]/g, "[$&]");
  return `substringof(${odataString(literal)}, ${field})`;
}

export type Comparison = "eq" | "ne" | "gt" | "ge" | "lt" | "le";

/** Бинарное условие: <field> <op> <literal>. literal уже должен быть экранирован. */
export function cmp(field: string, op: Comparison, literal: string): string {
  return `${field} ${op} ${literal}`;
}

export function and(...parts: Array<string | undefined>): string {
  return parts.filter(Boolean).join(" and ");
}

export function or(...parts: Array<string | undefined>): string {
  const items = parts.filter(Boolean);
  return items.length > 1 ? `(${items.join(" or ")})` : items.join(" or ");
}

/** Опции OData-запроса. */
export interface QueryOptions {
  select?: string[];
  filter?: string;
  orderby?: string;
  top?: number;
  skip?: number;
  expand?: string[];
  /** Запросить общее число записей (odata.count). */
  count?: boolean;
}

/**
 * Кодирует значение параметра для 1С OData.
 *
 * ВАЖНО: используем encodeURIComponent, а НЕ URLSearchParams. Последний
 * кодирует пробел как '+', а 1С внутри $filter НЕ декодирует '+' в пробел
 * (отвечает 400). encodeURIComponent кодирует пробел как %20 — это работает.
 * Ключи параметров ($filter и т.п.) оставляем без кодирования.
 */
function encodeValue(v: string): string {
  return encodeURIComponent(v);
}

/**
 * Собирает query-string из опций. $format=json добавляется всегда.
 * Возвращает строку вида "?$top=100&$filter=...".
 */
export function buildQuery(opts: QueryOptions): string {
  const parts: string[] = ["$format=json"];

  if (opts.select?.length) parts.push(`$select=${encodeValue(opts.select.join(","))}`);
  if (opts.filter) parts.push(`$filter=${encodeValue(opts.filter)}`);
  if (opts.orderby) parts.push(`$orderby=${encodeValue(opts.orderby)}`);
  if (typeof opts.top === "number") parts.push(`$top=${opts.top}`);
  if (typeof opts.skip === "number") parts.push(`$skip=${opts.skip}`);
  if (opts.expand?.length) parts.push(`$expand=${encodeValue(opts.expand.join(","))}`);
  if (opts.count) parts.push("$inlinecount=allpages");

  return `?${parts.join("&")}`;
}
