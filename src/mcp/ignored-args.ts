import type { CallToolResult } from "@modelcontextprotocol/server";
import { z } from "zod";
import { nameSimilarity } from "../odata/publication.js";
import { fail, renderJson } from "../tools/_shared.js";
import { logger } from "../logger.js";

/**
 * Нераспознанные аргументы инструментов. Схема входа отбрасывает незнакомые ключи молча: модель передала `vat` вместо
 * `vatRate` — ставка не применилась, а документ записан; `organisation` вместо `organization` — выручка по всем
 * организациям вместо одной. Отказывать не будем: лишний ключ чаще безвреден,
 * чем опасен, а отказ ломал бы клиентов, которые передают служебные поля. Вместо этого ответ называет ключи, которые
 * не применены, с похожим известным именем, если оно есть.
 *
 * SDK отдаёт обработчику уже разобранные аргументы. Исходные он видит только в validateToolInput — её и
 * оборачиваем, прикрепляя исходные аргументы к разобранным под символом (не перечисляется, в отпечаток операции и
 * журнал не попадает).
 */

const RAW = Symbol("rawToolArguments");

/** Исходные аргументы вызова, если сервер их прикрепил. */
export function rawArgumentsOf(args: unknown): Record<string, unknown> | undefined {
  if (!args || typeof args !== "object") return undefined;
  const raw = (args as Record<symbol, unknown>)[RAW];
  return raw && typeof raw === "object" ? (raw as Record<string, unknown>) : undefined;
}

let warned = false;

/**
 * Прикрепляет исходные аргументы к разобранным в каждом вызове инструмента. false — в этой версии SDK метода нет
 * (переименовали): запись работает как раньше, но о лишних ключах не говорит. Тогда — предупреждение в журнал один
 * раз; тест test/ignored-arguments.test.ts падает на такой версии SDK.
 */
export function keepRawArguments(server: object): boolean {
  const target = server as { validateToolInput?: (...a: unknown[]) => Promise<unknown> };
  const validate = target.validateToolInput;
  if (typeof validate !== "function") {
    if (!warned)
      logger.warn(
        "MCP SDK без validateToolInput: инструменты не будут называть нераспознанные аргументы (src/mcp/ignored-args.ts).",
      );
    warned = true;
    return false;
  }
  const bound = validate.bind(server);
  target.validateToolInput = async (tool: unknown, args: unknown, name: unknown) => {
    const parsed = await bound(tool, args, name);
    if (parsed && typeof parsed === "object" && args && typeof args === "object")
      Object.defineProperty(parsed, RAW, { value: args, enumerable: false });
    return parsed;
  };
  return true;
}

type Def = {
  type?: string;
  innerType?: z.ZodType;
  in?: z.ZodType;
  options?: z.ZodType[];
  element?: z.ZodType;
};
const defOf = (s: z.ZodType): Def => (s as unknown as { _zod: { def: Def } })._zod.def;

/** Схемы-объекты, которыми может быть значение (снятые обёртки: optional, default, nullable, pipe, union). */
function objectsOf(s: z.ZodType, depth = 0): Array<z.ZodObject<z.ZodRawShape>> {
  if (depth > 10) return [];
  if (s instanceof z.ZodObject) return [s as z.ZodObject<z.ZodRawShape>];
  const d = defOf(s);
  const inner = d.innerType ?? d.in;
  if (inner) return objectsOf(inner, depth + 1);
  if (d.type === "union" && d.options) return d.options.flatMap((o) => objectsOf(o, depth + 1));
  return [];
}

function arrayElementOf(s: z.ZodType, depth = 0): z.ZodType | undefined {
  if (depth > 10) return undefined;
  if (s instanceof z.ZodArray) return s.element as z.ZodType;
  const d = defOf(s);
  const inner = d.innerType ?? d.in;
  return inner ? arrayElementOf(inner, depth + 1) : undefined;
}

/** Ближайшее известное имя (сходство не меньше половины), иначе undefined. */
function closest(key: string, known: readonly string[]): string | undefined {
  let best: [string, number] | undefined;
  for (const k of known) {
    const score = nameSimilarity(key, k);
    if (score >= 0.5 && (!best || score > best[1])) best = [k, score];
  }
  return best?.[0];
}

const MAX_KEY = 60;

/**
 * Незнакомые ключи значения по схеме: «vat (возможно, vatRate)», «lines[].vat». Ключи в строках массива сводятся
 * в один путь с «[]». Значение-объект, схема которого — запись (record) или неизвестна, не проверяется.
 */
export function unknownArguments(schema: z.ZodType, value: unknown, path = ""): string[] {
  const out = new Set<string>();
  const visit = (s: z.ZodType, v: unknown, p: string) => {
    if (Array.isArray(v)) {
      const el = arrayElementOf(s);
      if (el) for (const item of v) visit(el, item, `${p}[]`);
      return;
    }
    if (!v || typeof v !== "object") return;
    const objects = objectsOf(s);
    if (!objects.length) return;
    const known = [...new Set(objects.flatMap((o) => Object.keys(o.shape)))];
    for (const [key, val] of Object.entries(v as Record<string, unknown>)) {
      const owner = objects.find((o) => Object.hasOwn(o.shape, key));
      // Ключ приходит от клиента: в ответ — не длиннее имени.
      const short = key.length > MAX_KEY ? `${key.slice(0, MAX_KEY)}…` : key;
      const at = p ? `${p}.${short}` : short;
      if (!owner) {
        const hint = closest(key, known);
        out.add(hint ? `${at} (возможно, ${hint})` : at);
        continue;
      }
      visit(owner.shape[key] as z.ZodType, val, at);
    }
  };
  visit(schema, value, path);
  return [...out];
}

/**
 * Единица в строке, которой у инструмента нет: «500 м» записалось бы как 500 тонн. Это не безвредный лишний ключ —
 * отказ до обработчика, а не заметка.
 */
const UNKNOWN_UNIT = /\[\]\.unit(?= |$)/;

/** Сколько незнакомых ключей называть: остальные — числом. */
const MAX_NAMED = 10;
const named = (keys: string[]): string =>
  keys.length > MAX_NAMED
    ? `${keys.slice(0, MAX_NAMED).join(", ")} и ещё ${keys.length - MAX_NAMED}`
    : keys.join(", ");

const NOTE = "Не распознаны и не применены";

/**
 * Обёртка обработчика: незнакомые ключи — в ответ. Успех: поле ignoredArguments и пояснение в
 * ignoredArgumentsNote; отказ — строка в конце текста. Без исходных аргументов (прямой вызов обработчика в тестах)
 * — как раньше.
 */
export function reportIgnoredArguments<A extends Record<string, unknown>, E>(
  schema: unknown,
  handler: (args: A, extra: E) => Promise<CallToolResult>,
  reading = false,
): (args: A, extra: E) => Promise<CallToolResult> {
  if (!(schema instanceof z.ZodType)) return handler;
  return async (args, extra) => {
    const raw = rawArgumentsOf(args);
    const ignored = raw ? unknownArguments(schema, raw) : [];
    if (!reading && ignored.some((path) => UNKNOWN_UNIT.test(path)))
      return fail(
        "unit в строке: этот инструмент единицы не пересчитывает. Уберите unit и укажите количество (и цену) в единице " +
          "хранения номенклатуры. Ничего не записано.",
        "refused",
      );
    const result = await handler(args, extra);
    if (!ignored.length) return result;
    const sc = result.structuredContent;
    if (result.isError || !sc || typeof sc !== "object") {
      // Отказ: записи нет, «запись идёт без них» противоречило бы ему (ревью 16.12.2026). Отдельной строкой —
      // клиенты склеивают части текста без пробела.
      const refusalNote = `${NOTE}: ${named(ignored)} — проверьте имена по описанию инструмента.`;
      const content = [...(result.content ?? [])];
      const last = content.at(-1);
      if (last?.type === "text")
        content[content.length - 1] = { ...last, text: `${last.text}\n${refusalNote}` };
      else content.push({ type: "text", text: refusalNote });
      return { ...result, content };
    }
    const note = `${NOTE}: ${named(ignored)}. ${
      reading ? "Ответ построен без них и может быть шире вопроса" : "Запись идёт без них"
    } — проверьте имена по описанию инструмента.`;
    const added = { ignoredArguments: ignored.slice(0, MAX_NAMED), ignoredArgumentsNote: note };
    // Чтение: заметка первой — ответ бывает длинным, и конец клиент может обрезать.
    const structuredContent = reading ? { ...added, ...sc } : { ...sc, ...added };
    const rendered = renderJson(sc);
    let replaced = false;
    const content = (result.content ?? []).map((item) => {
      if (item.type !== "text" || item.text !== rendered) return item;
      replaced = true;
      return { ...item, text: renderJson(structuredContent) };
    });
    // Текст подогнан под предел ответа и с JSON не совпадает — заметка отдельной строкой: модель читает текст.
    if (!replaced) content[reading ? "unshift" : "push"]({ type: "text", text: note });
    return { ...result, content, structuredContent };
  };
}
