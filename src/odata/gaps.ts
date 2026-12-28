import { AsyncLocalStorage } from "node:async_hooks";
import { logger } from "../logger.js";
import { ODataError } from "./errors.js";

/**
 * Неполнота ответа, которую инструмент пережил: названия не прочитались, счёт подобран без групп. Раньше такой сбой
 * проглатывался, и ответ без него не отличался от полного. Обёртка сервера собирает пометки вызова в одну заметку.
 */
const store = new AsyncLocalStorage<Set<string>>();

/** Выполняет вызов и возвращает его вместе с пометками о неполноте. */
export async function collectGaps<T>(fn: () => Promise<T>): Promise<{ result: T; gaps: string[] }> {
  const gaps = new Set<string>();
  const result = await store.run(gaps, fn);
  return { result, gaps: [...gaps] };
}

/** Объекта нет — это ответ 1С, а не сбой; остальное (таймаут, права, сеть) называем. */
export function reportGap(what: string, error: unknown): void {
  if (error instanceof ODataError && error.kind === "not_found") return;
  logger.warn({ what, err: error instanceof Error ? error.message : String(error) }, "ответ неполный");
  store.getStore()?.add(what);
}

/** Названия, без которых ответ верен, но неудобен: сбой — пустая карта и пометка. */
export async function namesOrGap(
  what: string,
  names: Promise<Map<string, string>>,
): Promise<Map<string, string>> {
  try {
    return await names;
  } catch (e) {
    reportGap(`не прочитаны названия: ${what}`, e);
    return new Map();
  }
}
