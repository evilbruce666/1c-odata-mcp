import type { CallToolResult } from "@modelcontextprotocol/server";
import { withContent } from "../tools/_shared.js";

/**
 * Параметры, которые инструмент принял, но сборщик документа ни разу не прочитал: для этого вида документа, операции
 * или конфигурации они не нужны. Список по каждому документу вручную устаревал — параметр терялся молча. Здесь читает
 * сам сборщик, и новый параметр попадает в ответ без отдельной строки кода.
 *
 * Прочитан — ещё не значит записан: сборщик не должен читать параметр «на всякий случай» и копировать объект целиком.
 */
export interface Tracked<T extends object> {
  input: T;
  /** Имена непрочитанных параметров; у строк — «lines[].имя». */
  unused: () => string[];
}

type Row = Record<string, unknown>;

const reads = <T extends object>(target: T, seen: Set<string>): T =>
  new Proxy(target, {
    get(t, key, receiver) {
      if (typeof key === "string") seen.add(key);
      return Reflect.get(t, key, receiver) as unknown;
    },
  });

const given = (row: object): string[] =>
  Object.entries(row)
    .filter(([, v]) => v !== undefined)
    .map(([k]) => k);

export function tracked<T extends object>(source: T): Tracked<T> {
  const seen = new Set<string>();
  const seenInLines = new Set<string>();
  const lines = (source as { lines?: unknown }).lines;
  const rows = Array.isArray(lines) ? (lines as Row[]) : [];
  const input = rows.length ? { ...source, lines: rows.map((l) => reads(l, seenInLines)) } : source;
  return {
    input: reads(input, seen),
    unused: () => [
      ...given(source).filter((k) => !seen.has(k)),
      ...[...new Set(rows.flatMap(given))].filter((k) => !seenInLines.has(k)).map((k) => `lines[].${k}`),
    ],
  };
}

/** Заметка о непрочитанных параметрах. names — как параметр сборщика называется у инструмента. */
export function withUnusedNote(
  result: CallToolResult,
  unused: readonly string[],
  names: Readonly<Record<string, string>> = {},
): CallToolResult {
  const data = result.structuredContent as Row | undefined;
  if (!unused.length || result.isError || !data) return result;
  const note =
    `Не применены: ${unused.map((k) => names[k] ?? k).join(", ")} — в этом документе для них нет места или выбранной ` +
    "операции они не нужны.";
  return withContent(result, { ...data, notes: [...((data["notes"] as string[] | undefined) ?? []), note] });
}
