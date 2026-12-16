import type { CallToolResult } from "@modelcontextprotocol/server";
import { fail } from "../tools/_shared.js";

/**
 * Формат дат и ссылок во входе инструментов записи. Схемы описывают их как строки, и «16.12.2026» или «Гвозди» в
 * поле Ref_Key проходили до POST: дата склеивалась с «T00:00:00» в мусор, ссылка уходила в 1С как есть (ревью
 * 16.12.2026). Проверка по именам полей — одна на все инструменты записи, отказ до записи с полем и форматом.
 *
 * Имена сверены по manifest.json: каждое поле «…Ref» и «ref» у инструментов записи — только Ref_Key (ни одно не
 * принимает название), каждое поле даты из DATE_FIELDS — YYYY-MM-DD (другой формат коннектор и раньше превращал в
 * мусор: docDate дописывает «T00:00:00»).
 */

const DATE_FIELDS: ReadonlySet<string> = new Set([
  "date",
  "paymentDueDate",
  "incomingDate",
  "paymentDate",
  "documentDate",
]);
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
const GUID_RE = /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/;

/** Поддеревья аргументов, где те же имена значат другое: реквизиты платежа в бюджет — «0», «МС.12.2026» по правилам ФНС. */
const SKIP_SUBTREES: ReadonlySet<string> = new Set(["budget"]);
/** Поля со своим форматом в схеме инструмента: момент цены — дата или дата со временем. */
const OWN_FORMAT: Readonly<Record<string, ReadonlySet<string>>> = {
  "write.pricing.create_price_setting": new Set(["date"]),
};

const isRefField = (key: string) => key === "ref" || key.endsWith("Ref");

/** Нарушения формата: «date «16.12.2026» — дата YYYY-MM-DD». Пустые значения и не-строки не проверяются. */
export function formatProblems(tool: string, args: unknown): string[] {
  const out: string[] = [];
  const own = OWN_FORMAT[tool];
  const visit = (v: unknown, path: string, top: boolean) => {
    if (Array.isArray(v)) {
      v.forEach((x) => visit(x, `${path}[]`, false));
      return;
    }
    if (!v || typeof v !== "object") return;
    for (const [k, x] of Object.entries(v as Record<string, unknown>)) {
      if (SKIP_SUBTREES.has(k)) continue;
      const at = path ? `${path}.${k}` : k;
      if (typeof x === "string" && x.trim()) {
        if (DATE_FIELDS.has(k) && !(top && own?.has(k)) && !DATE_RE.test(x.trim()))
          out.push(`${at} «${x}» — нужна дата YYYY-MM-DD`);
        else if (isRefField(k) && !GUID_RE.test(x.trim()))
          out.push(
            `${at} «${x}» — нужен Ref_Key (GUID); найдите его инструментом чтения (find_counterparty, list_items…)`,
          );
        continue;
      }
      visit(x, at, false);
    }
  };
  visit(args, "", true);
  return [...new Set(out)];
}

/** Обёртка обработчика записи: неверный формат — отказ до записи, иначе как раньше. */
export function checkInputFormat<A, E>(
  tool: string,
  handler: (args: A, extra: E) => Promise<CallToolResult>,
): (args: A, extra: E) => Promise<CallToolResult> {
  return async (args, extra) => {
    const problems = formatProblems(tool, args);
    if (problems.length) return fail(`Неверный формат: ${problems.join("; ")}. Ничего не записано.`, "input");
    return handler(args, extra);
  };
}
