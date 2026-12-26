import type { CallToolResult } from "@modelcontextprotocol/server";
import { fail } from "../tools/_shared.js";

/**
 * Формат дат во входе инструментов записи. Схемы описывают их как строки, и «16.12.2026» проходило до POST: дата
 * склеивалась с «T00:00:00» в мусор (ревью 16.12.2026). Проверка по именам полей — одна на все инструменты записи:
 * в начале не дата — отказ до записи; дата с любым хвостом (время, пояс) — приводится к дню, как и раньше делали
 * обработчики УТ (ревью 16.12.2026: отказ по формату резал входы, которые работали).
 *
 * Ссылки здесь не проверяются (часть полей «…Ref» принимает и название, cashRef в УТ), только приводятся: «{guid}»,
 * «'guid'» и пробелы вокруг — к голому GUID (1С в Бухгалтерии отвечала 400 на скобки, живая проверка ip 16.12.2026).
 * Название остаётся как есть. В обработчиках УТ ссылку дополнительно проверяет refGuid (odata/query.ts).
 */

const DATE_FIELDS: ReadonlySet<string> = new Set([
  "date",
  "paymentDueDate",
  "incomingDate",
  "paymentDate",
  "documentDate",
  "registrationDate",
  "taxRegistrationDate",
  "birthDate",
]);
/** Поля-даты с именем, которое у других инструментов может значить другое. */
const TOOL_DATE_FIELDS: Readonly<Record<string, ReadonlySet<string>>> = {
  "write.organization.set_responsible_person": new Set(["from"]),
};
/**
 * День в начале строки: «2026-12-16», «2026-12-16T00:00:00» (так отдаёт чтение), «…Z», «…+03:00», «2026-12-16 10:30».
 * Хвост отбрасывается, как раньше в обработчиках УТ (первые 10 символов): отказ — только когда в начале не дата.
 */
const DATE_RE = /^(\d{4})-(\d{2})-(\d{2})(?![\d])/;

const isRefField = (key: string) => key === "ref" || key.endsWith("Ref");
const WRAPPED_GUID_RE =
  /^\s*['{]*\s*([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})\s*['}]*\s*$/;

/** Поддеревья аргументов, где те же имена значат другое: реквизиты платежа в бюджет — «0», «МС.12.2026» по правилам ФНС. */
const SKIP_SUBTREES: ReadonlySet<string> = new Set(["budget"]);
/** Поля со своим форматом в схеме инструмента: момент цены — дата или дата со временем. */
const OWN_FORMAT: Readonly<Record<string, ReadonlySet<string>>> = {
  "write.pricing.create_price_setting": new Set(["date"]),
};

/** «2026-12-16» из допустимой записи даты; undefined — формат неверный или такого дня нет. */
function dayOf(value: string): string | undefined {
  const m = DATE_RE.exec(value.trim());
  if (!m) return undefined;
  const [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])];
  const probe = new Date(Date.UTC(y, mo - 1, d));
  if (probe.getUTCFullYear() !== y || probe.getUTCMonth() !== mo - 1 || probe.getUTCDate() !== d)
    return undefined;
  return `${m[1]}-${m[2]}-${m[3]}`;
}

/**
 * Даты аргументов: нарушения («date «16.12.2026» — нужна дата YYYY-MM-DD») и аргументы с датами, приведёнными к дню, и
 * ссылками без скобок и кавычек.
 * Пустые значения и не-строки не трогаются; объект без изменений возвращается тем же.
 */
export function normalizeDates(tool: string, args: unknown): { problems: string[]; args: unknown } {
  const problems: string[] = [];
  const own = OWN_FORMAT[tool];
  const extra = TOOL_DATE_FIELDS[tool];
  const visit = (v: unknown, path: string, top: boolean): unknown => {
    if (Array.isArray(v)) {
      let changed = false;
      const out = v.map((x) => {
        const y = visit(x, `${path}[]`, false);
        if (y !== x) changed = true;
        return y;
      });
      return changed ? out : v;
    }
    if (!v || typeof v !== "object") return v;
    let copy: Record<string, unknown> | undefined;
    for (const [k, x] of Object.entries(v as Record<string, unknown>)) {
      if (SKIP_SUBTREES.has(k)) continue;
      const at = path ? `${path}.${k}` : k;
      let y: unknown = x;
      if (typeof x === "string") {
        if (x.trim() && (DATE_FIELDS.has(k) || (top && extra?.has(k))) && !(top && own?.has(k))) {
          const day = dayOf(x);
          if (!day) problems.push(`${at} «${x}» — нужна дата YYYY-MM-DD`);
          else y = day;
        } else if (isRefField(k)) {
          const guid = WRAPPED_GUID_RE.exec(x)?.[1];
          if (guid) y = guid;
        }
      } else y = visit(x, at, false);
      if (y !== x) {
        copy ??= { ...(v as Record<string, unknown>) };
        copy[k] = y;
      }
    }
    return copy ?? v;
  };
  const out = visit(args, "", true);
  return { problems: [...new Set(problems)], args: out };
}

/** Нарушения формата дат (для тестов и описаний). */
export function formatProblems(tool: string, args: unknown): string[] {
  return normalizeDates(tool, args).problems;
}

/** Обёртка обработчика записи: неверная дата — отказ до записи; дата — к дню, ссылка — без скобок; иначе как раньше. */
export function checkInputFormat<A, E>(
  tool: string,
  handler: (args: A, extra: E) => Promise<CallToolResult>,
): (args: A, extra: E) => Promise<CallToolResult> {
  return async (args, extra) => {
    const { problems, args: normalized } = normalizeDates(tool, args);
    if (problems.length) return fail(`Неверный формат: ${problems.join("; ")}. Ничего не записано.`, "input");
    return handler(normalized as A, extra);
  };
}
