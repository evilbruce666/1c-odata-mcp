import { percentOf, round2, vatAmount } from "../odata/money.js";

/**
 * Сумма в копии денежного документа Бухгалтерии. В шапке и в «Расшифровке платежа» она своя: сменили только шапку —
 * строка оставалась с прежней суммой, и по договору прошла бы она. Строка одна — меняется вместе с шапкой; как разнести
 * сумму по нескольким, знает только человек — отказ.
 */

type Row = Record<string, unknown>;
const ROWS = "РасшифровкаПлатежа";
const num = (v: unknown) => Number(v ?? 0) || 0;

/** Налог по ставке, если прежний так и посчитан; иначе — пропорционально сумме. */
function scaledVat(r: Row, was: number, now: number): number {
  const vat = num(r["СуммаНДС"]);
  const percent = percentOf(r["СтавкаНДС"]);
  if (percent && Math.abs(vatAmount(was, percent, true) - vat) < 0.015) return vatAmount(now, percent, true);
  return round2((vat * now) / was);
}

/** fields — поля копии взамен прежних (кроме заданных явно); error — текст отказа; undefined — сумму не меняли. */
export function copiedAmount(
  source: Row,
  given: Row | undefined,
): { fields: Row; notes: string[] } | { error: string } | undefined {
  if (!given || !Object.hasOwn(given, "СуммаДокумента")) return undefined;
  const was = num(source["СуммаДокумента"]);
  const now = Number(given["СуммаДокумента"]);
  if (now === was) return undefined;
  const refuse = (why: string) => ({
    error: `Копия не создана: ${why}. Создайте новый документ с нужной суммой. Ничего не записано.`,
  });
  if (!Number.isFinite(now) || now <= 0) return refuse("СуммаДокумента должна быть числом больше нуля");
  const rows = Array.isArray(source[ROWS]) ? (source[ROWS] as Row[]) : [];
  if (rows.length > 1)
    return refuse(
      `в «Расшифровке платежа» строк ${rows.length}, как разнести по ним новую сумму, неизвестно`,
    );
  // Ведомости, НДФЛ, налоговый агент: суммы по людям и налогам из одной суммы документа не вывести.
  const other = Object.entries(source).find(
    ([k, v]) =>
      k !== ROWS &&
      Array.isArray(v) &&
      (v as Row[]).some((r) => Object.entries(r).some(([f, x]) => f.startsWith("Сумма") && num(x))),
  );
  if (other) return refuse(`суммы есть и в таблице «${other[0]}»`);
  const row = rows[0];
  const linked = ["СуммаУслуг", "СуммаВозврата"].find((f) => num(source[f]) || num(row?.[f]));
  if (linked) return refuse(`${linked} (комиссия или возврат) относится к прежней сумме`);

  const fields: Row = {};
  const notes: string[] = [];
  if (row) {
    const paid = num(row["СуммаПлатежа"]);
    const next: Row = { ...row, СуммаПлатежа: now };
    if (paid) {
      const settled = num(row["СуммаВзаиморасчетов"]);
      if (settled) next["СуммаВзаиморасчетов"] = settled === paid ? now : round2((settled * now) / paid);
      if (num(row["СуммаНДС"])) next["СуммаНДС"] = scaledVat(row, paid, now);
    }
    fields[ROWS] = [next];
    notes.push("Сумма в строке «Расшифровки платежа» изменена вместе с суммой документа.");
  }
  if (num(source["СуммаНДС"]) && was && !Object.hasOwn(given, "СуммаНДС"))
    fields["СуммаНДС"] = scaledVat(source, was, now);
  if (source["НазначениеПлатежа"] && !Object.hasOwn(given, "НазначениеПлатежа"))
    notes.push("Назначение платежа — как в образце: если в нём названы сумма или НДС, исправьте его.");
  return { fields, notes };
}
