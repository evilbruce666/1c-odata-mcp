import { percentOf, round2, vatAmount } from "../odata/money.js";

/**
 * Сумма в копии денежного документа Бухгалтерии. В шапке и в «Расшифровке платежа» она своя: сменили только шапку —
 * строка оставалась с прежней суммой, и по договору прошла бы она. Строка одна — меняется вместе с шапкой; как разнести
 * сумму по нескольким, знает только человек — отказ.
 */

type Row = Record<string, unknown>;
const ROWS = "РасшифровкаПлатежа";
const num = (v: unknown) => Number(v ?? 0) || 0;

/** Налог новой суммы: по ставке, а у расчётной — пропорционально. undefined — ставка новая, и посчитать её нечем. */
function newVat(r: Row, was: number, now: number, rate: unknown): number | undefined {
  const vat = num(r["СуммаНДС"]);
  const percent = percentOf(rate ?? r["СтавкаНДС"]);
  // Прежний налог посчитан не по ставке — его поправил бухгалтер: меняем пропорционально. Ноль при ставке — след старой
  // ошибки (1С через OData налог не считает), его считаем заново.
  if (
    rate === undefined &&
    vat &&
    was &&
    (!percent || Math.abs(vatAmount(was, percent, true) - vat) >= 0.015)
  )
    return round2((vat * now) / was);
  return percent === undefined ? (rate === undefined ? 0 : undefined) : vatAmount(now, percent, true);
}

/** Поля книги доходов и расходов: «Графа4_УСН», «ДоходыУСН», «НДС_УСН»… */
const USN = /УСН$/;

/**
 * source — документ без служебных ключей (stripForCopy), given — правки шапки. fields — поля копии взамен прежних (кроме
 * заданных явно); error — текст отказа; undefined — сумму и ставку не меняли.
 */
export function copiedAmount(
  source: Row,
  given: Row | undefined,
): { fields: Row; notes: string[] } | { error: string } | undefined {
  if (!given) return undefined;
  const has = (f: string) => Object.hasOwn(given, f);
  const was = num(source["СуммаДокумента"]);
  const now = has("СуммаДокумента") ? Number(given["СуммаДокумента"]) : was;
  const rate =
    has("СтавкаНДС") && given["СтавкаНДС"] !== source["СтавкаНДС"] ? given["СтавкаНДС"] : undefined;
  if (now === was && rate === undefined) return undefined;
  const refuse = (why: string) => ({
    error: `Копия не создана: ${why}. Создайте новый документ с нужной суммой. Ничего не записано.`,
  });
  if (typeof given["СуммаДокумента"] === "boolean" || !Number.isFinite(now) || now <= 0)
    return refuse("СуммаДокумента должна быть числом больше нуля");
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

  /** Поля одной записи (шапки или строки) по новой сумме; строка — что пересчитать нельзя. */
  const recount = (r: Row, sum: number): Row | string => {
    const next: Row = {};
    const vat = num(r["СуммаНДС"]);
    let vatNow = vat;
    if ("СтавкаНДС" in r && "СуммаНДС" in r) {
      const value = newVat(r, sum, now, rate);
      if (value === undefined) return `налог по ставке «${String(rate)}» коннектор не считает`;
      vatNow = value;
      if (value !== vat) next["СуммаНДС"] = value;
      if (rate !== undefined) next["СтавкаНДС"] = rate;
    }
    for (const [f, v] of Object.entries(r)) {
      if (!USN.test(f) || typeof v !== "number" || !v || (r === source && has(f))) continue;
      if (/НДС/.test(f) && vat && v === vat) next[f] = vatNow;
      else if (v === sum) next[f] = now;
      else return `${f} ${v} не равно прежней сумме, как поделить новую — неизвестно`;
    }
    return next;
  };
  const head = recount(source, was);
  if (typeof head === "string") return refuse(head);
  const fields: Row = head;
  const notes: string[] = [];
  if (row) {
    const paid = num(row["СуммаПлатежа"]);
    const changed = recount(row, paid);
    if (typeof changed === "string") return refuse(changed);
    const settled = num(row["СуммаВзаиморасчетов"]);
    fields[ROWS] = [
      {
        ...row,
        ...changed,
        СуммаПлатежа: now,
        ...(settled && paid
          ? { СуммаВзаиморасчетов: settled === paid ? now : round2((settled * now) / paid) }
          : {}),
      },
    ];
    notes.push("Сумма в строке «Расшифровки платежа» изменена вместе с суммой документа.");
  }
  if (source["НазначениеПлатежа"] && !has("НазначениеПлатежа"))
    notes.push("Назначение платежа — как в образце: если в нём названы сумма или НДС, исправьте его.");
  return { fields, notes };
}
