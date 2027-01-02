/** Копейки по правилу «половина вверх»: 3.03 × 20 / 120 = 0.505 даёт 0.51, а не 0.50 из-за двоичной дроби. */
export const round2 = (n: number): number => Math.round(Number((n * 100).toFixed(6))) / 100;

/** НДС строки: в том числе (included) или сверху. */
export const vatAmount = (sum: number, percent: number, included: boolean): number =>
  percent ? round2(included ? (sum * percent) / (100 + percent) : (sum * percent) / 100) : 0;

/** Процент ставки Бухгалтерии («НДС20»); «БезНДС» и «НДС0» — 0, расчётная ставка («НДС20_120») — undefined. */
export const percentOf = (rate: unknown): number | undefined => {
  const text = String(rate ?? "БезНДС");
  if (text === "БезНДС" || text === "") return 0;
  const m = /^НДС(\d+)$/.exec(text);
  return m ? Number(m[1]) : undefined;
};

type Row = Record<string, unknown>;

/**
 * Сумма строки за вычетом скидки. «СуммаСкидки» есть только у счёта покупателю: «Сумма» там до скидки, а сумму документа
 * 1С при записи считает сама — суммы минус скидки строк минус скидка шапки (живая БП 3.0, 28.12.2026).
 */
const netSum = (r: Row): number => Number(r["Сумма"] ?? 0) - Number(r["СуммаСкидки"] ?? 0);

/**
 * Строки документа Бухгалтерии с суммой налога. 1С через OData её не считает: строка со ставкой 20% сохранялась с
 * налогом 0 (живая БП 3.0, 28.12.2026). Заполненную сумму не трогаем — её мог поправить бухгалтер; ноль при ставке и
 * сумме — след этой же ошибки, он пересчитывается.
 */
export function withVat(rows: readonly Row[], included: boolean): Row[] {
  return rows.map((r) => {
    const percent = percentOf(r["СтавкаНДС"]);
    const sum = netSum(r);
    if (!percent || !sum || Number(r["СуммаНДС"] ?? 0)) return r;
    return { ...r, СуммаНДС: vatAmount(sum, percent, included) };
  });
}

/** Сумма документа Бухгалтерии: строки, а при налоге сверху — вместе с налогом, как считает форма 1С. */
export const documentTotal = (rows: readonly Row[], included: boolean): number =>
  round2(rows.reduce((s, r) => s + netSum(r) + (included ? 0 : Number(r["СуммаНДС"] ?? 0)), 0));
