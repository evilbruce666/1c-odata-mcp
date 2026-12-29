import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { UNITS } from "../odata/configuration.js";
import { EMPTY_REF } from "../odata/pricing.js";
import { readBriefByRefs } from "../odata/catalog-whole.js";
import { and, buildQuery, cmp, odataGuid, odataString, or, refGuid } from "../odata/query.js";

/**
 * Пересчёт единиц в строках документов УТ 11, КА 2 и ERP 2. Склад ведётся в единице хранения («Количество»), а в строке
 * можно указать меру — метры, м², кг: «Упаковка», «КоличествоУпаковок», цена за эту единицу. Форма 1С считает
 * «Количество» сама, а через OData — нет: строка «500 м» без него проводится БЕЗ движения склада, с неверным — с
 * неверным движением (живая КА 2.6, 29.12.2026). Поэтому считает коннектор.
 *
 * Мера номенклатуры: в одной единице хранения — «Числитель / Знаменатель» единиц меры («1 т = 250 м» — 250/1), в единице
 * самой меры: у позиции в тоннах 1С сама пишет вес 1/1 т, а не 1000 кг. Единицы одной величины связаны через свои
 * числитель и знаменатель (т — 1000/1, кг — 1/1). Форма КА 2.6 посчитала так же: 500 м — 2 т, 0,471 т — 20 листов по
 * 23,55 кг, 30 м² — 20 листов по 1,5 м² (29.12.2026).
 */
const ITEMS = "Catalog_Номенклатура";
/** Величина единицы → приставка полей номенклатуры. */
const MEASURES = ["Вес", "Длина", "Площадь", "Объем"] as const;
type Measure = (typeof MEASURES)[number];
const isMeasure = (v: unknown): v is Measure => MEASURES.includes(v as Measure);

export interface UnitLine {
  nomenclatureRef: string;
  quantity: number;
  /** Единица, в которой заданы quantity и price; без неё — единица хранения. */
  unit?: string | undefined;
}
/** Что записать в строку рядом с «Количеством»: единица и количество в ней. */
export interface Pack {
  key: string;
  quantity: number;
}
export type Packed<T> = T & { pack?: Pack | undefined };

const low = (v: unknown): string => String(v ?? "").toLowerCase();
const num = (v: unknown): number => Number(v ?? 0);
const round3 = (n: number): number => Math.round((n + Number.EPSILON) * 1000) / 1000;
const ru = (n: number): string => String(n).replace(".", ",");
const refuse = (text: string): never => {
  throw new InputError(`${text} Ничего не записано.`);
};

export const NO_UNITS_HERE =
  "unit в строке: единицы с пересчётом коннектор поддерживает в Управлении торговлей, КА 2 и ERP 2. Здесь уберите unit и " +
  "укажите количество и цену в единице хранения номенклатуры. Ничего не записано.";

/** Есть ли в аргументах инструмента строки с единицей (lines, line). Где в схеме строки unit нет — src/mcp/ignored-args.ts. */
export function namesUnit(args: Record<string, unknown>): boolean {
  return [args["lines"], args["line"]]
    .flat()
    .some((l) => !!l && typeof l === "object" && (l as Record<string, unknown>)["unit"] !== undefined);
}

/** Поля строки: упаковка и количество в ней; без единицы упаковок столько же, сколько количества. */
export const packFields = (l: Packed<UnitLine>): Record<string, unknown> => ({
  КоличествоУпаковок: l.pack?.quantity ?? l.quantity,
  ...(l.pack ? { Упаковка_Key: l.pack.key } : {}),
});
/** Количество, к которому относится цена строки. */
export const pricedQuantity = (l: Packed<UnitLine>): number => l.pack?.quantity ?? l.quantity;

const GUID = /^\{?[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}\}?$/i;
const UNIT_FIELDS = ["Ref_Key", "Description", "Code", "ТипИзмеряемойВеличины", "Числитель", "Знаменатель"];

/** Единицы строк: запрос → подходящие элементы справочника. */
async function readUnits(conn: Connection, queries: readonly string[]): Promise<Map<string, ODataEntity[]>> {
  const out = new Map<string, ODataEntity[]>();
  for (const q of new Set(queries)) {
    const filter = GUID.test(q)
      ? cmp("Ref_Key", "eq", odataGuid(refGuid(q)))
      : or(cmp("Description", "eq", odataString(q)), cmp("Code", "eq", odataString(q)));
    const { value } = await conn.client.getCollection<ODataEntity>(
      `${UNITS}${buildQuery({ filter: and("DeletionMark eq false", `(${filter})`), select: UNIT_FIELDS, top: 20 })}`,
    );
    out.set(q, value);
  }
  return out;
}

/** Сколько единиц хранения в одной единице строки. */
function coefficient(
  item: ODataEntity,
  unit: ODataEntity,
  measureUnit: ODataEntity | undefined,
  measure: Measure,
): number | undefined {
  const part = (e: ODataEntity | undefined, prefix = "") => {
    const [n, d] = [num(e?.[`${prefix}Числитель`]), num(e?.[`${prefix}Знаменатель`])];
    return n > 0 && d > 0 ? n / d : undefined;
  };
  const [perItem, own, line] = [part(item, measure), part(measureUnit), part(unit)];
  return perItem && own && line ? line / (perItem * own) : undefined;
}

/**
 * Строки с пересчитанным количеством: quantity — в единице хранения, pack — то, что задал пользователь. Строки без unit не
 * меняются, и лишних запросов нет. Единицу, которую форма 1С не дала бы выбрать, отклоняем.
 */
export async function convertUnits<T extends UnitLine>(
  conn: Connection,
  set: string,
  lines: readonly T[],
): Promise<{ lines: Array<Packed<T>>; notes: string[] }> {
  if (!lines.some((l) => l.unit !== undefined)) return { lines: [...lines], notes: [] };
  const entities = (await conn.getMetadata()).entities;
  const has = (e: string, f: string) => !!entities.get(e)?.properties.some((p) => p.name === f);
  if (!has(`${set}_Товары`, "Упаковка_Key") || !has(ITEMS, "ДлинаИспользовать"))
    refuse(
      "unit: в строках этого документа 1С нет единицы, отличной от единицы хранения. Уберите unit и укажите количество в " +
        "единице хранения номенклатуры.",
    );
  const named = lines.filter((l) => l.unit !== undefined);
  const items = await readBriefByRefs(
    conn,
    ITEMS,
    [...new Set(named.map((l) => refGuid(l.nomenclatureRef)))],
    [
      "Ref_Key",
      "Description",
      "ЕдиницаИзмерения_Key",
      ...MEASURES.flatMap((m) => [
        `${m}Использовать`,
        `${m}МожноУказыватьВДокументах`,
        `${m}Числитель`,
        `${m}Знаменатель`,
        `${m}ЕдиницаИзмерения_Key`,
      ]),
    ],
  );
  const byRef = new Map([...items].map(([k, v]) => [low(k), v]));
  const units = await readUnits(
    conn,
    named.map((l) => l.unit!.trim()),
  );
  const linked = [...byRef.values()].flatMap((i) => [
    i["ЕдиницаИзмерения_Key"],
    ...MEASURES.map((m) => (i[`${m}Использовать`] === true ? i[`${m}ЕдиницаИзмерения_Key`] : undefined)),
  ]);
  const refs = [...new Set(linked.map(low))].filter((r) => r && r !== EMPTY_REF);
  const unitCards = new Map(
    [...(await readBriefByRefs(conn, UNITS, refs, UNIT_FIELDS))].map(([k, v]) => [low(k), v]),
  );
  const notes: string[] = [];
  const out = lines.map((l, i): Packed<T> => {
    if (l.unit === undefined) return l;
    const at = `Строка ${i + 1}`;
    const item = byRef.get(low(refGuid(l.nomenclatureRef)));
    if (!item) return refuse(`${at}: номенклатура ${l.nomenclatureRef} не найдена.`);
    const name = `«${String(item["Description"])}»`;
    const base = unitCards.get(low(item["ЕдиницаИзмерения_Key"]));
    const baseName = String(base?.["Description"] ?? "единица хранения");
    const found = units.get(l.unit.trim()) ?? [];
    // Единица хранения — обычная строка: 1С упаковку в ней не пишет.
    if (base && found.some((u) => low(u["Ref_Key"]) === low(base["Ref_Key"]))) return l;
    const allowed = MEASURES.filter(
      (m) => item[`${m}Использовать`] === true && item[`${m}МожноУказыватьВДокументах`] === true,
    );
    const choice = [
      baseName,
      ...allowed.map((m) =>
        String(unitCards.get(low(item[`${m}ЕдиницаИзмерения_Key`]))?.["Description"] ?? m),
      ),
    ];
    const hint = `Для ${name} можно: ${[...new Set(choice)].join(", ")}.`;
    if (!found.length) return refuse(`${at}: единицы «${l.unit}» в справочнике нет. ${hint}`);
    const fit = found.filter((u) => isMeasure(u["ТипИзмеряемойВеличины"]));
    if (!fit.length)
      return refuse(
        `${at}: «${l.unit}» — не мера веса, длины, площади или объёма. Упаковки и штучные единицы коннектор не ` +
          `пересчитывает. ${hint}`,
      );
    const usable = fit.filter((u) => allowed.includes(u["ТипИзмеряемойВеличины"] as Measure));
    if (!usable.length)
      return refuse(
        `${at}: у ${name} «${l.unit}» в документах указывать нельзя: в карточке не задано, сколько это в единице ` +
          `хранения («${baseName}»), или не включено «можно указывать в документах». ${hint}`,
      );
    if (usable.length > 1)
      return refuse(
        `${at}: единиц «${l.unit}» в базе ${usable.length}: ${usable.map((u) => String(u["Ref_Key"])).join(", ")}. Укажите Ref_Key.`,
      );
    const unit = usable[0]!;
    const measure = unit["ТипИзмеряемойВеличины"] as Measure;
    const k = coefficient(item, unit, unitCards.get(low(item[`${measure}ЕдиницаИзмерения_Key`])), measure);
    if (!k)
      return refuse(
        `${at}: у ${name} коэффициент для «${l.unit}» пустой или нулевой: исправьте карточку в 1С.`,
      );
    const quantity = round3(l.quantity * k);
    const unitName = String(unit["Description"]);
    // Количество в единице строки 1С тоже хранит с тремя знаками: 0,2355 т стало 0,236, и сумма разошлась с ним.
    if (Math.abs(round3(l.quantity) - l.quantity) > 1e-9)
      return refuse(
        `${at}: ${ru(l.quantity)} ${unitName} — 1С хранит количество с тремя знаками и запишет ${ru(round3(l.quantity))}. ` +
          "Возьмите единицу мельче или округлите.",
      );
    if (!quantity)
      return refuse(
        `${at}: ${ru(l.quantity)} ${unitName} — меньше 0,001 ${baseName}, а точнее склад 1С не считает.`,
      );
    // Склад хранит три знака: заметное округление показываем, а не прячем.
    const back = quantity / k;
    const off = Math.abs(back - l.quantity) / l.quantity;
    if (off > 0.01)
      return refuse(
        `${at}: ${ru(l.quantity)} ${unitName} — это ${ru(Number((l.quantity * k).toPrecision(4)))} ${baseName}, а склад 1С хранит три ` +
          `знака: запишется ${ru(quantity)} ${baseName}, ошибка ${Math.round(off * 100)}%. Укажите количество крупнее или в «${baseName}».`,
      );
    notes.push(
      `${at}: ${ru(l.quantity)} ${unitName} = ${ru(quantity)} ${baseName}${(l as { price?: number }).price ? `; цена — за ${unitName}` : ""}.` +
        (off > 1e-6
          ? ` Округлено до трёх знаков: ровно ${ru(quantity)} ${baseName} — это ${ru(round3(back))} ${unitName}.`
          : ""),
    );
    return { ...l, quantity, pack: { key: String(unit["Ref_Key"]), quantity: l.quantity } };
  });
  return { lines: out, notes };
}

/**
 * Копия строки в мере или упаковках с новым «Количеством» (оно в единице хранения): количество в единице строки меняется
 * пропорционально. 1С хранит три знака — заметная ошибка, как и при создании, отказ, а не молчаливое округление.
 */
export function copiedPacks(
  row: Readonly<Record<string, unknown>>,
  was: number,
  quantity: number,
  lineNumber: number,
): { quantity: number; note?: string } {
  const packs = num(row["КоличествоУпаковок"]);
  const key = low(row["Упаковка_Key"]);
  if (!key || key === EMPTY_REF || !(was > 0)) return { quantity };
  if (!(packs > 0)) return { quantity: packs };
  const exact = (packs * quantity) / was;
  const rounded = round3(exact);
  const off = Math.abs(rounded - exact) / exact;
  const at = `Строка ${lineNumber}`;
  if (off > 0.01)
    refuse(
      `${at}: в образце количество указано и в другой единице (${ru(was)} в единице хранения — ${ru(packs)} в единице ` +
        `строки). Для ${ru(quantity)} это ${ru(Number(exact.toPrecision(4)))}, а 1С хранит три знака и запишет ${ru(rounded)}: ` +
        `ошибка ${Math.round(off * 100)}%. Возьмите количество крупнее или создайте документ заново.`,
    );
  return {
    quantity: rounded,
    note: `${at}: ${ru(quantity)} — в единице хранения номенклатуры, в единице строки образца это ${ru(rounded)}.`,
  };
}

/** Что 1С не сохранила из единиц новой строки: пустая упаковка или другое количество. */
export function packsSavedNote(
  rows: ReadonlyArray<Record<string, unknown>>,
  saved: ODataEntity,
): string | undefined {
  if (!rows.some((r) => r["Упаковка_Key"])) return undefined;
  const stored = (saved["Товары"] as Array<Record<string, unknown>> | undefined) ?? [];
  const lost = rows.flatMap((r, i) =>
    r["Упаковка_Key"] &&
    (low(stored[i]?.["Упаковка_Key"]) !== low(r["Упаковка_Key"]) ||
      Math.abs(num(stored[i]?.["Количество"]) - num(r["Количество"])) > 1e-6)
      ? [i + 1]
      : [],
  );
  return lost.length
    ? `1С сохранила единицу или количество не так, как отправлено, в строках ${lost.join(", ")}: проверьте документ до проведения.`
    : undefined;
}

// ─── Меры в карточке номенклатуры ───

export interface ItemMeasure {
  unit: string;
  perUnit: number;
}

/** Дробь с точностью до миллионной доли: числитель 1С хранит с тремя знаками (0,0235 она молча записала как 0,024). */
export function fraction(value: number): { Числитель: number; Знаменатель: number } {
  // Сначала точная запись, затем — с точностью до миллионной доли (1/3).
  for (const tolerance of [1e-12, 1e-6])
    for (let d = 0; d <= 5; d++) {
      const den = 10 ** d;
      const n = Math.round(value * den * 1000) / 1000;
      if (n > 0 && Math.abs(n / den - value) <= value * tolerance) return { Числитель: n, Знаменатель: den };
    }
  return refuse(
    `measures: ${value} — слишком маленькое число, 1С сохранит его неточно. Возьмите единицу мельче.`,
  );
}

/** Поля номенклатуры по мерам: «в одной единице хранения — perUnit единиц unit». */
export async function measureFields(
  conn: Connection,
  measures: readonly ItemMeasure[],
  base: ODataEntity,
): Promise<{ fields: Record<string, unknown>; notes: string[] }> {
  const entities = (await conn.getMetadata()).entities;
  if (!entities.get(ITEMS)?.properties.some((p) => p.name === "ДлинаИспользовать"))
    refuse("measures: в карточке номенклатуры этой базы нет мер веса, длины, площади и объёма.");
  const units = await readUnits(
    conn,
    measures.map((m) => m.unit.trim()),
  );
  const fields: Record<string, unknown> = {};
  const notes: string[] = [];
  const baseCard = (await readBriefByRefs(conn, UNITS, [String(base["Ref_Key"])], UNIT_FIELDS))
    .values()
    .next().value;
  for (const m of measures) {
    const fit = (units.get(m.unit.trim()) ?? []).filter((u) => isMeasure(u["ТипИзмеряемойВеличины"]));
    if (!fit.length) refuse(`measures: «${m.unit}» — не единица веса, длины, площади или объёма.`);
    if (fit.length > 1)
      refuse(
        `measures: единиц «${m.unit}» несколько: ${fit.map((u) => String(u["Ref_Key"])).join(", ")}. Укажите Ref_Key.`,
      );
    const u = fit[0]!;
    const measure = u["ТипИзмеряемойВеличины"] as Measure;
    if (measure === baseCard?.["ТипИзмеряемойВеличины"])
      refuse(
        `measures: единица хранения «${String(base["Description"])}» — той же величины, что «${m.unit}»; такой пересчёт 1С ведёт сама.`,
      );
    if (`${measure}Использовать` in fields) refuse(`measures: мера «${measure}» задана дважды.`);
    const f = fraction(m.perUnit);
    Object.assign(fields, {
      [`${measure}Использовать`]: true,
      [`${measure}МожноУказыватьВДокументах`]: true,
      [`${measure}Числитель`]: f.Числитель,
      [`${measure}Знаменатель`]: f.Знаменатель,
      [`${measure}ЕдиницаИзмерения_Key`]: String(u["Ref_Key"]),
    });
    notes.push(
      `1 ${String(base["Description"])} = ${ru(m.perUnit)} ${String(u["Description"])}: проверьте до записи.`,
    );
  }
  return { fields, notes };
}

/** Меры, которые 1С сохранила иначе, чем отправлено. */
export function measuresSavedNote(sent: Record<string, unknown>, saved: ODataEntity): string | undefined {
  const lost = Object.entries(sent).filter(([k, v]) =>
    typeof v === "number" ? Math.abs(num(saved[k]) - v) > 1e-9 : low(saved[k]) !== low(v),
  );
  return lost.length
    ? `1С сохранила меры не так, как отправлено (${lost.map(([k]) => k).join(", ")}): проверьте карточку до первого документа.`
    : undefined;
}
