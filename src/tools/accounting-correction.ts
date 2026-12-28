import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { accountsByRef, num } from "../odata/accounting.js";
import { requireEntity } from "../odata/publication.js";
import { and, buildQuery, odataGuid, refGuid } from "../odata/query.js";
import { getDocumentPostings } from "./registers.js";
import { round2 } from "../odata/money.js";
import { RATE } from "./trade-sales.js";
import { createCore, docDate } from "./write-core.js";

/**
 * Корректировка реализации и корректировка поступления в Бухгалтерии. Документ хранит все строки основания: значения
 * «до» и новые рядом, счета и аналитика — как у основания; 1С проводит разницу. Одна корректировка на документ, тот же
 * год, товары и услуги: повторная, прошлый год, агентские и прослеживаемые строки — в 1С.
 */
interface Side {
  basis: string;
  set: string;
  label: string;
  link: string;
  flag: string;
  kinds: readonly string[];
  /** Знак долга: покупатель должен больше — дебет расчётов, поставщику должны больше — кредит. */
  sign: 1 | -1;
}
const SIDES: readonly Side[] = [
  {
    basis: "Document_РеализацияТоваровУслуг",
    set: "Document_КорректировкаРеализации",
    label: "Документ «Корректировка реализации»",
    link: "ДокументРеализации",
    flag: "ЕстьВДокументеРеализации",
    kinds: ["Товары", "Услуги", "ПродажаКомиссия"],
    sign: 1,
  },
  {
    basis: "Document_ПоступлениеТоваровУслуг",
    set: "Document_КорректировкаПоступления",
    label: "Документ «Корректировка поступления»",
    link: "ДокументПоступления",
    flag: "ЕстьВДокументеПоступления",
    kinds: ["Товары", "Услуги", "ПокупкаКомиссия"],
    sign: -1,
  },
];
const KINDS = { agreement: "СогласованноеИзменение", mistake: "ИсправлениеОшибки" } as const;
const TABLES = { goods: "Товары", services: "Услуги" } as const;
export type Section = keyof typeof TABLES;

const IN_1C = "Оформите эту корректировку в 1С.";
const refuse = (message: string): never => {
  throw new InputError(`${message} Ничего не записано.`);
};
const cents = (v: unknown) => Math.round(num(v) * 100);
type Row = Record<string, unknown>;
const rowsOf = (d: ODataEntity, t: string) => (d[t] as Row[] | undefined) ?? [];
const props = async (conn: Connection, set: string) =>
  new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name) ?? []);

const HEAD = [
  "Организация_Key",
  "Контрагент_Key",
  "ДоговорКонтрагента_Key",
  "Склад_Key",
  "ПодразделениеОрганизации_Key",
  "ВалютаДокумента_Key",
  "ТипЦен_Key",
  "СуммаВключаетНДС",
  "НДСВключенВСтоимость",
  "СчетУчетаРасчетовСКонтрагентом_Key",
  "БанковскийСчетОрганизации_Key",
  "Грузоотправитель_Key",
  "Грузополучатель_Key",
  "Руководитель_Key",
  "ГлавныйБухгалтер_Key",
  "СкладВСписке",
] as const;
/** У строки корректировки свои номер и ссылка; «Удалить…» — отжившие реквизиты. */
const NOT_COPIED = /^(Ref_Key|LineNumber|Удалить.*|.*navigationLinkUrl)$/;

interface Change {
  lineNumber: number;
  section?: Section | undefined;
  price?: number | undefined;
  quantity?: number | undefined;
}

async function findBasis(conn: Connection, basisRef: string): Promise<{ side: Side; doc: ODataEntity }> {
  const available = await conn.available();
  for (const side of SIDES) {
    if (!available.has(side.basis)) continue;
    const { value } = await conn.client.getCollection<ODataEntity>(
      `${side.basis}${buildQuery({ filter: `Ref_Key eq ${odataGuid(refGuid(basisRef))}`, top: 1 })}`,
    );
    if (value[0]) return { side, doc: value[0] };
  }
  return refuse(`Основание ${basisRef} не найдено ни среди реализаций, ни среди поступлений.`);
}

/**
 * Почему такой документ коннектор не считает. Одно правило для создания и для сверки: чего не умеем посчитать, того и не
 * судим — корректировку, заведённую в 1С, проверка не должна объявить ошибочной (ревью 24.12).
 */
function outOfScope(side: Side, basis: ODataEntity): string | undefined {
  const kind = String(basis["ВидОперации"] ?? "");
  if (kind && !side.kinds.includes(kind))
    return `Операция документа «${kind}»: коннектор корректирует только товары и услуги.`;
  if (rowsOf(basis, "АгентскиеУслуги").length)
    return "В документе есть агентские услуги: их расчёты идут с принципалом.";
  if (rowsOf(basis, "СведенияПрослеживаемости").length) return "В документе прослеживаемые товары.";
  const rate = num(basis["КурсВзаиморасчетов"]);
  if (rate && rate !== 1) return "Документ в валюте или условных единицах.";
  // У этих сумм свои значения «до» и свой расчёт: цена розницы и ставка акциза.
  if (rowsOf(basis, "Товары").some((r) => cents(r["СуммаВРознице"]) || cents(r["СуммаАкциза"])))
    return "В строках есть розничные суммы или акциз.";
  if (!rowsOf(basis, "Товары").length && !rowsOf(basis, "Услуги").length)
    return "В документе нет строк товаров и услуг.";
  return undefined;
}

/** Строка обязана сходиться сама с собой: новая сумма считается тем же правилом — количество × цена, НДС по ставке. */
function ruleOf(old: Row, where: string, includesVat: boolean): (quantity: number, price: number) => Row {
  const [quantity, sum] = [num(old["Количество"]), num(old["Сумма"])];
  const rate = String(old["СтавкаНДС"] ?? "") || "БезНДС";
  const percent = RATE[rate]?.percent;
  if (percent === undefined) return refuse(`${where}: ставка НДС «${rate}» не распознана. ${IN_1C}`);
  const vatOf = (s: number) => round2((s * percent) / (includesVat ? 100 + percent : 100));
  if (quantity <= 0) refuse(`${where}: в документе нет количества. ${IN_1C}`);
  if (
    Math.abs(cents(sum) - cents(round2(quantity * num(old["Цена"])))) > Math.max(1, Math.ceil(quantity / 2))
  )
    refuse(`${where}: сумма ${sum} не равна количеству, умноженному на цену. ${IN_1C}`);
  if (Math.abs(cents(old["СуммаНДС"]) - cents(vatOf(sum))) > 1)
    refuse(`${where}: НДС строки посчитан не по её ставке. ${IN_1C}`);
  return (q, price) => {
    const base = round2(q * price);
    return { Количество: q, Цена: price, Сумма: base, СуммаНДС: vatOf(base) };
  };
}

export async function createAccountingCorrection(
  conn: Connection,
  a: {
    basisRef: string;
    lines: readonly Change[];
    reason: keyof typeof KINDS;
    date?: string | undefined;
    comment?: string | undefined;
  },
  confirm: boolean,
): Promise<CallToolResult> {
  const { side, doc: basis } = await findBasis(conn, a.basisRef);
  await requireEntity(conn, [side.set], side.label);
  const rowFields: Record<Section, Set<string>> = {
    goods: await props(conn, `${side.set}_Товары`),
    services: await props(conn, `${side.set}_Услуги`),
  };
  if (!rowFields.services.has("ЦенаДоИзменения"))
    refuse("Корректировка в этой базе устроена иначе: значений «до изменения» в строках нет.");
  if (basis["Posted"] !== true)
    refuse("Основание не проведено: просто исправьте его, корректировка не нужна.");
  const reason = outOfScope(side, basis);
  if (reason) refuse(`${reason} ${IN_1C}`);
  const link = `${side.link} eq cast(${odataGuid(refGuid(a.basisRef))}, '${side.basis}')`;
  const previous = (
    await conn.client.getCollection<ODataEntity>(
      `${side.set}${buildQuery({ filter: and("DeletionMark eq false", link), top: 1 })}`,
    )
  ).value[0];
  if (previous)
    refuse(
      `У документа уже есть корректировка № ${String(previous["Number"]).trim()} от ${String(previous["Date"]).slice(0, 10)}: исправьте её, если она не проведена, а повторную оформите в 1С.`,
    );
  let date = await docDate(conn, a.date);
  // День указан без времени: корректировка того же дня — сразу после документа, а не раньше него.
  if (date.slice(0, 10) === String(basis["Date"]).slice(0, 10) && date < String(basis["Date"]))
    date = String(basis["Date"]).slice(0, 19);
  if (date < String(basis["Date"]))
    refuse(`Дата корректировки раньше документа (${String(basis["Date"]).slice(0, 10)}).`);
  if (date.slice(0, 4) !== String(basis["Date"]).slice(0, 4))
    refuse(
      `Документ прошлого года (${String(basis["Date"]).slice(0, 10)}): как отразить изменение — в текущем или прошлом периоде и по какой статье — решает бухгалтер в 1С.`,
    );

  const filled = (Object.keys(TABLES) as Section[]).filter((s) => rowsOf(basis, TABLES[s]).length);
  const changes = new Map<string, Change>();
  for (const c of a.lines) {
    const section = c.section ?? (filled.length === 1 ? filled[0]! : undefined);
    if (!section)
      return refuse(
        `Строка ${c.lineNumber}: в документе есть и товары, и услуги — укажите section (goods или services).`,
      );
    const count = rowsOf(basis, TABLES[section]).length;
    const where = `${TABLES[section]}, строка ${c.lineNumber}`;
    if (c.lineNumber > count) refuse(`${where}: в документе строк ${count}.`);
    if ((c.price === undefined) === (c.quantity === undefined))
      refuse(`${where}: укажите новое значение — price или quantity, одно из двух.`);
    const key = `${section} ${c.lineNumber}`;
    if (changes.has(key)) refuse(`${where} указана дважды.`);
    changes.set(key, c);
  }

  const includesVat = basis["СуммаВключаетНДС"] !== false;
  const gross = (r: Row) => cents(r["Сумма"]) + (includesVat ? 0 : cents(r["СуммаНДС"]));
  const summary: string[] = [];
  let total = 0;
  let change = 0;
  let vat = false;
  const tables: Row = {};
  for (const section of filled) {
    const fields = rowFields[section];
    tables[TABLES[section]] = rowsOf(basis, TABLES[section]).map((old, i) => {
      const where = `${TABLES[section]}, строка ${i + 1}`;
      const c = changes.get(`${section} ${i + 1}`);
      const [quantity, price] = [c?.quantity ?? num(old["Количество"]), c?.price ?? num(old["Цена"])];
      if (c && quantity === num(old["Количество"]) && price === num(old["Цена"]))
        refuse(`${where}: значение не изменилось.`);
      const next: Row = c
        ? ruleOf(old, where, includesVat)(quantity, price)
        : Object.fromEntries(["Количество", "Цена", "Сумма", "СуммаНДС"].map((k) => [k, num(old[k])]));
      const row: Row = { LineNumber: i + 1 };
      for (const [k, v] of Object.entries(old)) if (fields.has(k) && !NOT_COPIED.test(k)) row[k] = v;
      // «До корректировки» и «до изменения» различаются только у повторной корректировки, а она — отказ.
      for (const k of ["Количество", "Цена", "Сумма", "СуммаНДС"]) {
        row[k] = next[k];
        for (const was of ["ДоКорректировки", "ДоИзменения"])
          if (fields.has(k + was)) row[k + was] = num(old[k]);
      }
      if (fields.has("СтавкаНДСДоИзменения")) row["СтавкаНДСДоИзменения"] = old["СтавкаНДС"];
      if (fields.has("СодержаниеДоИзменения")) row["СодержаниеДоИзменения"] = old["Содержание"] ?? "";
      for (const k of ["НомерГТД", "СтранаПроисхождения", "КодТНВЭД"])
        if (fields.has(`${k}ДоИзменения_Key`) && old[`${k}_Key`])
          row[`${k}ДоИзменения_Key`] = old[`${k}_Key`];
      // Номенклатура товара в корректировке — составного типа, у основания — простая ссылка.
      if (section === "goods" && fields.has("Номенклатура"))
        Object.assign(row, {
          Номенклатура: old["Номенклатура_Key"],
          Номенклатура_Type: "StandardODATA.Catalog_Номенклатура",
        });
      row[side.flag] = true;
      if (cents(old["СуммаНДС"]) || cents(next["СуммаНДС"])) vat = true;
      total += gross(next);
      if (c) {
        change += gross(next) - gross(old);
        summary.push(
          `${where}: ${c.quantity === undefined ? `цена ${num(old["Цена"])} → ${price}` : `количество ${num(old["Количество"])} → ${quantity}`}, с НДС ${gross(old) / 100} → ${gross(next) / 100}`,
        );
      }
      return row;
    });
  }
  const headFields = await props(conn, side.set);
  const payload = {
    Date: date,
    Posted: false,
    ВидОперации: KINDS[a.reason],
    [side.link]: refGuid(a.basisRef),
    [`${side.link}_Type`]: `StandardODATA.${side.basis}`,
    ...Object.fromEntries(HEAD.filter((f) => headFields.has(f) && f in basis).map((f) => [f, basis[f]])),
    // Исправление ошибки нумеруется: без номера 1С показывает «(испр. 0)». Повторных нет, поэтому первое.
    ...(a.reason === "mistake"
      ? {
          НомерИсправления: 1,
          ...(headFields.has("ДатаИсправления") ? { ДатаИсправления: `${date.slice(0, 10)}T00:00:00` } : {}),
        }
      : {}),
    КорректироватьБУиНУ: true,
    КорректироватьНДС: vat,
    СуммаДокумента: total / 100,
    ...(a.comment ? { Комментарий: a.comment } : {}),
    ...tables,
  };
  const sent = filled.reduce((n, s) => n + rowsOf(basis, TABLES[s]).length, 0);
  const notes = [
    `К ${side.sign === 1 ? "реализации" : "поступлению"} № ${String(basis["Number"]).trim()} от ${String(basis["Date"]).slice(0, 10)}: ${summary.slice(0, 20).join("; ")}${summary.length > 20 ? ` и ещё ${summary.length - 20}` : ""}. Сумма меняется на ${change / 100}.`,
    ...(vat ? ["Корректировочный или исправленный счёт-фактуру оформите в 1С."] : []),
  ];
  return createCore(conn, side.set, payload, confirm, notes, (created) =>
    rowsOf(created, "Товары").length + rowsOf(created, "Услуги").length === sent
      ? undefined
      : "1С сохранила не все строки. Проверьте документ, прежде чем проводить.",
  );
}

/** Проведение: долг по счёту расчётов изменился на разницу документа; после отмены проводок нет. */
export async function verifyAccountingCorrection(
  conn: Connection,
  entitySet: string,
  docRef: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  const side = SIDES.find((s) => s.set === entitySet);
  if (!side || !(await props(conn, `${entitySet}_Услуги`)).has("ЦенаДоИзменения")) return undefined;
  const guid = refGuid(docRef);
  try {
    const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(${odataGuid(guid)})?$format=json`);
    const basisSet = String(doc[`${side.link}_Type`] ?? "").replace(/^StandardODATA\./, "");
    const basis =
      basisSet === side.basis
        ? await conn.client.getEntity<ODataEntity>(
            `${side.basis}(${odataGuid(refGuid(String(doc[side.link])))})?$format=json`,
          )
        : undefined;
    // Не наш случай — обычный ответ с проводками, без суждения о сумме.
    if (!basis || outOfScope(side, basis) || doc["КорректироватьБУиНУ"] !== true) return undefined;
    if (rowsOf(doc, "АгентскиеУслуги").length) return undefined;
    const p = await getDocumentPostings(conn, entitySet, guid);
    // У корректировки поступления счёта расчётов нет: он — в самом поступлении.
    const field = "СчетУчетаРасчетовСКонтрагентом_Key";
    const account = String((field in doc ? doc : basis)[field] ?? "");
    // Аванс и долг — субсчета одного счёта: 62.01 и 62.02 сверяются вместе.
    const code = [...(await accountsByRef(conn, [account])).values()][0]?.code.split(".")[0];
    if (!code) return undefined;
    const plusVat = doc["СуммаВключаетНДС"] === false;
    const want = !post
      ? 0
      : [...rowsOf(doc, "Товары"), ...rowsOf(doc, "Услуги")].reduce(
          (t, r) =>
            t +
            cents(r["Сумма"]) -
            cents(r["СуммаДоИзменения"]) +
            (plusVat ? cents(r["СуммаНДС"]) - cents(r["СуммаНДСДоИзменения"]) : 0),
          0,
        );
    const own = (s: { accountCode: string } | null) => String(s?.accountCode ?? "").split(".")[0] === code;
    const got = p.postings
      .filter((x) => x.active !== false)
      .reduce(
        (t, x) => t + side.sign * ((own(x.debit) ? 1 : 0) - (own(x.credit) ? 1 : 0)) * cents(x.amount),
        0,
      );
    const matched = got === want && (post || !p.postingsCount);
    return {
      movementsVerified: matched,
      movements: {
        register: `AccountingRegister_Хозрасчетный, счёт ${code}`,
        expected: want / 100,
        found: got / 100,
      },
      ...(post
        ? {
            postings: {
              count: p.postingsCount,
              debitTotal: p.debitTotal,
              creditTotal: p.creditTotal,
              byCorrespondence: p.byCorrespondence.slice(0, 20),
            },
          }
        : {}),
      ...(matched
        ? {}
        : {
            verified: false,
            note: "Долг по счёту расчётов изменился не на разницу корректировки. Проверьте документ в 1С.",
          }),
    };
  } catch (e) {
    return {
      movementsVerified: false,
      movementsNote: `${post ? "Проведено" : "Проведение отменено"}, проводки прочитать не удалось: ${e instanceof Error ? e.message : String(e)}`,
    };
  }
}
