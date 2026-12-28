import { traits } from "./traits.js";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { num } from "../odata/accounting.js";
import { tradeWriting, unfRetail } from "../odata/configuration.js";
import { requireEntity } from "../odata/publication.js";
import { and, buildQuery, odataGuid, refGuid } from "../odata/query.js";
import { createResultSchema } from "../schemas/output.js";
import { createAccountingCorrection, type Section } from "./accounting-correction.js";
import { databaseField, fail, guard } from "./_shared.js";
import { recordsOf, vatPercent } from "./trade-money.js";
import { round2 } from "../odata/money.js";
import { confirmField, createCore, docDate } from "./write-core.js";

/**
 * Корректировка реализации и корректировка приобретения (УТ, КА 2, ERP 2). Копия УТ 11.5 (24.12.2026, 197 и 56 документов):
 * шапка повторяет основание; «Товары» — все строки основания уже с новыми значениями; «Расхождения» — только изменённые
 * строки с разницей и вариантом отражения; сумма документа — итог по «Товарам». Вторая корректировка того же документа
 * считается от первой. Проверено: цена — у продаж и закупок, количество — у закупок; остальное — отказ.
 */
interface Side {
  basis: string;
  set: string;
  register: string;
  direction: "Receipt" | "Expense";
  price: [up: string, down: string];
  quantity?: [up: string, down: string];
}
const SIDES: readonly Side[] = [
  {
    basis: "Document_РеализацияТоваровУслуг",
    set: "Document_КорректировкаРеализации",
    register: "AccumulationRegister_РасчетыСКлиентами",
    direction: "Receipt",
    price: ["УвеличитьРеализацию", "УменьшитьРеализацию"],
  },
  {
    basis: "Document_ПриобретениеТоваровУслуг",
    set: "Document_КорректировкаПриобретения",
    register: "AccumulationRegister_РасчетыСПоставщиками",
    direction: "Expense",
    price: ["УвеличитьСтоимостьТовара", "УменьшитьСтоимостьТовара"],
    quantity: ["УвеличитьЗакупкуУвеличитьСкладскиеОстатки", "УменьшитьЗакупкуУменьшитьСкладскиеОстатки"],
  },
];
const REASONS = { agreement: "КорректировкаПоСогласованиюСторон", mistake: "ИсправлениеОшибок" } as const;

const refuse = (message: string): never => {
  throw new InputError(`${message} Ничего не записано.`);
};
const cents = (v: unknown) => Math.round(num(v) * 100);
type Row = Record<string, unknown>;
const rowsOf = (d: ODataEntity, t: string) => (d[t] as Row[] | undefined) ?? [];

/** Поля шапки, которые корректировка берёт из основания, если они есть у обоих. */
const HEAD = [
  "Партнер_Key",
  "Контрагент_Key",
  "Соглашение_Key",
  "Организация_Key",
  "Договор_Key",
  "Склад_Key",
  "Подразделение_Key",
  "Валюта_Key",
  "ВалютаВзаиморасчетов_Key",
  "Менеджер_Key",
  "ЦенаВключаетНДС",
  "НалогообложениеНДС",
  "ЗакупкаПодДеятельность",
  "Грузополучатель_Key",
  "Грузоотправитель_Key",
  "БанковскийСчетОрганизации_Key",
  "БанковскийСчетКонтрагента_Key",
  "Руководитель_Key",
  "ГлавныйБухгалтер_Key",
  "ПорядокРасчетов",
  "ВариантОформленияПродажи",
  "ХозяйственнаяОперация",
  "КурсЧислитель",
  "КурсЗнаменатель",
  "ПоступлениеПоЗаказам",
  "ВариантПриемкиТоваров",
  "ВариантПриемкиУслуг",
  "НаправлениеДеятельности_Key",
] as const;
/** 1С заполняет их при записи и проведении: чужие значения основания связали бы строку не с тем документом. */
const NOT_COPIED =
  /^(Ref_Key|LineNumber|ИдентификаторСтроки|СтатусУказанияСерий.*|Сумма(НДС)?Взаиморасчетов|Сумма(НДС|БезНДС)(Регл|Упр)|.*navigationLinkUrl)$/;

const props = async (conn: Connection, set: string) =>
  new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name) ?? []);
const only = (row: Row, fields: ReadonlySet<string>): Row =>
  Object.fromEntries(Object.entries(row).filter(([k]) => fields.has(k) && !NOT_COPIED.test(k)));

export async function tradeCorrectionSide(conn: Connection, set: string): Promise<Side | undefined> {
  const side = SIDES.find((s) => s.set === set);
  if (!side || !(await tradeWriting(conn)) || !(await conn.available()).has(set)) return undefined;
  const rows = await props(conn, `${set}_Расхождения`);
  return rows.has("ВариантОтражения") ? side : undefined;
}

const round3 = (n: number) => Math.round(Number((n * 1000).toFixed(6))) / 1000;
const vatOf = (sum: number, percent: number, included: boolean) =>
  round2((sum * percent) / (included ? 100 + percent : 100));

interface LineRule {
  percent: number;
  byPacks: boolean;
}
/**
 * Как посчитана строка основания. Копия рабочей УТ 11.5: сумма = упаковки × цена − скидки, НДС — по проценту ставки (все
 * 45 909 строк продаж). Новая сумма считается тем же правилом, поэтому сначала оно обязано дать прежние суммы строки:
 * где не даёт (скидка, НДС поставщика, цена за другую единицу) — отказ, а не догадка.
 */
async function lineRule(conn: Connection, old: Row, where: string, includesVat: boolean): Promise<LineRule> {
  const by1c = "Оформите эту корректировку в 1С.";
  const [sum, price] = [num(old["Сумма"]), num(old["Цена"])];
  const [quantity, packs] = [num(old["Количество"]), num(old["КоличествоУпаковок"])];
  if (quantity <= 0) refuse(`${where}: в документе нет количества. ${by1c}`);
  // Цена поставщика округлена до копейки, а сумма — из его накладной: расхождение до полкопейки на единицу.
  const fits = (n: number) => Math.abs(cents(sum) - cents(round2(n * price))) <= Math.ceil(n / 2);
  const byPacks = packs > 0 && fits(packs);
  const byUnits = fits(quantity);
  if (!byPacks && !byUnits)
    refuse(
      `${where}: сумма ${sum} не равна количеству, умноженному на цену (скидка или своя сумма). ${by1c}`,
    );
  if (byPacks && byUnits && packs !== quantity)
    refuse(`${where}: не видно, цена за упаковку или за единицу. ${by1c}`);
  const rate = String(old["СтавкаНДС_Key"] ?? "");
  const percent = !rate || /^0{8}-/.test(rate) ? 0 : await vatPercent(conn, rate);
  if (percent === undefined) return refuse(`${where}: ставка НДС не распознана. ${by1c}`);
  if (Math.abs(cents(old["СуммаНДС"]) - cents(vatOf(sum, percent, includesVat))) > 1)
    refuse(`${where}: НДС строки посчитан не по её ставке. ${by1c}`);
  return { percent, byPacks };
}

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
  return refuse(`Основание ${basisRef} не найдено ни среди реализаций, ни среди приобретений.`);
}

async function createCorrection(
  conn: Connection,
  a: {
    basisRef: string;
    lines: readonly Change[];
    reason: keyof typeof REASONS;
    date?: string | undefined;
    comment?: string | undefined;
  },
  confirm: boolean,
): Promise<CallToolResult> {
  if (await unfRetail(conn))
    return fail("В Рознице и УНФ корректировку коннектор не создаёт: оформите её в 1С. Ничего не записано.");
  if (!(await tradeWriting(conn))) return createAccountingCorrection(conn, a, confirm);
  if (a.lines.some((l) => l.section === "services"))
    refuse(
      "section — только для Бухгалтерии: в Управлении торговлей, КА и ERP у документа одна таблица строк.",
    );
  const { side, doc: basis } = await findBasis(conn, a.basisRef);
  await requireEntity(
    conn,
    [side.set],
    side.price[0] === "УвеличитьРеализацию"
      ? "Документ «Корректировка реализации»"
      : "Документ «Корректировка приобретения»",
  );
  if (!(await tradeCorrectionSide(conn, side.set)))
    refuse("Корректировка в этой базе устроена иначе: таблицы «Расхождения» нет.");
  if (basis["Posted"] !== true)
    refuse("Основание не проведено: просто исправьте его, корректировка не нужна.");
  const currency = String(basis["Валюта_Key"] ?? "");
  if (basis["ВалютаВзаиморасчетов_Key"] && basis["ВалютаВзаиморасчетов_Key"] !== currency)
    refuse("Валюта документа и расчётов разная: такую корректировку оформите в 1С.");
  const previous = (
    await conn.client.getCollection<ODataEntity>(
      `${side.set}${buildQuery({
        filter: and(
          "Posted eq true",
          `ДокументОснование eq cast(${odataGuid(refGuid(a.basisRef))}, '${side.basis}')`,
        ),
        orderby: "Date desc",
        top: 1,
      })}`,
    )
  ).value[0];
  const from = previous ?? basis;
  const before = rowsOf(from, "Товары");
  const changes = new Map<number, Change>();
  for (const c of a.lines) {
    const where = `Строка ${c.lineNumber}`;
    if (changes.has(c.lineNumber)) refuse(`${where} указана дважды.`);
    if (!before[c.lineNumber - 1]) refuse(`${where}: в документе строк ${before.length}.`);
    if ((c.price === undefined) === (c.quantity === undefined))
      refuse(`${where}: укажите новое значение — price или quantity, одно из двух.`);
    if (c.quantity !== undefined && !side.quantity)
      refuse(
        `${where}: количество проданного корректировкой коннектор не меняет — уменьшение оформите возвратом (write.warehouse.create_return_from_customer), увеличение — новой реализацией.`,
      );
    changes.set(c.lineNumber, c);
  }
  const date = await docDate(conn, a.date);
  if (date < String(from["Date"]))
    refuse(`Дата корректировки раньше документа, который она меняет (${String(from["Date"]).slice(0, 10)}).`);

  const rowFields = await props(conn, `${side.set}_Товары`);
  const diffFields = await props(conn, `${side.set}_Расхождения`);
  const includesVat = basis["ЦенаВключаетНДС"] === true;
  // Скидок в строках корректировки нет: перенести их некуда, а сумма без них была бы другой.
  if (before.some((r) => cents(r["СуммаРучнойСкидки"]) || cents(r["СуммаАвтоматическойСкидки"])))
    refuse("В документе есть скидки: такую корректировку оформите в 1С.");
  const rules = new Map<number, LineRule>();
  for (const n of changes.keys())
    rules.set(n, await lineRule(conn, before[n - 1]!, `Строка ${n}`, includesVat));
  const differences: Row[] = [];
  const summary: string[] = [];
  const goods = before.map((old, i) => {
    const row = only(old, rowFields);
    const c = changes.get(i + 1);
    if (!c) return { LineNumber: i + 1, ...row };
    const quantity = c.quantity ?? num(old["Количество"]);
    const price = c.price ?? num(old["Цена"]);
    if (quantity === num(old["Количество"]) && price === num(old["Цена"]))
      refuse(`Строка ${i + 1}: значение не изменилось.`);
    const rule = rules.get(i + 1)!;
    const packs = round3((num(old["КоличествоУпаковок"]) * quantity) / (num(old["Количество"]) || 1));
    const base = round2((rule.byPacks ? packs : quantity) * price);
    const vat = vatOf(base, rule.percent, includesVat);
    const withVat = includesVat ? base : round2(base + vat);
    const next: Row = {
      ...row,
      Количество: quantity,
      ...("КоличествоУпаковок" in row ? { КоличествоУпаковок: packs } : {}),
      Цена: price,
      Сумма: base,
      СуммаНДС: vat,
      СуммаСНДС: withVat,
    };
    const delta = (k: string) => (cents(next[k]) - cents(old[k])) / 100;
    // Направление — по тому, что изменили: сумма могла сдвинуться и на копейку округления.
    const up = c.quantity === undefined ? price > num(old["Цена"]) : quantity > num(old["Количество"]);
    const [more, less] = c.quantity === undefined ? side.price : side.quantity!;
    differences.push({
      LineNumber: differences.length + 1,
      ...Object.fromEntries(
        Object.entries(only(old, diffFields)).filter(
          ([k]) => !/^(Количество|КоличествоУпаковок|Цена|Сумма.*)$/.test(k),
        ),
      ),
      ...(c.quantity === undefined
        ? {}
        : {
            Количество: round3(quantity - num(old["Количество"])),
            КоличествоУпаковок: round3(packs - num(old["КоличествоУпаковок"])),
          }),
      Сумма: delta("Сумма"),
      СуммаНДС: delta("СуммаНДС"),
      СуммаСНДС: delta("СуммаСНДС"),
      // Валюта расчётов та же (иначе отказ выше): 1С пишет сюда ту же разницу.
      ...(diffFields.has("СуммаВзаиморасчетов") ? { СуммаВзаиморасчетов: delta("СуммаСНДС") } : {}),
      ...(diffFields.has("СуммаНДСВзаиморасчетов") ? { СуммаНДСВзаиморасчетов: delta("СуммаНДС") } : {}),
      ВариантОтражения: up ? more : less,
    });
    summary.push(
      `строка ${i + 1}: ${c.quantity === undefined ? `цена ${num(old["Цена"])} → ${price}` : `количество ${num(old["Количество"])} → ${quantity}`}, сумма ${num(old["СуммаСНДС"])} → ${withVat}`,
    );
    return { LineNumber: i + 1, ...next };
  });
  const total = goods.reduce((t, r) => t + cents((r as Row)["СуммаСНДС"]), 0) / 100;
  const headFields = await props(conn, side.set);
  const payload = {
    Date: date,
    Posted: false,
    ДокументОснование: refGuid(a.basisRef),
    ДокументОснование_Type: `StandardODATA.${side.basis}`,
    ...Object.fromEntries(HEAD.filter((f) => headFields.has(f) && f in basis).map((f) => [f, basis[f]])),
    ВидКорректировки: REASONS[a.reason],
    ТипКорректировки: "ОбычнаяКорректировка",
    ...(headFields.has("КорректировкаРеализации2_5") ? { КорректировкаРеализации2_5: true } : {}),
    Согласован: true,
    ДатаПлатежа: `${date.slice(0, 10)}T00:00:00`,
    СуммаДокумента: total,
    ...(a.comment ? { Комментарий: a.comment } : {}),
    Товары: goods,
    Расхождения: differences,
  };
  const change = differences.reduce((t, r) => t + cents(r["СуммаСНДС"]), 0) / 100;
  const notes = [
    `К ${side.basis === SIDES[0]!.basis ? "реализации" : "приобретению"} № ${String(basis["Number"]).trim()} от ${String(basis["Date"]).slice(0, 10)}: ${summary.slice(0, 20).join("; ")}${summary.length > 20 ? ` и ещё ${summary.length - 20}` : ""}. Сумма меняется на ${change}.`,
    ...(previous
      ? [
          `По этому документу уже есть корректировка № ${String(previous["Number"]).trim()}: новая считается от неё.`,
        ]
      : []),
    ...(cents(basis["СуммаДокумента"]) && basis["НалогообложениеНДС"] === "ПродажаОблагаетсяНДС"
      ? ["Корректировочный или исправленный счёт-фактуру оформите в 1С."]
      : []),
  ];
  return createCore(conn, side.set, payload, confirm, notes, (created) =>
    rowsOf(created, "Расхождения").length === differences.length
      ? undefined
      : "1С сохранила не все расхождения. Проверьте документ, прежде чем проводить.",
  );
}

/** Проведение: расчёты с партнёром изменились на сумму расхождений; после отмены движений нет. */
export async function verifyTradeCorrection(
  conn: Connection,
  entitySet: string,
  docRef: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  const side = await tradeCorrectionSide(conn, entitySet);
  if (!side) return undefined;
  const guid = refGuid(docRef);
  try {
    const records = await recordsOf(conn, side.register, entitySet, guid);
    const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(${odataGuid(guid)})?$format=json`);
    const want = post ? rowsOf(doc, "Расхождения").reduce((t, r) => t + cents(r["СуммаСНДС"]), 0) : 0;
    // Уменьшение 1С пишет обратной стороной, поэтому сверяется разница сторон (115 документов копии — все сошлись).
    const got = records.reduce(
      (t, r) => t + (r["RecordType"] === side.direction ? 1 : -1) * cents(r["Сумма"]),
      0,
    );
    const matched = got === want && (post || !records.length);
    return {
      movementsVerified: matched,
      movements: { register: side.register, expected: want / 100, found: got / 100 },
      ...(matched
        ? {}
        : {
            verified: false,
            note: "Расчёты с партнёром изменились не на сумму корректировки. Проверьте документ в 1С.",
          }),
    };
  } catch (e) {
    return {
      movementsVerified: false,
      movementsNote: `Проведение выполнено, движения прочитать не удалось: ${e instanceof Error ? e.message : String(e)}`,
    };
  }
}

export const CORRECTION_SETS = SIDES.map((s) => s.set);

export function registerCorrectionTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.document.create_correction",
    {
      title: "Создать корректировку реализации или приобретения",
      _meta: traits({ write: "create" }),
      description:
        "Корректировка проведённой реализации или поступления (в УТ, КА, ERP — приобретения) — когда документ " +
        "уже отдан партнёру и исправлять сам документ нельзя. Вид документа определяется по основанию basisRef. В lines — " +
        "только изменённые строки: номер строки основания и НОВОЕ значение price или quantity (не разница). УТ, КА, ERP: " +
        "продажа — только цена, закупка — цена или количество; если корректировка уже была, новая считается от неё. " +
        "Бухгалтерия: товары и услуги, цена или количество; повторная корректировка, документ прошлого года, агентские услуги — в 1С. " +
        "Скидки или сумма строки не из цены и количества — отказ с причиной. reason: " +
        "agreement — по согласованию сторон, mistake — исправление ошибки; НЕ выбирайте сами — уточните у пользователя. " +
        "После проведения сверяются расчёты с партнёром. Корректировочный счёт-фактура — в 1С. НЕПРОВЕДЁННЫЙ; провести — " +
        "post_document. В Рознице — отказ. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        basisRef: z
          .string()
          .trim()
          .min(1)
          .describe("Ref_Key проведённой реализации, поступления или приобретения"),
        lines: z
          .array(
            z.object({
              lineNumber: z.number().int().positive().describe("Номер строки в документе-основании"),
              price: z.number().min(0).optional().describe("Новая цена"),
              quantity: z
                .number()
                .min(0)
                .optional()
                .describe("Новое количество (в УТ, КА, ERP — только закупка)"),
              section: z
                .enum(["goods", "services"])
                .optional()
                .describe("Бухгалтерия: таблица строки, если в документе есть и товары, и услуги"),
            }),
          )
          .min(1)
          .describe("Изменённые строки"),
        reason: z.enum(["agreement", "mistake"]).describe("По согласованию сторон или исправление ошибки"),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        comment: z.string().optional().describe("Комментарий"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, confirm, ...a }) =>
      guard("write.document.create_correction", async () => createCorrection(ctx.db(database), a, confirm)),
  );
}
