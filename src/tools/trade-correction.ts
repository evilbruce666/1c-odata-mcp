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
import { databaseField, fail, guard } from "./_shared.js";
import { recordsOf } from "./trade-money.js";
import { round2 } from "./trade-sales.js";
import { confirmField, createCore, docDate } from "./write.js";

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
const NOT_COPIED = /^(Ref_Key|LineNumber|ИдентификаторСтроки|СтатусУказанияСерий.*|.*navigationLinkUrl)$/;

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

interface Change {
  lineNumber: number;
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
  if ((await unfRetail(conn)) || !(await tradeWriting(conn)))
    return fail(
      "Корректировку коннектор создаёт в Управлении торговлей, КА и ERP. В Бухгалтерии и Рознице — в 1С («Корректировка реализации», «Корректировка поступления»). Ничего не записано.",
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
    // Ставка — та же, что в строке: доля НДС берётся из прежних сумм, справочник ставок не нужен.
    const share = num(old["СуммаСНДС"]) ? num(old["СуммаНДС"]) / num(old["СуммаСНДС"]) : 0;
    const base = round2(quantity * price);
    const withVat = includesVat ? base : round2(base / (1 - share));
    const vat = round2(withVat * share);
    const next: Row = {
      ...row,
      Количество: quantity,
      ...("КоличествоУпаковок" in row
        ? {
            КоличествоУпаковок: round2(
              (num(old["КоличествоУпаковок"]) * quantity) / (num(old["Количество"]) || 1),
            ),
          }
        : {}),
      Цена: price,
      Сумма: base,
      СуммаНДС: vat,
      СуммаСНДС: withVat,
    };
    const delta = (k: string) => (cents(next[k]) - cents(old[k])) / 100;
    const up = delta("СуммаСНДС") > 0;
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
            Количество: quantity - num(old["Количество"]),
            КоличествоУпаковок: num(next["КоличествоУпаковок"]) - num(old["КоличествоУпаковок"]),
          }),
      Сумма: delta("Сумма"),
      СуммаНДС: delta("СуммаНДС"),
      СуммаСНДС: delta("СуммаСНДС"),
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
      description:
        "Управление торговлей, КА, ERP: корректировка проведённой реализации или приобретения товаров — когда документ " +
        "уже отдан партнёру и исправлять сам документ нельзя. Вид документа определяется по основанию basisRef. В lines — " +
        "только изменённые строки: номер строки основания и НОВОЕ значение price или quantity (не разница). Продажа — " +
        "только цена, закупка — цена или количество. Если корректировка уже была, новая считается от неё. reason: " +
        "agreement — по согласованию сторон, mistake — исправление ошибки; НЕ выбирайте сами — уточните у пользователя. " +
        "После проведения сверяются расчёты с партнёром. Корректировочный счёт-фактура — в 1С. НЕПРОВЕДЁННЫЙ; провести — " +
        "post_document. В Бухгалтерии и Рознице — отказ. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        basisRef: z.string().trim().min(1).describe("Ref_Key проведённой реализации или приобретения"),
        lines: z
          .array(
            z.object({
              lineNumber: z.number().int().positive().describe("Номер строки в документе-основании"),
              price: z.number().min(0).optional().describe("Новая цена"),
              quantity: z.number().min(0).optional().describe("Новое количество (только закупка)"),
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
