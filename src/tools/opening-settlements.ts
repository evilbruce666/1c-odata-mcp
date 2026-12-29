import { traits } from "./traits.js";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { tradeAccounting, unfRetail } from "../odata/configuration.js";
import { fetchAll } from "../odata/pagination.js";
import { requireEntity } from "../odata/publication.js";
import { buildQuery, odataGuid } from "../odata/query.js";
import { createResultSchema } from "../schemas/output.js";
import { databaseField, guard, organizationField } from "./_shared.js";
import { confirmField, createCore, resolveDefaultCurrency, resolveOrgRef } from "./write-core.js";

/**
 * Ввод начальных остатков расчётов: долги и авансы покупателей и поставщиков по договорам на дату. Проверено
 * проведением и движениями регистров расчётов 29.12.2026: КА 2.6 (kat), УТ 11 (utm), Розница 3.0 (rtl).
 *
 * УТ, КА и ERP: документ «Ввод остатков» (Document_ВводОстатков). Более новый «Ввод остатков взаиморасчётов» через
 * OData проводится БЕЗ движений — долг молча теряется, поэтому он только читается, при поиске повторов. Без договора, с
 * договором чужого вида и с расчётами по заказам или накладным 1С такой документ не проводит: отказываем заранее.
 * Розница: «Ввод начальных остатков» с признаком «Автоформирование» — 1С при проведении сама создаёт документ
 * расчётов (накладную или платёж), без него долг не закрыть оплатой по документу.
 */
export const TRADE_OPENING = "Document_ВводОстатков";
const TRADE_OPENING_NEW = "Document_ВводОстатковВзаиморасчетов";
export const UNF_OPENING = "Document_ВводНачальныхОстатков";
const UNF_SECTION = "РасчетыСПоставщикамиИПокупателями";
const CONTRACTS = "Catalog_ДоговорыКонтрагентов";

const BALANCES = ["customer_debt", "customer_advance", "supplier_debt", "supplier_advance"] as const;
type Balance = (typeof BALANCES)[number];
const OPERATION: Record<Balance, string> = {
  customer_debt: "ВводОстатковЗадолженностиКлиентов",
  customer_advance: "ВводОстатковАвансовКлиентов",
  supplier_debt: "ВводОстатковЗадолженностиПоставщикам",
  supplier_advance: "ВводОстатковАвансовПоставщикам",
};
const isCustomer = (b: Balance): boolean => b.startsWith("customer");
const isAdvance = (b: Balance): boolean => b.endsWith("advance");

const day = (what: string) =>
  z
    .string()
    .regex(/^\d{4}-\d{2}-\d{2}$/, "дата — YYYY-MM-DD")
    .describe(what);

const lineSchema = z.object({
  contractRef: z.string().trim().min(1).describe("Ref_Key договора: по нему вводится остаток"),
  amount: z.number().positive().describe("Сумма остатка, руб.; сторону задаёт balance"),
  counterpartyRef: z
    .string()
    .trim()
    .min(1)
    .optional()
    .describe("Ref_Key контрагента для сверки с владельцем договора"),
  dueDate: day("Срок оплаты долга YYYY-MM-DD (УТ, КА, ERP; по умолчанию — дата остатка)").optional(),
  documentNumber: z.string().trim().max(50).optional().describe("Номер исходного документа (УТ, КА, ERP)"),
  documentDate: day("Дата исходного документа YYYY-MM-DD (УТ, КА, ERP)").optional(),
});
type Line = z.infer<typeof lineSchema>;

export interface OpeningSettlementsInput {
  organization?: string | undefined;
  balance: Balance;
  date: string;
  lines: Line[];
  allowRepeat?: boolean | undefined;
  comment?: string | undefined;
}

const guid = (s: unknown): string =>
  String(s ?? "")
    .trim()
    .replace(/[{}']/g, "")
    .toLowerCase();
const same = (a: unknown, b: unknown): boolean => guid(a) === guid(b);
const filled = (s: unknown): boolean => !!guid(s) && !/^0{8}-/.test(guid(s));
const cents = (n: unknown): number => Math.round(Number(n ?? 0) * 100);
const refuse = (message: string): never => {
  throw new InputError(`${message} Ничего не записано.`);
};
const where = (i: number): string => `lines[${i + 1}]`;

/** Договоры строк — пачками: ссылка → карточка. */
async function readContracts(
  conn: Connection,
  refs: string[],
  select: string[],
): Promise<Map<string, ODataEntity>> {
  const out = new Map<string, ODataEntity>();
  for (let i = 0; i < refs.length; i += 20) {
    const part = refs.slice(i, i + 20);
    const { rows } = await fetchAll(
      conn.client,
      CONTRACTS,
      { select, filter: part.map((r) => `Ref_Key eq ${odataGuid(r)}`).join(" or ") },
      part.length + 1,
      part.length + 1,
    );
    for (const r of rows) out.set(guid(r["Ref_Key"]), r);
  }
  return out;
}

interface Checked {
  line: Line;
  contract: ODataEntity;
  counterparty: string;
}

/** Общие проверки договора: найден, не помечен, своя организация, свой контрагент, нужный вид, рубли. */
async function checkLines(
  conn: Connection,
  a: OpeningSettlementsInput,
  org: string,
  rub: string | undefined,
  fields: { owner: string; kind: string; currency: string; extra: string[] },
): Promise<Checked[]> {
  const seen = new Map<string, number>();
  for (const [i, l] of a.lines.entries()) {
    const key = `${guid(l.contractRef)}|${l.documentNumber ?? ""}|${l.documentDate ?? ""}`;
    if (seen.has(key))
      refuse(`${where(i)}: тот же договор и документ, что в lines[${seen.get(key)! + 1}], — сложите суммы.`);
    seen.set(key, i);
  }
  const found = await readContracts(
    conn,
    [...new Set(a.lines.map((l) => guid(l.contractRef)))],
    [
      "Ref_Key",
      "Description",
      "DeletionMark",
      "Организация_Key",
      fields.owner,
      fields.kind,
      fields.currency,
      ...fields.extra,
    ],
  );
  const want = isCustomer(a.balance) ? "СПокупателем" : "СПоставщиком";
  return a.lines.map((line, i) => {
    const c =
      found.get(guid(line.contractRef)) ?? refuse(`${where(i)}: договор ${line.contractRef} не найден.`);
    if (c["DeletionMark"] === true) refuse(`${where(i)}: договор помечен на удаление.`);
    if (!same(c["Организация_Key"], org)) refuse(`${where(i)}: договор другой организации.`);
    if (line.counterpartyRef && !same(line.counterpartyRef, c[fields.owner]))
      refuse(`${where(i)}: договор принадлежит другому контрагенту.`);
    if (c[fields.kind] !== want)
      refuse(`${where(i)}: для ${a.balance} нужен договор вида ${want}, а этот — ${String(c[fields.kind])}.`);
    if (rub && filled(c[fields.currency]) && !same(c[fields.currency], rub))
      refuse(`${where(i)}: договор в валюте — курс коннектор не подбирает; введите остаток в 1С.`);
    return { line, contract: c, counterparty: guid(c[fields.owner]) };
  });
}

/** Уже введённые остатки того же вида по тем же договорам: повтор удвоил бы долг. */
async function findRepeats(
  conn: Connection,
  sets: ReadonlyArray<{ set: string; filter: string; table: string; row: (r: ODataEntity) => unknown }>,
  org: string,
  contracts: ReadonlySet<string>,
): Promise<string[]> {
  const out: string[] = [];
  for (const s of sets) {
    const { rows, truncated } = await fetchAll(
      conn.client,
      s.set,
      {
        select: ["Ref_Key", "Number", "Date", s.table],
        filter: `Организация_Key eq ${odataGuid(org)} and DeletionMark eq false and ${s.filter}`,
      },
      50,
      1000,
    );
    if (truncated)
      refuse(`Документов ввода остатков больше 1000: повторы проверить нельзя, введите остаток в 1С.`);
    for (const d of rows)
      if (((d[s.table] as ODataEntity[] | undefined) ?? []).some((r) => contracts.has(guid(s.row(r)))))
        out.push(`№ ${String(d["Number"] ?? "").trim()} от ${String(d["Date"] ?? "").slice(0, 10)}`);
  }
  return out;
}

function repeatNote(a: OpeningSettlementsInput, repeats: string[]): string[] {
  if (!repeats.length) return [];
  const text = `Остаток этого вида по договору из строк уже введён: ${repeats.slice(0, 5).join(", ")}${repeats.length > 5 ? ` и ещё ${repeats.length - 5}` : ""}.`;
  if (!a.allowRepeat)
    refuse(
      `${text} Второй документ удвоит долг. Если это другая часть остатка, повторите с allowRepeat=true.`,
    );
  return [`${text} Записывается ещё один по allowRepeat — суммы сложатся.`];
}

async function tradePayload(conn: Connection, a: OpeningSettlementsInput, org: string) {
  await requireEntity(conn, [TRADE_OPENING], "Документ «Ввод остатков»");
  const rub = await resolveDefaultCurrency(conn);
  if (!rub) refuse("Рубль в справочнике «Валюты» не найден: валюта документа обязательна.");
  const rows = await checkLines(conn, a, org, rub, {
    owner: "Контрагент_Key",
    kind: "ТипДоговора",
    currency: "ВалютаВзаиморасчетов_Key",
    extra: ["Партнер_Key", "ПорядокРасчетов"],
  });
  for (const [i, r] of rows.entries()) {
    if (r.contract["ПорядокРасчетов"] !== "ПоДоговорамКонтрагентов")
      refuse(
        `${where(i)}: расчёты договора — «${String(r.contract["ПорядокРасчетов"])}», остаток по самому договору 1С не ` +
          "проводит. Введите его в 1С по заказу или накладной либо смените порядок расчётов договора.",
      );
    if (isAdvance(a.balance) && r.line.dueDate)
      refuse(`${where(i)}: dueDate — только для долга, не для аванса.`);
  }
  const entities = (await conn.getMetadata()).entities;
  const available = await conn.available();
  const operation = `ХозяйственнаяОперация eq '${OPERATION[a.balance]}'`;
  const repeats = await findRepeats(
    conn,
    [
      {
        set: TRADE_OPENING,
        filter: operation,
        table: "РасчетыСПартнерами",
        row: (r: ODataEntity) => r["Договор_Key"],
      },
      ...(available.has(TRADE_OPENING_NEW)
        ? [
            {
              set: TRADE_OPENING_NEW,
              filter: operation,
              table: "РасчетыСПартнерами",
              row: (r: ODataEntity) => (filled(r["Договор"]) ? r["Договор"] : r["ОбъектРасчетов"]),
            },
          ]
        : []),
    ],
    org,
    new Set(rows.map((r) => guid(r.contract["Ref_Key"]))),
  );
  // Признаки учёта есть не во всех версиях УТ 11: пишем те, что есть в схеме.
  const props = new Set(entities.get(TRADE_OPENING)?.properties.map((p) => p.name) ?? []);
  const flags = ["ОтражатьВОперативномУчете", "ОтражатьВБУиНУ", "ОтражатьВУУ"].filter((f) => props.has(f));
  const payload: Record<string, unknown> = {
    Date: `${a.date}T12:00:00`,
    Организация_Key: org,
    Валюта_Key: rub,
    ХозяйственнаяОперация: OPERATION[a.balance],
    ...Object.fromEntries(flags.map((f) => [f, true])),
    ...(a.comment ? { Комментарий: a.comment } : {}),
    РасчетыСПартнерами: rows.map(({ line, contract, counterparty }, i) => ({
      LineNumber: String(i + 1),
      Партнер_Key: guid(contract["Партнер_Key"]),
      Контрагент: counterparty,
      Контрагент_Type: "StandardODATA.Catalog_Контрагенты",
      Договор_Key: guid(contract["Ref_Key"]),
      ОбъектРасчетов: guid(contract["Ref_Key"]),
      ОбъектРасчетов_Type: `StandardODATA.${CONTRACTS}`,
      ВалютаВзаиморасчетов_Key: rub,
      Сумма: line.amount,
      СуммаРегл: line.amount,
      СуммаУпр: line.amount,
      ...(isAdvance(a.balance) ? {} : { ДатаПлатежа: `${line.dueDate ?? a.date}T00:00:00` }),
      ...(line.documentNumber ? { НомерРасчетногоДокумента: line.documentNumber } : {}),
      ...(line.documentDate ? { ДатаРасчетногоДокумента: `${line.documentDate}T00:00:00` } : {}),
    })),
  };
  return {
    payload,
    notes: [
      ...repeatNote(a, repeats),
      ...(!isAdvance(a.balance) && rows.some((r) => !r.line.dueDate)
        ? ["Без dueDate срок оплаты — дата остатка: на следующий день долг попадёт в просроченные."]
        : []),
      "Документ создаётся непроведённым; провести — write.document.post_document (сверяет движения по расчётам).",
      "Бухгалтерских проводок при проведении в КА и ERP нет: их делает отражение документов в регламентированном учёте.",
    ],
  };
}

async function unfPayload(conn: Connection, a: OpeningSettlementsInput, org: string) {
  await requireEntity(conn, [UNF_OPENING], "Документ «Ввод начальных остатков»");
  if (a.lines.some((l) => l.dueDate || l.documentNumber || l.documentDate))
    refuse(
      "В Рознице и УНФ dueDate, documentNumber и documentDate не задаются: документ расчётов создаёт 1С.",
    );
  const rub = await resolveDefaultCurrency(conn);
  const rows = await checkLines(conn, a, org, rub, {
    owner: "Owner",
    kind: "ВидДоговора",
    currency: "ВалютаРасчетов_Key",
    extra: [],
  });
  const advance = isAdvance(a.balance);
  const table = isCustomer(a.balance) ? "РасчетыСПокупателями" : "РасчетыСПоставщиками";
  const repeats = await findRepeats(
    conn,
    [
      {
        set: UNF_OPENING,
        filter: `РазделУчета eq '${UNF_SECTION}'`,
        table,
        row: (r: ODataEntity) => (r["ПризнакАванса"] === advance ? r["Договор_Key"] : ""),
      },
    ],
    org,
    new Set(rows.map((r) => guid(r.contract["Ref_Key"]))),
  );
  const payload: Record<string, unknown> = {
    Date: `${a.date}T12:00:00`,
    Организация_Key: org,
    РазделУчета: UNF_SECTION,
    Автоформирование: true,
    ...(a.comment ? { Комментарий: a.comment } : {}),
    [table]: rows.map(({ line, contract, counterparty }, i) => ({
      LineNumber: String(i + 1),
      Контрагент_Key: counterparty,
      Договор_Key: guid(contract["Ref_Key"]),
      ПризнакАванса: advance,
      Сумма: line.amount,
      СуммаВал: line.amount,
    })),
  };
  return {
    payload,
    notes: [
      ...(rub
        ? []
        : [
            "Валюта договоров не проверена: рубль в справочнике «Валюты» не найден — расчёты считаются рублёвыми.",
          ]),
      ...repeatNote(a, repeats),
      "При проведении 1С сама создаст документ расчётов по каждой строке (накладную или платёж, непроведённый). Если " +
        "остаток отмените, эти документы пометьте на удаление отдельно.",
      "Документ создаётся непроведённым; провести — write.document.post_document (сверяет движения по расчётам).",
    ],
  };
}

export async function createOpeningSettlements(
  conn: Connection,
  a: OpeningSettlementsInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const unf = await unfRetail(conn);
  if (!unf && !(await tradeAccounting(conn)))
    refuse(
      "Ввод остатков расчётов поддержан в УТ 11, КА 2, ERP 2, Рознице и УНФ. В Бухгалтерии остатки вводит «Помощник " +
        "ввода остатков»: документ коннектора там проведением не проверен.",
    );
  const org = await resolveOrgRef(conn, a.organization);
  const { payload, notes } = unf ? await unfPayload(conn, a, org) : await tradePayload(conn, a, org);
  return createCore(conn, unf ? UNF_OPENING : TRADE_OPENING, payload, confirm, notes, () => undefined);
}

const CHECKS: Record<string, { tables: Record<string, string> }> = {
  [TRADE_OPENING]: { tables: { РасчетыСПартнерами: "" } },
  [UNF_OPENING]: {
    tables: {
      РасчетыСПокупателями: "AccumulationRegister_РасчетыСПокупателями",
      РасчетыСПоставщиками: "AccumulationRegister_РасчетыСПоставщиками",
    },
  },
};

/** Сверка после проведения: движения по расчётам равны суммам строк. Признака «проведён» мало (см. начало файла). */
export async function verifyOpeningSettlements(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  const check = CHECKS[entitySet];
  if (!check || !((await unfRetail(conn)) || (await tradeAccounting(conn)))) return undefined;
  const id = guid(ref);
  const tables = Object.keys(check.tables);
  const trade = entitySet === TRADE_OPENING;
  const doc = await conn.client.getEntity<ODataEntity>(
    `${entitySet}(${odataGuid(id)})${buildQuery({ select: [...tables, ...(trade ? ["ХозяйственнаяОперация"] : [])] })}`,
  );
  const expected = new Map<string, number>();
  for (const [table, register] of Object.entries(check.tables)) {
    const rows = (doc[table] as ODataEntity[] | undefined) ?? [];
    if (!rows.length) continue;
    const name =
      register ||
      (String(doc["ХозяйственнаяОперация"]).endsWith("Поставщикам")
        ? "AccumulationRegister_РасчетыСПоставщиками"
        : "AccumulationRegister_РасчетыСКлиентами");
    expected.set(
      name,
      rows.reduce((s, r) => s + cents(r["Сумма"]), 0),
    );
  }
  if (!expected.size)
    return {
      movementsNote: `${post ? "Проведено" : "Проведение отменено"}; строк расчётов в документе нет — движения других разделов коннектор не сверяет, проверьте в 1С.`,
    };
  const registers = [...expected.keys()].join(", ");
  const mismatches: string[] = [];
  let found = 0;
  try {
    for (const [register, sum] of expected) {
      const { value } = await conn.client.getCollection<ODataEntity>(
        `${register}_RecordType${buildQuery({
          filter: `Recorder eq cast(${odataGuid(id)}, '${entitySet}')`,
          select: ["Сумма", "Active"],
        })}`,
      );
      const rows = value.filter((r) => r["Active"] !== false);
      found += rows.length;
      const moved = rows.reduce((s, r) => s + Math.abs(cents(r["Сумма"])), 0);
      if (post && moved !== sum)
        mismatches.push(`${register}: движения ${moved / 100}, в строках ${sum / 100}`);
      if (!post && rows.length) mismatches.push(`${register}: после отмены осталось записей: ${rows.length}`);
    }
  } catch (e) {
    return {
      movementsNote:
        `${post ? "Проведено" : "Проведение отменено"}; движения по расчётам прочитать не удалось ` +
        `(${e instanceof Error ? e.message : String(e)}) — опубликуйте ${registers} или проверьте в 1С.`,
    };
  }
  const matched = !mismatches.length;
  return {
    movementsVerified: matched,
    movements: { register: registers, found, ...(matched ? {} : { mismatches }) },
    ...(matched
      ? {}
      : {
          verified: false,
          note: post
            ? "Документ проведён, но движения по расчётам не совпали с суммами строк — проверьте документ в 1С."
            : "Проведение отменено, но движения по расчётам остались — проверьте документ в 1С.",
        }),
  };
}

export function registerOpeningSettlementsTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.money.create_opening_settlements",
    {
      title: "Ввести начальные остатки расчётов",
      _meta: traits({ write: "create" }),
      description:
        "Начальные остатки расчётов с контрагентами по договорам на дату — при старте новой базы. balance: " +
        "customer_debt — долг покупателя, customer_advance — его аванс, supplier_debt — наш долг поставщику, " +
        "supplier_advance — наш аванс; один вид — один документ. УТ, КА 2, ERP 2 — «Ввод остатков», только договоры с " +
        "расчётами по договорам; Розница и УНФ — «Ввод начальных остатков», документы расчётов 1С создаёт сама. " +
        "Чужой, помеченный или валютный договор и повторный ввод по тому же договору — отказ. Бухгалтерия не " +
        "поддержана. Обычный зачёт или перенос долга — create_debt_adjustment. Документ НЕПРОВЕДЁННЫЙ; провести — " +
        "post_document (сверка движений по расчётам). dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        balance: z.enum(BALANCES).describe("Вид остатка: долг или аванс покупателя или поставщика"),
        date: day("Дата остатка YYYY-MM-DD, обычно последний день перед началом учёта"),
        lines: z.array(lineSchema).min(1).max(100).describe("Остатки по договорам"),
        allowRepeat: z
          .boolean()
          .optional()
          .describe("true — ввести ещё один остаток по договору, где он уже введён (суммы сложатся)"),
        comment: z.string().trim().max(500).optional().describe("Комментарий"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.money.create_opening_settlements", async () =>
        createOpeningSettlements(ctx.db(a.database), a, a.confirm),
      ),
  );
}
