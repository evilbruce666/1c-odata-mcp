import { LOAN_PART_NAMES, LOAN_PARTS, LOAN_ROWS, readLoanContracts, type LoanNature } from "./loans.js";
import { traits } from "./traits.js";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { tradeAccounting, unfRetail } from "../odata/configuration.js";
import { fetchAll } from "../odata/pagination.js";
import { requireEntity } from "../odata/publication.js";
import { odataGuid } from "../odata/query.js";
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
/** Новый отдельный документ остатков по кредитам: создаём прежним «Вводом остатков», этот — только при поиске повторов. */
const LOAN_OPENING_NEW = "Document_ВводОстатковПоФинансовымИнструментам";
export const UNF_OPENING = "Document_ВводНачальныхОстатков";
const UNF_SECTION = "РасчетыСПоставщикамиИПокупателями";
const CONTRACTS = "Catalog_ДоговорыКонтрагентов";

const PARTNER_BALANCES = ["customer_debt", "customer_advance", "supplier_debt", "supplier_advance"] as const;
/** Остаток по договору кредита, займа, депозита → характер договора. */
const LOAN_BALANCES = {
  loan_debt: "КредитИлиЗайм",
  loan_issued: "ЗаймВыданный",
  deposit: "Депозит",
} as const satisfies Record<string, LoanNature>;
type LoanBalance = keyof typeof LOAN_BALANCES;
const BALANCES = [...PARTNER_BALANCES, "loan_debt", "loan_issued", "deposit"] as const;
type Balance = (typeof PARTNER_BALANCES)[number];
const isLoan = (b: Balance | LoanBalance): b is LoanBalance => Object.hasOwn(LOAN_BALANCES, b);
export const LOAN_OPENING = "ВводОстатковПоДоговорамКредитовИДепозитов";
const OPERATION: Record<Balance, string> = {
  customer_debt: "ВводОстатковЗадолженностиКлиентов",
  customer_advance: "ВводОстатковАвансовКлиентов",
  supplier_debt: "ВводОстатковЗадолженностиПоставщикам",
  supplier_advance: "ВводОстатковАвансовПоставщикам",
};
const isCustomer = (b: Balance): boolean => b.startsWith("customer");
const isAdvance = (b: Balance): boolean => b.endsWith("advance");

export const day = (what: string) =>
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
  loanPart: z
    .enum(LOAN_PART_NAMES)
    .optional()
    .describe(
      "Для loan_debt, loan_issued и deposit обязательно: principal — основной долг, interest — проценты, fee — комиссия",
    ),
});
type Line = z.infer<typeof lineSchema>;

export interface OpeningSettlementsInput<B = Balance> {
  organization?: string | undefined;
  balance: B;
  date: string;
  lines: Line[];
  allowRepeat?: boolean | undefined;
  comment?: string | undefined;
}

export const guid = (s: unknown): string =>
  String(s ?? "")
    .trim()
    .replace(/[{}']/g, "")
    .toLowerCase();
const same = (a: unknown, b: unknown): boolean => guid(a) === guid(b);
export const filled = (s: unknown): boolean => !!guid(s) && !/^0{8}-/.test(guid(s));
export const refuse = (message: string): never => {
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

/** found — уже введённые документы; unchecked — документы 1С, которых нет в OData: повтор в них не виден. */
export interface Repeats {
  found: string[];
  unchecked: string[];
}

/**
 * Уже введённые остатки с теми же ключами (договор, товар, касса): повтор удвоил бы остаток. sets — все документы,
 * которыми такой остаток вводит 1С: закрытый в OData не отличить от отсутствующего в этой версии, поэтому он назван.
 */
export async function findRepeats(
  conn: Connection,
  sets: ReadonlyArray<{ set: string; filter: string; table: string; row: (r: ODataEntity) => unknown }>,
  org: string,
  keys: ReadonlySet<string>,
): Promise<Repeats> {
  const out: string[] = [];
  const available = await conn.available();
  const unchecked = sets.filter((s) => !available.has(s.set)).map((s) => s.set);
  for (const s of sets) {
    if (!available.has(s.set)) continue;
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
      if (((d[s.table] as ODataEntity[] | undefined) ?? []).some((r) => keys.has(guid(s.row(r)))))
        out.push(`№ ${String(d["Number"] ?? "").trim()} от ${String(d["Date"] ?? "").slice(0, 10)}`);
  }
  return { found: out, unchecked };
}

/** Отказ на повтор или, с allowRepeat, заметка. Непроверенный документ — всегда заметка. what — что уже введено: «Остаток этого вида по договору из строк». */
export function repeatNote(
  what: string,
  allowRepeat: boolean | undefined,
  { found: repeats, unchecked }: Repeats,
): string[] {
  const notes = unchecked.length
    ? [
        `Повтор проверен не полностью: ${unchecked.join(", ")} нет в OData (закрыт или его нет в этой версии 1С). Если ` +
          "остаток уже вводили этим документом, новый его удвоит — проверьте в 1С.",
      ]
    : [];
  if (!repeats.length) return notes;
  const text = `${what} уже введён: ${repeats.slice(0, 5).join(", ")}${repeats.length > 5 ? ` и ещё ${repeats.length - 5}` : ""}.`;
  if (!allowRepeat)
    refuse(
      `${text} Второй документ удвоит остаток. Если это другая часть остатка, повторите с allowRepeat=true.`,
    );
  return [...notes, `${text} Записывается ещё один по allowRepeat — суммы сложатся.`];
}
const CONTRACT_BALANCE = "Остаток этого вида по договору из строк";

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
      {
        set: TRADE_OPENING_NEW,
        filter: operation,
        table: "РасчетыСПартнерами",
        row: (r: ODataEntity) => (filled(r["Договор"]) ? r["Договор"] : r["ОбъектРасчетов"]),
      },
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
      ...repeatNote(CONTRACT_BALANCE, a.allowRepeat, repeats),
      ...(!isAdvance(a.balance) && rows.some((r) => !r.line.dueDate)
        ? ["Без dueDate срок оплаты — дата остатка: на следующий день долг попадёт в просроченные."]
        : []),
      "Документ создаётся непроведённым; провести — write.document.post_document (сверяет движения по расчётам).",
      "Бухгалтерских проводок при проведении в КА и ERP нет: их делает отражение документов в регламентированном учёте.",
    ],
  };
}

/** Остатки по кредитам, займам и депозитам: та же форма «Ввод остатков», своя таблица и свой справочник договоров. */
async function loanPayload(conn: Connection, a: OpeningSettlementsInput<LoanBalance>, org: string) {
  await requireEntity(conn, [TRADE_OPENING], "Документ «Ввод остатков»");
  const props = new Set(
    (await conn.getMetadata()).entities.get(TRADE_OPENING)?.properties.map((p) => p.name),
  );
  if (!props.has(LOAN_ROWS)) refuse("В «Вводе остатков» этой базы нет расчётов по кредитам и займам.");
  const rub = await resolveDefaultCurrency(conn);
  if (!rub) refuse("Рубль в справочнике «Валюты» не найден: валюта документа обязательна.");
  const keyOf = (contract: unknown, part: unknown) => `${guid(contract)}|${guid(part)}`;
  const seen = new Set<string>();
  for (const [i, l] of a.lines.entries()) {
    if (!l.loanPart) refuse(`${where(i)}: укажите loanPart — principal, interest или fee.`);
    if (l.dueDate || l.documentNumber || l.documentDate)
      refuse(`${where(i)}: dueDate, documentNumber и documentDate у кредита не задаются.`);
    const key = keyOf(l.contractRef, LOAN_PARTS[l.loanPart!]);
    if (seen.has(key)) refuse(`${where(i)}: тот же договор и вид суммы уже есть — сложите суммы.`);
    seen.add(key);
  }
  const contracts = await readLoanContracts(
    conn,
    a.lines.map((l) => l.contractRef),
    { org, rub, nature: LOAN_BALANCES[a.balance], where },
  );
  for (const [i, l] of a.lines.entries())
    if (l.counterpartyRef && !same(l.counterpartyRef, contracts[i]!.counterparty))
      refuse(`${where(i)}: договор принадлежит другому контрагенту.`);
  const repeats = await findRepeats(
    conn,
    [TRADE_OPENING, LOAN_OPENING_NEW].map((set) => ({
      set,
      filter: `ХозяйственнаяОперация eq '${LOAN_OPENING}'`,
      table: LOAN_ROWS,
      row: (r: ODataEntity) => keyOf(r["Договор_Key"], r["ТипСуммы"]),
    })),
    org,
    seen,
  );
  const payload: Record<string, unknown> = {
    Date: `${a.date}T12:00:00`,
    Организация_Key: org,
    Валюта_Key: rub,
    ХозяйственнаяОперация: LOAN_OPENING,
    ...Object.fromEntries(
      ["ОтражатьВОперативномУчете", "ОтражатьВБУиНУ", "ОтражатьВУУ"]
        .filter((f) => props.has(f))
        .map((f) => [f, true]),
    ),
    ...(a.comment ? { Комментарий: a.comment } : {}),
    [LOAN_ROWS]: a.lines.map((l, i) => ({
      LineNumber: String(i + 1),
      Партнер_Key: contracts[i]!.partner,
      Контрагент_Key: contracts[i]!.counterparty,
      Договор_Key: contracts[i]!.ref,
      ТипСуммы: LOAN_PARTS[l.loanPart!],
      Сумма: l.amount,
      СуммаРегл: l.amount,
      СуммаУпр: l.amount,
    })),
  };
  return {
    payload,
    notes: [
      ...repeatNote("Остаток по договору и виду суммы из строк", a.allowRepeat, repeats),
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
      ...repeatNote(CONTRACT_BALANCE, a.allowRepeat, repeats),
      "При проведении 1С сама создаст документ расчётов по каждой строке (накладную или платёж, непроведённый). Если " +
        "остаток отмените, эти документы пометьте на удаление отдельно.",
      "Документ создаётся непроведённым; провести — write.document.post_document (сверяет движения по расчётам).",
    ],
  };
}

export async function createOpeningSettlements(
  conn: Connection,
  a: OpeningSettlementsInput<Balance | LoanBalance>,
  confirm: boolean,
): Promise<CallToolResult> {
  const unf = await unfRetail(conn);
  if (!unf && !(await tradeAccounting(conn)))
    refuse(
      "Ввод остатков расчётов поддержан в УТ 11, КА 2, ERP 2, Рознице и УНФ. В Бухгалтерии остатки вводит «Помощник ввода остатков»: он заводит к каждой строке документ расчётов, без которого долг остаётся неполным.",
    );
  const org = await resolveOrgRef(conn, a.organization);
  const { balance } = a;
  if (isLoan(balance)) {
    if (unf)
      refuse(
        "Остатки по кредитам и займам в Рознице и УНФ коннектор не вводит: оформите «Ввод остатков» в 1С.",
      );
    const loan = await loanPayload(conn, { ...a, balance }, org);
    return createCore(conn, TRADE_OPENING, loan.payload, confirm, loan.notes, () => undefined);
  }
  if (a.lines.some((l) => l.loanPart))
    refuse("loanPart — только для остатков по кредитам, займам и депозитам.");
  const partners = { ...a, balance };
  const { payload, notes } = unf
    ? await unfPayload(conn, partners, org)
    : await tradePayload(conn, partners, org);
  return createCore(conn, unf ? UNF_OPENING : TRADE_OPENING, payload, confirm, notes, () => undefined);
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
        "расчётами по договорам; там же loan_debt — наш долг по кредиту или займу, loan_issued — выданный заём, deposit — " +
        "депозит (договор кредита, loanPart в строке). Розница и УНФ — «Ввод начальных остатков», документы расчётов 1С создаёт сама. " +
        "Чужой, помеченный или валютный договор и повторный ввод по тому же договору — отказ. Бухгалтерия не " +
        "поддержана. Обычный зачёт или перенос долга — create_debt_adjustment. Документ НЕПРОВЕДЁННЫЙ; провести — " +
        "post_document (сверка движений по расчётам). dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        balance: z
          .enum(BALANCES)
          .describe("Вид остатка: долг или аванс покупателя или поставщика, кредит, заём, депозит"),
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
