import { traits } from "./traits.js";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { round2 as round } from "../odata/money.js";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { accountsByCode, readByRefs } from "../odata/accounting.js";
import { noAccountingRefusal, tradeWriting, unfRetail } from "../odata/configuration.js";
import { requireEntity } from "../odata/publication.js";
import { and, buildQuery, odataGuid, refGuid } from "../odata/query.js";
import { localToday } from "../odata/settlements-aging.js";
import { createResultSchema } from "../schemas/output.js";
import { databaseField, fail, guard, organizationField } from "./_shared.js";
import { reconciliation } from "./card.js";
import { confirmField, createCore, docDate, resolveDefaultCurrency, resolveOrgRef } from "./write-core.js";

/**
 * Документ «Акт сверки расчётов с контрагентом» Бухгалтерии 3.0. Строки — те же, что отдаёт get_reconciliation. Рабочая база
 * (24.12.2026, 40 актов): дебет и кредит по документам, представление «Продажа (12 от 01.12.2026)», сальдо на начало со
 * знаком «в пользу организации». Движений акт не делает.
 */
const ACT = "Document_АктСверкиВзаиморасчетов";
const MAX_LINES = 1000;
/** Деньги в акте называются «Оплата» независимо от стороны. */
const MONEY = /Списание|РасчетныйСчет|КассовыйОрдер|ПлатежнойКарт|Эквайринг/;

const ru = (day: string) => day.slice(0, 10).split("-").reverse().join(".");

export interface ReconciliationLine {
  date: string;
  document?: string;
  documentRef?: string;
  printNumber?: string;
  /** Дата в представлении, если она не дата строки: у входящих документов — дата контрагента. */
  printDate?: string;
  contractRef?: string;
  debit?: number;
  credit?: number;
}

export function actRow(l: ReconciliationLine, i: number): Record<string, unknown> {
  const what = MONEY.test(l.document ?? "") ? "Оплата" : l.debit ? "Продажа" : "Приход";
  return {
    LineNumber: i + 1,
    ...(l.contractRef ? { Договор_Key: l.contractRef } : {}),
    Дата: `${l.date.slice(0, 10)}T00:00:00`,
    ...(l.documentRef
      ? { Документ: l.documentRef, Документ_Type: `StandardODATA.Document_${l.document}` }
      : {}),
    Представление: `${what} (${l.printNumber ? `${l.printNumber} от ` : ""}${ru(l.printDate ?? l.date)})`,
    ...(l.debit ? { Дебет: l.debit } : {}),
    ...(l.credit ? { Кредит: l.credit } : {}),
  };
}

const INCOMING = ["НомерВходящегоДокумента", "ДатаВходящегоДокумента"] as const;

/** Поступления и банк 1С называет в акте номером и датой документа контрагента, а не нашим внутренним номером. */
async function withIncomingNumbers(
  conn: Connection,
  lines: readonly ReconciliationLine[],
): Promise<ReconciliationLine[]> {
  const meta = (await conn.getMetadata()).entities;
  const incoming = new Map<string, ODataEntity>();
  for (const document of new Set(lines.flatMap((l) => (l.document ? [l.document] : [])))) {
    const set = `Document_${document}`;
    const props = new Set(meta.get(set)?.properties.map((p) => p.name) ?? []);
    if (!INCOMING.every((f) => props.has(f))) continue;
    const refs = lines.flatMap((l) => (l.document === document && l.documentRef ? [l.documentRef] : []));
    for (const [ref, d] of await readByRefs(conn, set, refs, ["Ref_Key", ...INCOMING])) incoming.set(ref, d);
  }
  return lines.map((l) => {
    const d = l.documentRef ? incoming.get(l.documentRef) : undefined;
    const number = String(d?.["НомерВходящегоДокумента"] ?? "").trim();
    const date = String(d?.["ДатаВходящегоДокумента"] ?? "").slice(0, 10);
    return number && date && !date.startsWith("0001") ? { ...l, printNumber: number, printDate: date } : l;
  });
}

interface ActInput {
  organization?: string | undefined;
  counterpartyRef: string;
  contractRef?: string | undefined;
  from: string;
  to: string;
  date?: string | undefined;
  mirror: boolean;
  comment?: string | undefined;
}

async function createAct(conn: Connection, a: ActInput, confirm: boolean): Promise<CallToolResult> {
  if (await unfRetail(conn))
    return fail("В Рознице и УНФ акт сверки коннектор не создаёт. Ничего не записано.");
  if (await tradeWriting(conn))
    return fail(
      "В Управлении торговлей, КА и ERP сверка — другой документ, его заполняет форма 1С: создайте его там. Данные для сверки — " +
        "read.counterparty.get_reconciliation (по проводкам) или read.analytics.get_partner_settlements. Ничего не записано.",
    );
  const refusal = await noAccountingRefusal(conn, "Акт сверки собирается по проводкам.");
  if (refusal) return fail(`${refusal} Ничего не записано.`);
  await requireEntity(conn, [ACT], "Документ «Акт сверки расчётов с контрагентом»");
  if (a.from > a.to)
    return fail(`Период задан наоборот: from (${a.from}) позже to (${a.to}). Ничего не записано.`);
  if (a.to > localToday()) return fail(`Конец периода ${a.to} ещё не наступил. Ничего не записано.`);
  const org = await resolveOrgRef(conn, a.organization);
  const counterparty = refGuid(a.counterpartyRef);
  const contract = a.contractRef ? refGuid(a.contractRef) : undefined;
  if (contract) {
    const c = [
      ...(
        await readByRefs(conn, "Catalog_ДоговорыКонтрагентов", [contract], ["Ref_Key", "Owner_Key"])
      ).values(),
    ][0];
    if (!c || String(c["Owner_Key"]).toLowerCase() !== counterparty.toLowerCase())
      throw new InputError(`Договор ${a.contractRef} не найден или другого контрагента. Ничего не записано.`);
  }
  const data = await reconciliation(conn, {
    organization: org,
    counterpartyRef: counterparty,
    contractRef: contract,
    from: a.from,
    to: a.to,
    offset: 0,
    whole: true,
  });
  if (!data.consistent)
    return fail(
      "Сальдо по строкам не совпало с регистром — данные менялись во время чтения. Повторите. Ничего не записано.",
    );
  const lines = data.lines as ReconciliationLine[];
  const opening = data.opening.inFavorOf === "контрагента" ? -data.opening.amount : data.opening.amount;
  if (!lines.length && !opening)
    return fail("За период нет ни движений, ни остатков по расчётам: сверять нечего. Ничего не записано.");
  if (lines.length > MAX_LINES)
    return fail(
      `В акте ${lines.length} строк, больше ${MAX_LINES}: сузьте период или укажите договор. Ничего не записано.`,
    );
  // Представитель и список счетов — как в последнем акте организации: их в 1С настраивают один раз.
  const last = (
    await conn.client.getCollection<ODataEntity>(
      `${ACT}${buildQuery({ filter: and("DeletionMark eq false", `Организация_Key eq ${odataGuid(org)}`), orderby: "Date desc", top: 1 })}`,
    )
  ).value[0];
  const previous = ((last?.["СписокСчетов"] as ODataEntity[] | undefined) ?? []).map((r) => ({
    Счет_Key: r["Счет_Key"],
    УчаствуетВРасчетах: r["УчаствуетВРасчетах"],
  }));
  const accounts = previous.length
    ? previous
    : [...(await accountsByCode(conn, ["60", "62", "76"])).values()].map((ref) => ({
        Счет_Key: ref,
        УчаствуетВРасчетах: true,
      }));
  const rows = (await withIncomingNumbers(conn, lines)).map(actRow);
  const mirrored = rows.map(({ Дебет, Кредит, ...r }) => ({
    ...r,
    ...(Кредит ? { Дебет: Кредит } : {}),
    ...(Дебет ? { Кредит: Дебет } : {}),
  }));
  const signer = String(last?.["ПредставительОрганизации_Key"] ?? "");
  const payload = {
    Date: await docDate(conn, a.date),
    Posted: false,
    Организация_Key: org,
    Контрагент_Key: counterparty,
    ...(contract ? { ДоговорКонтрагента_Key: contract } : {}),
    ВалютаДокумента_Key: await resolveDefaultCurrency(conn),
    ДатаНачала: `${a.from}T00:00:00`,
    ДатаОкончания: `${a.to}T00:00:00`,
    ОстатокНаНачало: round(opening),
    ...(signer && !/^0{8}-/.test(signer) ? { ПредставительОрганизации_Key: signer } : {}),
    ...(a.comment ? { Комментарий: a.comment } : {}),
    ПоДаннымОрганизации: rows,
    ...(a.mirror
      ? { ОстатокНаНачалоПоДаннымКонтрагента: round(-opening), ПоДаннымКонтрагента: mirrored }
      : {}),
    СписокСчетов: accounts.map((r, i) => ({ LineNumber: i + 1, ...r })),
  };
  const notes = [
    `«${data.counterparty}», ${ru(a.from)}–${ru(a.to)}: строк ${rows.length}, на начало ${data.opening.amount}${data.opening.inFavorOf ? ` в пользу ${data.opening.inFavorOf}` : ""}, ` +
      `на конец ${data.closing.amount}${data.closing.inFavorOf ? ` в пользу ${data.closing.inFavorOf}` : ""}.`,
    a.mirror
      ? "Данные контрагента заполнены зеркально вашим: сам контрагент их не подтверждал."
      : "Данные контрагента не заполнены: их вносят после его ответа (mirror=true — заполнить зеркально вашим).",
    "Движений акт не делает. Напечатать и отправить его — в 1С.",
  ];
  return createCore(conn, ACT, payload, confirm, notes, (created) => {
    const saved = ((created["ПоДаннымОрганизации"] as unknown[] | undefined) ?? []).length;
    return saved === rows.length
      ? undefined
      : `1С сохранила строк ${saved} из ${rows.length}. Проверьте документ.`;
  });
}

const dayField = z.string().regex(/^\d{4}-\d{2}-\d{2}$/, "дата — YYYY-MM-DD");

export function registerReconciliationActTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.counterparty.create_reconciliation_act",
    {
      title: "Создать акт сверки",
      _meta: traits({ write: "create" }),
      description:
        "Бухгалтерия: документ «Акт сверки расчётов с контрагентом» за период, заполненный по данным организации — теми же " +
        "строками и сальдо, что read.counterparty.get_reconciliation. Данные контрагента не заполняются (mirror=true — " +
        "зеркально вашим). Представитель и список счетов — как в последнем акте организации. Движений акт не делает; " +
        "печатают его из 1С. Управление торговлей, КА, ERP, Розница — отказ. НЕПРОВЕДЁННЫЙ. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        counterpartyRef: z.string().trim().min(1).describe("Ref_Key контрагента"),
        contractRef: z.string().trim().min(1).optional().describe("Ref_Key договора — сверка только по нему"),
        from: dayField.describe("Начало периода YYYY-MM-DD"),
        to: dayField.describe("Конец периода YYYY-MM-DD"),
        date: z
          .string()
          .optional()
          .describe("Дата документа YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        mirror: z
          .boolean()
          .default(false)
          .describe("Заполнить данные контрагента зеркально данным организации"),
        comment: z.string().optional().describe("Комментарий"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, confirm, ...a }) =>
      guard("write.counterparty.create_reconciliation_act", async () =>
        createAct(ctx.db(database), a, confirm),
      ),
  );
}
