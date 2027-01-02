import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { readByRefs as readRefs } from "../odata/accounting.js";
import { unfRetail } from "../odata/configuration.js";
import { ODataError } from "../odata/errors.js";
import { EMPTY_REF } from "../odata/pricing.js";
import { and, buildQuery, odataGuid } from "../odata/query.js";
import { fail } from "./_shared.js";
import { createCore, docDate, resolveOrgRef } from "./write-core.js";

/**
 * Деньги 1С:Розница 3.0 и УНФ: поступление в кассу, расход из кассы, поступление на счёт и расход со счёта — расчёты
 * с покупателями и поставщиками. Кассу (банковский счёт), статью ДДС, подразделение и хозяйственную операцию 1С ставит
 * сама при записи (живая rtl, 17.12.2026). Строка расшифровки — договор и сумма; с settlementDocRef — накладная, которую
 * закрывает оплата (как в демо-данных: «не аванс», документ — расходная или приходная накладная), без него — аванс.
 */

export type UnfMoneyKind = "cashIn" | "cashOut" | "bankIn" | "bankOut";

const SETS: Record<UnfMoneyKind, string> = {
  cashIn: "Document_ПоступлениеВКассу",
  cashOut: "Document_РасходИзКассы",
  bankIn: "Document_ПоступлениеНаСчет",
  bankOut: "Document_РасходСоСчета",
};
export const UNF_MONEY_SETS = new Set(Object.values(SETS));

/** Вид операции Розницы: сторона расчётов, вид договора, документ расчётов, знак денег и итога расчётов. */
interface Op {
  party: "customer" | "supplier";
  contract: string;
  doc: string;
}
const OPS: Record<string, Op> = {
  ОтПокупателя: { party: "customer", contract: "СПокупателем", doc: "Document_РасходнаяНакладная" },
  Покупателю: { party: "customer", contract: "СПокупателем", doc: "Document_ПриходнаяНакладная" },
  ОтПоставщика: { party: "supplier", contract: "СПоставщиком", doc: "Document_РасходнаяНакладная" },
  Поставщику: { party: "supplier", contract: "СПоставщиком", doc: "Document_ПриходнаяНакладная" },
};
/** Какие виды операций у какого документа и как называются они в Бухгалтерии и УТ. */
const KIND_OPS: Record<UnfMoneyKind, Record<string, string>> = {
  cashIn: {
    ОтПокупателя: "ОтПокупателя",
    ОплатаПокупателя: "ОтПокупателя",
    ОтПоставщика: "ОтПоставщика",
    ВозвратОтПоставщика: "ОтПоставщика",
  },
  bankIn: {
    ОтПокупателя: "ОтПокупателя",
    ОплатаПокупателя: "ОтПокупателя",
    ОтПоставщика: "ОтПоставщика",
    ВозвратОтПоставщика: "ОтПоставщика",
  },
  cashOut: {
    Поставщику: "Поставщику",
    ОплатаПоставщику: "Поставщику",
    Покупателю: "Покупателю",
    ВозвратПокупателю: "Покупателю",
  },
  bankOut: {
    Поставщику: "Поставщику",
    ОплатаПоставщику: "Поставщику",
    Покупателю: "Покупателю",
    ВозвратПокупателю: "Покупателю",
  },
};
/** Виды операций денежных документов, которые создаёт коннектор: копия и правка — только их. */
export const UNF_MONEY_OPS = new Set(Object.values(KIND_OPS).flatMap((m) => Object.values(m)));
const INFLOW = new Set<UnfMoneyKind>(["cashIn", "bankIn"]);

export interface UnfMoneyInput {
  organization?: string | undefined;
  operationKind?: string | undefined;
  amount: number;
  counterpartyRef?: string | undefined;
  contractRef?: string | undefined;
  settlementDocRef?: string | undefined;
  cashRef?: string | undefined;
  cashflowItemRef?: string | undefined;
  purposeText?: string | undefined;
  basis?: string | undefined;
  date?: string | undefined;
  comment?: string | undefined;
}

const guid = (s: string): string => s.trim().replace(/[{}']/g, "").toLowerCase();
const cents = (n: unknown) => Math.round(Number(n ?? 0) * 100);

async function readByRefs(conn: Connection, set: string, refs: string[], select: string[]) {
  const found = await readRefs(conn, set, refs, select);
  return new Map([...found].map(([k, v]) => [k.toLowerCase(), v]));
}

export async function createUnfMoney(
  conn: Connection,
  kind: UnfMoneyKind,
  input: UnfMoneyInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const set = SETS[kind];
  const allowed = KIND_OPS[kind];
  const operation = allowed[(input.operationKind ?? (INFLOW.has(kind) ? "ОтПокупателя" : "")).trim()];
  if (!operation)
    return fail(
      `Вид операции «${input.operationKind ?? ""}» в Рознице этим инструментом не создаётся: доступны ` +
        `${[...new Set(Object.values(allowed))].join(", ")} (расчёты с покупателями и поставщиками). Ничего не записано.`,
    );
  const op = OPS[operation]!;
  // Возврат денег (покупателю, от поставщика) без накладной возврата 1С не проводит («Не удалось провести», живая
  // rtl, ревью 17.12.2026): аванса для возврата у документа нет. Отказ до записи, а не непроведённый документ.
  if ((operation === "Покупателю" || operation === "ОтПоставщика") && !input.settlementDocRef)
    return fail(
      `Возврат денег (${operation === "Покупателю" ? "покупателю" : "от поставщика"}) в Рознице проводится только по ` +
        `накладной возврата: укажите settlementDocRef — ${operation === "Покупателю" ? "приходную накладную возврата от покупателя" : "расходную накладную возврата поставщику"}. ` +
        "Возврат предоплаты без накладной коннектор не создаёт. Ничего не записано.",
    );
  if (!input.counterpartyRef) return fail("Укажите counterpartyRef. Ничего не записано.");
  const org = (await resolveOrgRef(conn, input.organization)).toLowerCase();
  const cp = guid(input.counterpartyRef);
  const party = (
    await readByRefs(conn, "Catalog_Контрагенты", [cp], ["Ref_Key", "DeletionMark", "IsFolder"])
  ).get(cp);
  if (!party || party["DeletionMark"] === true || party["IsFolder"] === true)
    return fail(
      `Контрагент ${input.counterpartyRef} не найден, помечен на удаление или это группа. Ничего не записано.`,
    );

  // Договор: заданный — этого контрагента и вида; иначе единственный подходящий.
  const { value: contracts } = await conn.client.getCollection<ODataEntity>(
    `Catalog_ДоговорыКонтрагентов${buildQuery({
      filter: and(`Owner eq cast(${odataGuid(cp)}, 'Catalog_Контрагенты')`, "DeletionMark eq false"),
      select: ["Ref_Key", "Description", "ВидДоговора", "Организация_Key", "Недействителен"],
    })}`,
  );
  let contract: string;
  if (input.contractRef) {
    const c = contracts.find((r) => String(r["Ref_Key"]).toLowerCase() === guid(input.contractRef!));
    if (!c) return fail(`Договор ${input.contractRef} не найден у этого контрагента. Ничего не записано.`);
    if (c["ВидДоговора"] !== op.contract)
      return fail(
        `Договор «${String(c["Description"])}» — вида ${String(c["ВидДоговора"])}, нужен ${op.contract}. Ничего не записано.`,
      );
    if (![org, EMPTY_REF].includes(String(c["Организация_Key"] ?? EMPTY_REF).toLowerCase()))
      return fail(`Договор «${String(c["Description"])}» — другой организации. Ничего не записано.`);
    contract = String(c["Ref_Key"]);
  } else {
    const fit = contracts.filter(
      (r) =>
        r["ВидДоговора"] === op.contract &&
        r["Недействителен"] !== true &&
        [org, EMPTY_REF].includes(String(r["Организация_Key"]).toLowerCase()),
    );
    if (fit.length !== 1)
      return fail(
        fit.length
          ? `У контрагента несколько договоров вида ${op.contract}: ${fit.map((r) => `«${String(r["Description"])}» (${String(r["Ref_Key"])})`).join(", ")}. Укажите contractRef. Ничего не записано.`
          : `У контрагента нет договора вида ${op.contract}: создайте его write.catalog.create_contract. Ничего не записано.`,
      );
    contract = String(fit[0]!["Ref_Key"]);
  }

  // Документ расчётов: накладная того же контрагента и договора, проведённая.
  const notes: string[] = [];
  let doc: Record<string, unknown> = { ПризнакАванса: true };
  if (input.settlementDocRef) {
    const ref = guid(input.settlementDocRef);
    const d = (
      await readByRefs(conn, op.doc, [ref], ["Ref_Key", "Number", "Контрагент_Key", "Договор_Key", "Posted"])
    ).get(ref);
    if (!d)
      return fail(
        `settlementDocRef ${input.settlementDocRef}: не найден среди ${op.doc}. Ничего не записано.`,
      );
    if (
      String(d["Контрагент_Key"]).toLowerCase() !== cp ||
      String(d["Договор_Key"]).toLowerCase() !== contract.toLowerCase()
    )
      return fail(`Накладная ${String(d["Number"])} — другого контрагента или договора. Ничего не записано.`);
    if (d["Posted"] !== true)
      return fail(`Накладная ${String(d["Number"])} не проведена. Ничего не записано.`);
    doc = { ПризнакАванса: false, Документ: String(d["Ref_Key"]), Документ_Type: `StandardODATA.${op.doc}` };
  } else
    notes.push(
      "Без settlementDocRef (накладной, которую закрывает оплата) 1С запишет платёж авансом по договору.",
    );

  const row = Object.fromEntries(
    Object.entries({
      LineNumber: "1",
      Договор_Key: contract,
      СуммаПлатежа: input.amount,
      СуммаРасчетов: input.amount,
      ...doc,
      СтатьяДДС_Key: input.cashflowItemRef ? guid(input.cashflowItemRef) : undefined,
    }).filter(([, v]) => v !== undefined),
  );
  const payload = Object.fromEntries(
    Object.entries({
      Date: await docDate(conn, input.date),
      ВидОперации: operation,
      Организация_Key: org,
      Контрагент_Key: cp,
      СуммаДокумента: input.amount,
      Касса_Key: kind.startsWith("cash") && input.cashRef ? guid(input.cashRef) : undefined,
      Статья_Key: input.cashflowItemRef ? guid(input.cashflowItemRef) : undefined,
      НазначениеПлатежа: kind.startsWith("bank") ? input.purposeText : undefined,
      Основание: kind.startsWith("cash") ? input.basis : undefined,
      Комментарий: input.comment,
      РасшифровкаПлатежа: [row],
    }).filter(([, v]) => v !== undefined),
  );
  notes.push(
    `${kind.startsWith("cash") ? "Касса" : "Банковский счёт"}${input.cashRef ? "" : " по умолчанию"}, статья ДДС и ` +
      "подразделение — 1С заполняет при записи; документ создаётся непроведённым — провести: write.document.post_document.",
  );
  return createCore(conn, set, payload, confirm, notes);
}

async function recordsOf(
  conn: Connection,
  register: string,
  set: string,
  ref: string,
): Promise<ODataEntity[]> {
  try {
    const s = await conn.client.getEntity<ODataEntity>(
      `${register}(Recorder='${ref}', Recorder_Type='StandardODATA.${set}')?$format=json`,
    );
    return ((s["RecordSet"] as ODataEntity[] | undefined) ?? []).filter((r) => r["Active"] !== false);
  } catch (e) {
    if (e instanceof ODataError && e.kind === "not_found") return [];
    throw e;
  }
}

/**
 * Сверка движений денежного документа Розницы: «Денежные средства» — приход или расход на сумму документа, расчёты —
 * итог со знаком (оплата покупателя и поставщику — минус сумма, возврат им — плюс). После отмены — ни одной записи.
 */
export async function verifyUnfMoneyMovements(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  if (!UNF_MONEY_SETS.has(entitySet) || !(await unfRetail(conn))) return undefined;
  const id = guid(ref);
  const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(${odataGuid(id)})?$format=json`);
  const op = OPS[String(doc["ВидОперации"] ?? "")];
  if (!op)
    return {
      movementsNote: `Вид операции «${String(doc["ВидОперации"])}» коннектор не создаёт — движения не сверялись.`,
    };
  const money = "AccumulationRegister_ДенежныеСредства";
  const partyReg =
    op.party === "customer"
      ? "AccumulationRegister_РасчетыСПокупателями"
      : "AccumulationRegister_РасчетыСПоставщиками";
  const found = {
    [money]: await recordsOf(conn, money, entitySet, id),
    [partyReg]: await recordsOf(conn, partyReg, entitySet, id),
  };
  const mismatches: string[] = [];
  if (!post) {
    for (const [r, rows] of Object.entries(found))
      if (rows.length) mismatches.push(`после отмены проведения в ${r} осталось записей: ${rows.length}`);
  } else {
    const inflow = entitySet === SETS.cashIn || entitySet === SETS.bankIn;
    const amount = cents(doc["СуммаДокумента"]);
    const net = (rows: ODataEntity[]) =>
      rows.reduce((a, r) => a + (r["RecordType"] === "Receipt" ? 1 : -1) * cents(r["Сумма"]), 0);
    const m = net(found[money]!);
    if (m !== (inflow ? amount : -amount))
      mismatches.push(`${money}: итог ${m / 100}, ожидалось ${(inflow ? amount : -amount) / 100}`);
    // Оплата от покупателя и поставщику гасит (или авансирует) — итог минус; возврат им — плюс.
    const wantParty = op.party === "customer" ? (inflow ? -amount : amount) : inflow ? amount : -amount;
    const p = net(found[partyReg]!);
    if (p !== wantParty) mismatches.push(`${partyReg}: итог ${p / 100}, ожидалось ${wantParty / 100}`);
  }
  const matched = !mismatches.length;
  return {
    movementsVerified: matched,
    movements: {
      register: Object.keys(found).join(", "),
      found: Object.values(found).reduce((a, r) => a + r.length, 0),
      ...(matched ? {} : { mismatches }),
    },
    ...(matched
      ? {}
      : {
          verified: false,
          note: post
            ? "Документ проведён, но движения денег или расчётов не совпали с документом. Проверьте его в 1С; отменить проведение — write.document.post_document с post=false."
            : "Проведение отменено, но движения документа остались. Проверьте его в 1С.",
        }),
  };
}
