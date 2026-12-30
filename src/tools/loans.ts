import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { accountsByCode, readByRefs } from "../odata/accounting.js";
import { reportGap } from "../odata/gaps.js";
import { requireEntity } from "../odata/publication.js";
import { fetchAll } from "../odata/pagination.js";
import { and, cmp, odataGuid, refGuid } from "../odata/query.js";
import { contractCurrency } from "../odata/settlement-accounts.js";
import { createCore, resolveCatalogItem, resolveOrgRef } from "./write-core.js";
import { partnerOf, previewDay } from "./trade-counterparty.js";

/**
 * Кредиты, займы и депозиты УТ 11, КА 2 и ERP 2. Договор — отдельный справочник, расчёты — отдельный регистр по видам
 * сумм: основной долг, проценты, комиссия. Поля — как у договоров и платежей, заведённых в самой 1С (рабочая УТ 11.5),
 * проведение и движения проверены на ней же 30.12.2026. В Бухгалтерии договор кредита — обычный, вида «Прочее».
 */
export const LOAN_CONTRACTS = "Catalog_ДоговорыКредитовИДепозитов";
export const LOAN_REGISTER = "AccumulationRegister_РасчетыПоФинансовымИнструментам";
export const LOAN_ROWS = "РасчетыПоФинансовымИнструментам";

/** Вид договора в create_contract → характер и тип договора: как ставит форма 1С (КА 2.6, 30.12.2026). */
export const LOAN_KINDS = {
  КредитВБанке: { nature: "КредитИлиЗайм", type: "КредитВБанке" },
  ЗаемПолученный: { nature: "КредитИлиЗайм", type: "ВнешнийЗайм" },
  ЗаемВыданный: { nature: "ЗаймВыданный", type: "ВнешнийЗайм" },
  Депозит: { nature: "Депозит", type: "ДепозитВБанке" },
} as const;
export type LoanKind = keyof typeof LOAN_KINDS;
export type LoanNature = (typeof LOAN_KINDS)[LoanKind]["nature"];
export const isLoanKind = (kind: string): kind is LoanKind => Object.hasOwn(LOAN_KINDS, kind);

/** Без настройки 1С прячет справочник и в «Составе OData» (КА 2.6, 30.12.2026) — подсказка в отказе. */
const LOAN_LABEL =
  "Справочник «Договоры кредитов и депозитов» (сначала включите его в 1С: НСИ и администрирование → Казначейство и взаиморасчеты)";

const NATURE_LABEL: Record<LoanNature, string> = {
  КредитИлиЗайм: "полученный кредит или заём",
  ЗаймВыданный: "выданный заём",
  Депозит: "депозит",
};

/** Что платится: за вид суммы отвечает человек — от него зависит остаток основного долга. */
export const LOAN_PARTS = { principal: "ОсновнойДолг", interest: "Проценты", fee: "Комиссия" } as const;
export type LoanPart = keyof typeof LOAN_PARTS;
export const LOAN_PART_NAMES = Object.keys(LOAN_PARTS) as [LoanPart, ...LoanPart[]];

/** Больше договоров кредита с одним контрагентом не бывает. */
const LOAN_PAGE = 100;

const refuse = (text: string): never => {
  throw new InputError(`${text} Ничего не записано.`);
};
const filled = (v: unknown): boolean => !!v && !/^0{8}-/.test(String(v));
const same = (a: unknown, b: unknown): boolean => refGuid(String(a)) === refGuid(String(b));

export interface LoanContract {
  ref: string;
  counterparty: string;
  partner: string;
}

/** Договоры кредитов: найдены, не помечены, своей организации, нужного характера, в рублях. */
export async function readLoanContracts(
  conn: Connection,
  refs: readonly string[],
  o: { org: string; rub: string | undefined; nature: LoanNature; where?: (i: number) => string },
): Promise<LoanContract[]> {
  await requireEntity(conn, [LOAN_CONTRACTS], LOAN_LABEL);
  const keys = refs.map((r) => refGuid(r).toLowerCase());
  const found = await readByRefs(
    conn,
    LOAN_CONTRACTS,
    [...new Set(keys)],
    [
      "Ref_Key",
      "DeletionMark",
      "Организация_Key",
      "Контрагент_Key",
      "Партнер_Key",
      "ВалютаВзаиморасчетов_Key",
      "ХарактерДоговора",
      "Статус",
    ],
  );
  const cards = new Map([...found].map(([k, v]) => [k.toLowerCase(), v]));
  return keys.map((key, i) => {
    const at = o.where ? `${o.where(i)}: ` : "";
    const c: ODataEntity =
      cards.get(key) ??
      refuse(
        `${at}договор кредита, займа или депозита ${key} не найден. Обычный договор контрагента здесь не подходит: ` +
          "заведите договор через write.catalog.create_contract с видом КредитВБанке, ЗаемПолученный, ЗаемВыданный или Депозит.",
      );
    if (c["DeletionMark"] === true) refuse(`${at}договор помечен на удаление.`);
    if (!same(c["Организация_Key"], o.org)) refuse(`${at}договор другой организации.`);
    if (c["ХарактерДоговора"] !== o.nature)
      refuse(
        `${at}нужен договор «${NATURE_LABEL[o.nature]}», а этот — «${NATURE_LABEL[c["ХарактерДоговора"] as LoanNature] ?? String(c["ХарактерДоговора"])}».`,
      );
    if (c["Статус"] !== "Действует")
      refuse(`${at}договор не действует (статус «${String(c["Статус"])}»): согласуйте его в 1С.`);
    if (o.rub && filled(c["ВалютаВзаиморасчетов_Key"]) && !same(c["ВалютаВзаиморасчетов_Key"], o.rub))
      refuse(`${at}договор в валюте — курс коннектор не подбирает; оформите операцию в 1С.`);
    return {
      ref: key,
      counterparty: String(c["Контрагент_Key"]).toLowerCase(),
      partner: String(c["Партнер_Key"]),
    };
  });
}

export interface LoanContractInput {
  organization?: string | undefined;
  counterpartyRef: string;
  kind: LoanKind;
  number?: string | undefined;
  date?: string | undefined;
  name?: string | undefined;
  currency?: string | undefined;
  loanTerm?: "short" | "long" | undefined;
  ignored: string[];
}

export async function createLoanContract(
  conn: Connection,
  input: LoanContractInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const set = await requireEntity(conn, [LOAN_CONTRACTS], LOAN_LABEL);
  if (!input.loanTerm)
    refuse(
      `Договор «${input.kind}»: укажите loanTerm — short (до года) или long (больше года): от срока зависит счёт учёта.`,
    );
  const counterparty = refGuid(input.counterpartyRef);
  const partner = await partnerOf(conn, counterparty);
  if (!partner)
    refuse(`Контрагент ${input.counterpartyRef} не найден или без партнёра: договор ссылается на обоих.`);
  const { nature, type } = LOAN_KINDS[input.kind];
  const num = input.number ?? "б/н";
  const payload = {
    Description: input.name ?? `Договор ${num}`,
    НаименованиеДляПечати: input.name ?? `Договор ${num}`,
    Номер: num,
    Дата: input.date ? `${input.date}T00:00:00` : await previewDay(conn),
    Организация_Key: await resolveOrgRef(conn, input.organization),
    Партнер_Key: partner,
    Контрагент_Key: counterparty,
    ВалютаВзаиморасчетов_Key: (
      await resolveCatalogItem(conn, ["Catalog_Валюты"], "Справочник «Валюты»", input.currency ?? "643")
    ).ref,
    ХарактерДоговора: nature,
    ТипДоговора: type,
    ТипСрочности: input.loanTerm === "long" ? "Долгосрочный" : "Краткосрочный",
    ТипКомиссии: "Нет",
    ФормаОплаты: "Безналичная",
    Статус: "Действует",
    Согласован: true,
  };
  return createCore(
    conn,
    set,
    payload,
    confirm,
    [
      "Ставку, сумму, график платежей, банковские счета и статьи процентов коннектор не заполняет: внесите их в карточку " +
        "договора в 1С.",
      ...(input.ignored.length
        ? [`Не записано — в договоре кредита таких полей нет: ${input.ignored.join(", ")}.`]
        : []),
    ],
    () => undefined,
  );
}

/**
 * Договоры кредитов, займов и депозитов контрагента — для list_contracts. Справочника нет (Бухгалтерия) — пусто; не
 * прочитался (нет прав, сбой) — пусто с пометкой: обычные договоры из-за него не пропадают.
 */
export async function loanContractsOf(
  conn: Connection,
  counterparty: string,
  o: { orgKey?: string | undefined; includeDeleted: boolean },
): Promise<Array<Record<string, unknown>>> {
  if (!(await conn.available()).has(LOAN_CONTRACTS)) return [];
  const read = fetchAll(
    conn.client,
    LOAN_CONTRACTS,
    {
      filter: and(
        cmp("Контрагент_Key", "eq", odataGuid(counterparty)),
        o.orgKey ? cmp("Организация_Key", "eq", odataGuid(o.orgKey)) : undefined,
        o.includeDeleted ? undefined : cmp("DeletionMark", "eq", "false"),
      ),
      select: [
        "Ref_Key",
        "Description",
        "Номер",
        "Дата",
        "ХарактерДоговора",
        "Статус",
        "Организация_Key",
        "DeletionMark",
      ],
      orderby: "Дата desc",
    },
    LOAN_PAGE,
    LOAN_PAGE,
  );
  const { rows } = await read.catch((e: unknown) => {
    reportGap("договоры кредитов, займов и депозитов не прочитаны", e);
    return { rows: [] as ODataEntity[] };
  });
  return rows.map((r) => ({
    ref: String(r["Ref_Key"]),
    name: String(r["Description"] ?? ""),
    number: String(r["Номер"] ?? ""),
    date: String(r["Дата"] ?? "").slice(0, 10),
    kind: String(r["ХарактерДоговора"] ?? ""),
    status: String(r["Статус"] ?? ""),
    organizationRef: String(r["Организация_Key"] ?? ""),
    ...(r["DeletionMark"] === true ? { deletionMark: true } : {}),
  }));
}

/**
 * Бухгалтерия 3.0: виды операций банка по кредитам и займам. Расчёты — в строке расшифровки, со своим счётом (67.01, 67.02,
 * 67.03, 58.03…): 1С через OData его не подбирает, поэтому счёт — от человека. received — кредит или заём получен нами:
 * его счета — 66 и 67. Поля — как в проведённых документах рабочей базы; проводки сверены на БП 3.0 30.12.2026.
 */
const BP_LOANS: Record<"bankIn" | "bankOut", Record<string, { received: boolean; parts: boolean }>> = {
  bankIn: {
    ПолучениеКредита: { received: true, parts: false },
    ПолучениеЗайма: { received: true, parts: false },
    ВозвратЗаймаКонтрагентом: { received: false, parts: false },
  },
  bankOut: {
    ВозвратКредита: { received: true, parts: true },
    ВозвратЗайма: { received: true, parts: true },
    ВыдачаЗаймаКонтрагенту: { received: false, parts: false },
  },
};
const BP_PARTS = { principal: "ПогашениеДолга", interest: "УплатаПроцентов" } as const;
const BP_CONTRACTS = "Catalog_ДоговорыКонтрагентов";

/**
 * loanPart в Бухгалтерии — только у банковских операций по кредитам и займам. Проверка одна на все денежные документы:
 * касса и подотчётные лица до bpLoanFields не доходят, и вид суммы пропал бы молча.
 */
export function refuseStrayLoanPart(
  doc: "bankIn" | "bankOut" | "cashIn" | "cashOut",
  operationKind: string,
  loanPart: unknown,
): void {
  if (loanPart === undefined) return;
  if (doc === "bankIn" || doc === "bankOut") {
    if (Object.hasOwn(BP_LOANS[doc], operationKind)) return;
  }
  const kinds = Object.entries(BP_LOANS.bankOut)
    .filter(([, v]) => v.parts)
    .map(([k]) => k);
  refuse(
    `loanPart в Бухгалтерии — только у ${kinds.join(" и ")} в write.money.create_bank_writeoff, а не у «${operationKind}»` +
      `${doc === "cashIn" || doc === "cashOut" ? " в кассе" : ""}.`,
  );
}

export interface BpLoanInput {
  /** Организация документа: договор обязан быть её. */
  orgKey: () => Promise<string>;
  amount: number;
  counterpartyRef?: string | undefined;
  contractRef?: string | undefined;
  corrAccount?: string | undefined;
  cashflowItemRef?: string | undefined;
  loanPart?: LoanPart | undefined;
  /** Параметры, которые у кредита не применяются: названы — отказ. */
  foreign: Record<string, unknown>;
}

/** Поля шапки и строка расшифровки кредита или займа; undefined — другая операция. */
export async function bpLoanFields(
  conn: Connection,
  kind: "bankIn" | "bankOut",
  operationKind: string,
  a: BpLoanInput,
): Promise<{ fields: Record<string, unknown>; notes: string[] } | undefined> {
  const spec = Object.hasOwn(BP_LOANS[kind], operationKind) ? BP_LOANS[kind][operationKind] : undefined;
  if (!spec) return undefined;
  const extra = Object.keys(a.foreign).filter((k) => a.foreign[k] !== undefined);
  if (extra.length) refuse(`«${operationKind}»: ${extra.join(", ")} не применяются.`);
  if (!a.counterpartyRef || !a.contractRef)
    refuse(
      `«${operationKind}»: укажите counterpartyRef и contractRef — банк или заёмщика и договор кредита (займа).`,
    );
  const code = a.corrAccount?.trim();
  if (!code)
    refuse(
      `«${operationKind}»: укажите corrAccount — счёт расчётов: ${spec.received ? "66.01 или 67.01 — долг по кредиту, 66.02 или 67.02 — проценты, 66.03 или 67.03 — заём" : "58.03 — выданный заём"}. Коннектор его не угадывает.`,
    );
  if (spec.received && !/^6[67]\./.test(code!))
    refuse(
      `«${operationKind}»: расчёты по полученным кредитам и займам — на субсчетах 66 и 67, а не ${code}.`,
    );
  if (spec.parts && a.loanPart !== "principal" && a.loanPart !== "interest")
    refuse(
      `«${operationKind}»: укажите loanPart — principal (погашение долга) или interest (уплата процентов). Долг и проценты — двумя документами.`,
    );
  if (!spec.parts && a.loanPart && a.loanPart !== "principal")
    refuse(`«${operationKind}» — всегда основной долг: loanPart не задавайте.`);
  const account = (await accountsByCode(conn, [code!])).get(code!);
  if (!account) refuse(`Счёт «${code}» не найден в плане счетов.`);
  const counterparty = refGuid(a.counterpartyRef!);
  const contract = refGuid(a.contractRef!);
  const card = (
    await readByRefs(
      conn,
      BP_CONTRACTS,
      [contract],
      [
        "Ref_Key",
        "Owner_Key",
        "DeletionMark",
        "Организация_Key",
        "ВалютаВзаиморасчетов_Key",
        "РасчетыВУсловныхЕдиницах",
      ],
    )
  ).get(contract.toLowerCase());
  if (!card || card["DeletionMark"] === true)
    refuse("Договор contractRef не найден или помечен на удаление.");
  if (!same(card!["Owner_Key"], counterparty)) refuse("Договор contractRef принадлежит другому контрагенту.");
  if (!same(card!["Организация_Key"], await a.orgKey())) refuse("Договор contractRef — другой организации.");
  const currency = await contractCurrency(conn, card!);
  if (currency.kind !== "РасчетыВВалютеРегламентированногоУчета")
    refuse("Договор в валюте или у.е. — курс коннектор не подбирает; оформите операцию в 1С.");
  return {
    fields: {
      Контрагент: counterparty,
      Контрагент_Type: "StandardODATA.Catalog_Контрагенты",
      ДоговорКонтрагента_Key: contract,
      СтатьяДвиженияДенежныхСредств_Key: a.cashflowItemRef,
      РасшифровкаПлатежа: [
        {
          LineNumber: 1,
          ДоговорКонтрагента_Key: contract,
          СпособПогашенияЗадолженности: "Автоматически",
          СуммаПлатежа: a.amount,
          КурсВзаиморасчетов: 1,
          КратностьВзаиморасчетов: 1,
          СуммаВзаиморасчетов: a.amount,
          СчетУчетаРасчетовСКонтрагентом_Key: account,
          ...(a.cashflowItemRef ? { СтатьяДвиженияДенежныхСредств_Key: a.cashflowItemRef } : {}),
          ...(spec.parts
            ? { ВидПлатежаПоКредитамЗаймам: BP_PARTS[a.loanPart as keyof typeof BP_PARTS] }
            : {}),
        },
      ],
    },
    notes: [
      ...(currency.unread
        ? ["Валюта договора не прочитана: сумма записана как рублёвая, проверьте договор до проведения."]
        : []),
      `Счёт расчётов ${code} — из corrAccount: коннектор не сверяет его со сроком и видом договора.`,
      ...(a.loanPart === "interest"
        ? ["Начисление процентов этот документ не делает: в 1С это отдельная операция."]
        : []),
    ],
  };
}
