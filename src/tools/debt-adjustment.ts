import { tracked, withUnusedNote } from "../mcp/unused-args.js";
import { traits } from "./traits.js";
import { createHash } from "node:crypto";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { resolveDefaultAccounts } from "../odata/accounting.js";
import { tradeAccounting, unfRetail } from "../odata/configuration.js";
import { accountWithSubconto } from "../odata/corr-account.js";
import { requireEntity } from "../odata/publication.js";
import { buildQuery, odataGuid } from "../odata/query.js";
import { settlementAccountsFor } from "../odata/settlement-accounts.js";
import { createResultSchema } from "../schemas/output.js";
import { databaseField, guard, organizationField } from "./_shared.js";
import { confirmField, createCore, docDate, resolveDefaultCurrency, resolveOrgRef } from "./write-core.js";

/**
 * Корректировка долга — взаимозачёт, перенос долга или аванса, зачёт аванса, списание — одним инструментом для трёх
 * конфигураций. Документы: Бухгалтерия — «Корректировка долга» (Document_КорректировкаДолга), Управление торговлей —
 * «Взаимозачёт задолженности» (Document_ВзаимозачетЗадолженности), Розница и УНФ — «Корректировка долга»
 * (Document_Взаимозачет). Каждая ячейка таблицы «операция × конфигурация» проверена проведением на живой базе
 * 17.12.2026 (ip, utm, rtl); то, что провести не удалось или нельзя проверить, — отказ с причиной.
 *
 * Бухгалтерия (ip): таблица «Дебиторская задолженность» — дебетовые остатки (долг покупателя 62.01, аванс поставщику
 * 60.02), «Кредиторская» — кредитовые (долг поставщику 60.01, аванс покупателя 62.02). Перенос: исходную сторону 1С
 * берёт от владельца договора строки, новую — от КонтрагентКредитор и КорДоговорКонтрагента (поэтому договоры
 * проверяются заранее: чужой договор дал бы проводку на другого контрагента). Документы расчётов 1С подбирает сама.
 * Управление торговлей (utm): строки — объекты расчётов; таблица «Дебиторская» — исходная задолженность, «Кредиторская»
 * — новая или встречная (как в 577 проведённых документах копии). Розница (rtl): у строки обязателен документ
 * расчётов; во взаимозачёте «Контрагент» — поставщик, «Контрагент-источник» — покупатель (так пишет форма).
 */

const BP_SET = "Document_КорректировкаДолга";
const UT_SET = "Document_ВзаимозачетЗадолженности";
const UNF_SET = "Document_Взаимозачет";
export const DEBT_ADJUSTMENT_SETS: ReadonlySet<string> = new Set([BP_SET, UT_SET, UNF_SET]);

const OPERATIONS = ["offset", "advance_offset", "transfer", "writeoff", "other"] as const;
type Operation = (typeof OPERATIONS)[number];
const BALANCES = ["customer_debt", "customer_advance", "supplier_debt", "supplier_advance"] as const;
type Balance = (typeof BALANCES)[number];

const lineSchema = z.object({
  contractRef: z.string().trim().min(1).optional().describe("Ref_Key договора контрагента"),
  documentRef: z
    .string()
    .trim()
    .min(1)
    .optional()
    .describe(
      "Документ расчётов: Розница — обязательно (накладная или платёж), Управление торговлей — документ или заказ " +
        "вместо договора; Бухгалтерия — не задаётся (1С подбирает документы сама)",
    ),
  amount: z.number().positive().describe("Сумма строки, руб."),
  toContractRef: z
    .string()
    .trim()
    .min(1)
    .optional()
    .describe("Перенос: договор получателя (Бухгалтерия, Управление торговлей)"),
  toDocumentRef: z
    .string()
    .trim()
    .min(1)
    .optional()
    .describe("Перенос, Управление торговлей: документ или заказ получателя вместо договора"),
});
type Line = z.infer<typeof lineSchema>;

const sideSchema = z.object({
  counterpartyRef: z.string().trim().min(1).describe("Ref_Key контрагента"),
  lines: z.array(lineSchema).min(1).max(50).describe("Строки задолженности"),
  corrAccount: z
    .string()
    .trim()
    .min(1)
    .optional()
    .describe("Бухгалтерия, writeoff и other: корреспондирующий счёт (91.02, 91.01, 76.09…)"),
  otherItemRef: z
    .string()
    .trim()
    .min(1)
    .optional()
    .describe("Бухгалтерия: статья прочих доходов и расходов — субконто счёта 91"),
  corrCounterpartyRef: z
    .string()
    .trim()
    .min(1)
    .optional()
    .describe("Бухгалтерия: контрагент — субконто счёта"),
  corrContractRef: z.string().trim().min(1).optional().describe("Бухгалтерия: договор — субконто счёта"),
});
type Side = z.infer<typeof sideSchema>;

export interface DebtAdjustmentInput {
  organization?: string | undefined;
  operation: Operation;
  balance?: Balance | undefined;
  debtor?: Side | undefined;
  creditor?: Side | undefined;
  from?: Side | undefined;
  to?: { counterpartyRef: string } | undefined;
  advance?: Side | undefined;
  debt?: Side | undefined;
  date?: string | undefined;
  comment?: string | undefined;
}

const guid = (s: string): string => s.trim().replace(/[{}']/g, "").toLowerCase();
const same = (a: unknown, b: unknown): boolean => guid(String(a ?? "")) === guid(String(b ?? ""));
const cents = (n: number): number => Math.round(n * 100);
const total = (lines: readonly Line[]): number => cents(lines.reduce((s, l) => s + l.amount, 0)) / 100;
const refuse = (message: string): never => {
  throw new InputError(`${message} Ничего не записано.`);
};

/**
 * Рубль — один раз за вызов инструмента (читали его до семи раз: стороны, шапка, заметка, договоры — ревью 1.5.0).
 * Сбрасывается в начале createDebtAdjustment.
 */
const rubles = new WeakMap<Connection, Promise<string | undefined>>();
const rubOf = (conn: Connection): Promise<string | undefined> => {
  if (!rubles.has(conn)) rubles.set(conn, resolveDefaultCurrency(conn));
  return rubles.get(conn)!;
};

type Config = "accounting" | "trade" | "unf";
async function configOf(conn: Connection): Promise<Config> {
  if (await unfRetail(conn)) return "unf";
  if (await tradeAccounting(conn)) return "trade";
  return "accounting";
}

/** Какие стороны нужны операции: лишние и недостающие — отказ до чтения базы. */
const SIDES: Record<Operation, ReadonlyArray<keyof DebtAdjustmentInput>> = {
  offset: ["debtor", "creditor"],
  advance_offset: ["advance", "debt"],
  transfer: ["from", "to"],
  writeoff: ["from"],
  other: [],
};
const ALL_SIDES = ["debtor", "creditor", "from", "to", "advance", "debt"] as const;

function checkShape(a: DebtAdjustmentInput): void {
  const need = SIDES[a.operation];
  if (a.operation === "other") {
    if (!a.debtor && !a.creditor) refuse("operation=other: укажите debtor и/или creditor.");
    const extra = ALL_SIDES.filter((k) => k !== "debtor" && k !== "creditor" && a[k] !== undefined);
    if (extra.length) refuse(`operation=other задаётся debtor и creditor; уберите ${extra.join(", ")}.`);
  } else {
    const missing = need.filter((k) => a[k] === undefined);
    if (missing.length) refuse(`operation=${a.operation}: укажите ${missing.join(", ")}.`);
    const extra = ALL_SIDES.filter((k) => !need.includes(k) && a[k] !== undefined);
    if (extra.length)
      refuse(`operation=${a.operation} задаётся ${need.join(" и ")}; уберите ${extra.join(", ")}.`);
  }
  const needsBalance = a.operation === "transfer" || a.operation === "writeoff";
  if (needsBalance && !a.balance)
    refuse(
      `operation=${a.operation}: укажите balance — что переносится или списывается: customer_debt (долг покупателя), ` +
        "customer_advance (аванс покупателя), supplier_debt (наш долг поставщику), supplier_advance (аванс поставщику).",
    );
  if (
    a.operation === "advance_offset" &&
    a.balance !== "customer_advance" &&
    a.balance !== "supplier_advance"
  )
    refuse(
      "advance_offset: укажите balance — customer_advance (аванс покупателя) или supplier_advance (аванс поставщику).",
    );
  if (!needsBalance && a.operation !== "advance_offset" && a.balance)
    refuse(`balance — только для transfer, writeoff и advance_offset; у ${a.operation} его нет.`);
  if (a.operation === "offset" || a.operation === "advance_offset") {
    const [x, y] = a.operation === "offset" ? [a.debtor!, a.creditor!] : [a.advance!, a.debt!];
    if (cents(total(x.lines)) !== cents(total(y.lines)))
      refuse(
        `Суммы сторон должны совпадать: ${total(x.lines)} и ${total(y.lines)} — зачесть можно только равные суммы.`,
      );
  }
  if (a.operation === "advance_offset" && !same(a.advance!.counterpartyRef, a.debt!.counterpartyRef))
    refuse("Зачёт аванса — по одному контрагенту: advance и debt с одним counterpartyRef.");
  const sides = ALL_SIDES.flatMap((k) => (k === "to" ? [] : a[k] ? [[k, a[k] as Side] as const] : []));
  for (const [k, s] of sides) {
    const to = s.lines.filter((l) => l.toContractRef || l.toDocumentRef);
    if (to.length && !(a.operation === "transfer" && k === "from"))
      refuse(`toContractRef и toDocumentRef — только в строках from у transfer; уберите их из ${k}.`);
    if (a.operation !== "writeoff" && a.operation !== "other" && (s.corrAccount || s.otherItemRef))
      refuse(
        `corrAccount и otherItemRef — для writeoff и other; у ${a.operation} счёт 1С берёт из договора.`,
      );
  }
}

/** Строка ответа, по которой видно, какие строки куда попали. */
const lineText = (side: string, i: number): string => `${side}.lines[${i + 1}]`;

// ───────────────────────────── Бухгалтерия ─────────────────────────────

interface BpContract {
  ref: string;
  owner: string;
  org: string;
  kind: string;
}

async function bpContract(
  conn: Connection,
  ref: string,
  label: string,
  rub: string | undefined,
): Promise<BpContract> {
  let c: ODataEntity;
  try {
    c = await conn.client.getEntity<ODataEntity>(
      `Catalog_ДоговорыКонтрагентов(${odataGuid(guid(ref))})${buildQuery({
        select: [
          "Ref_Key",
          "Owner_Key",
          "Организация_Key",
          "ВидДоговора",
          "DeletionMark",
          "РасчетыВУсловныхЕдиницах",
          "ВалютаВзаиморасчетов_Key",
        ],
      })}`,
    );
  } catch {
    return refuse(`${label}: договор ${ref} не найден.`);
  }
  if (c["DeletionMark"] === true) refuse(`${label}: договор помечен на удаление.`);
  if (c["РасчетыВУсловныхЕдиницах"] === true)
    refuse(
      `${label}: договор в условных единицах — курс коннектор не подбирает; оформите корректировку в 1С.`,
    );
  // Валютный договор: сумма взаиморасчётов и курс не равны рублёвой сумме — коннектор их не подбирает (ревью 1.5.0).
  const cur = String(c["ВалютаВзаиморасчетов_Key"] ?? "");
  if (rub && cur && !/^0{8}-/.test(cur) && !same(cur, rub))
    refuse(`${label}: договор в валюте — курс коннектор не подбирает; оформите корректировку в 1С.`);
  return {
    ref: String(c["Ref_Key"]),
    owner: String(c["Owner_Key"] ?? ""),
    org: String(c["Организация_Key"] ?? ""),
    kind: String(c["ВидДоговора"] ?? ""),
  };
}

/** Счёт строки: дебетовый остаток покупателя — расчёты, поставщика — аванс; кредитовый — наоборот. */
async function bpAccount(
  conn: Connection,
  org: string,
  c: BpContract,
  debitBalance: boolean,
): Promise<string> {
  const customer = c.kind === "СПокупателем";
  const advance = debitBalance ? !customer : customer;
  const found = await settlementAccountsFor(conn, {
    orgKey: org,
    contractRef: c.ref,
    side: customer ? "customer" : "supplier",
  });
  const fromSettings = advance ? found.choice?.advance : found.choice?.settle;
  if (fromSettings) return fromSettings;
  const group = customer
    ? advance
      ? "receivableAdvance"
      : "receivable"
    : advance
      ? "payableAdvance"
      : "payable";
  const def = (await resolveDefaultAccounts(conn, [group])).get(group);
  if (!def) refuse(`В плане счетов нет счёта ${group} для договора ${c.ref}.`);
  return def!;
}

/** Вид остатка по виду договора и стороне таблицы. */
function bpBalanceOf(c: BpContract, debitBalance: boolean): Balance {
  const customer = c.kind === "СПокупателем";
  if (customer) return debitBalance ? "customer_debt" : "customer_advance";
  return debitBalance ? "supplier_advance" : "supplier_debt";
}
const DEBIT_BALANCE: Record<Balance, boolean> = {
  customer_debt: true,
  supplier_advance: true,
  supplier_debt: false,
  customer_advance: false,
};
const BP_KIND: Record<Balance, string> = {
  customer_debt: "ЗадолженностьПокупателя",
  customer_advance: "АвансыПокупателя",
  supplier_debt: "ЗадолженностьПоставщику",
  supplier_advance: "АвансыПоставщику",
};
const CONTRACT_OF: Record<Balance, string> = {
  customer_debt: "СПокупателем",
  customer_advance: "СПокупателем",
  supplier_debt: "СПоставщиком",
  supplier_advance: "СПоставщиком",
};

async function bpRows(
  conn: Connection,
  org: string,
  side: Side,
  name: string,
  debitBalance: boolean,
  opts: { balance?: Balance | undefined; to?: string | undefined } = {},
): Promise<{ rows: Record<string, unknown>[]; balances: Set<Balance> }> {
  const rub = await rubOf(conn);
  const rows: Record<string, unknown>[] = [];
  const balances = new Set<Balance>();
  for (const [i, l] of side.lines.entries()) {
    const where = lineText(name, i);
    if (l.documentRef)
      refuse(
        `${where}: в Бухгалтерии документ расчётов не задаётся — 1С подбирает документы по договору сама.`,
      );
    if (!l.contractRef) refuse(`${where}: укажите contractRef — договор контрагента.`);
    const c = await bpContract(conn, l.contractRef!, where, rub);
    if (!same(c.owner, side.counterpartyRef)) refuse(`${where}: договор принадлежит другому контрагенту.`);
    if (!same(c.org, org)) refuse(`${where}: договор другой организации.`);
    if (c.kind !== "СПокупателем" && c.kind !== "СПоставщиком")
      refuse(`${where}: договор вида «${c.kind}» — нужен договор с покупателем или с поставщиком.`);
    if (opts.balance && c.kind !== CONTRACT_OF[opts.balance])
      refuse(`${where}: для ${opts.balance} нужен договор ${CONTRACT_OF[opts.balance]}, а этот — ${c.kind}.`);
    balances.add(bpBalanceOf(c, debitBalance));
    const row: Record<string, unknown> = {
      LineNumber: String(i + 1),
      ДоговорКонтрагента_Key: c.ref,
      КурсВзаиморасчетов: 1,
      КратностьВзаиморасчетов: "1",
      Сумма: l.amount,
      СуммаВзаиморасчетов: l.amount,
      СчетУчетаРасчетов_Key: await bpAccount(conn, org, c, debitBalance),
    };
    if (opts.to) {
      if (l.toDocumentRef) refuse(`${where}: в Бухгалтерии получатель задаётся договором (toContractRef).`);
      if (!l.toContractRef) refuse(`${where}: укажите toContractRef — договор получателя долга.`);
      const t = await bpContract(conn, l.toContractRef!, `${where}.toContractRef`, rub);
      if (!same(t.owner, opts.to)) refuse(`${where}: договор получателя принадлежит не контрагенту to.`);
      if (!same(t.org, org)) refuse(`${where}: договор получателя другой организации.`);
      if (t.kind !== c.kind)
        refuse(`${where}: договор получателя другого вида (${t.kind}, а исходный — ${c.kind}).`);
      row["КорДоговорКонтрагента_Key"] = t.ref;
      row["КорСчетУчетаРасчетов_Key"] = await bpAccount(conn, org, t, debitBalance);
    }
    rows.push(row);
  }
  return { rows, balances };
}

/** Общий разбор субконто называет параметры денежных документов — у этого инструмента они с префиксом corr. */
const corrNames = (text: string): string =>
  text.replace("(counterpartyRef)", "(corrCounterpartyRef)").replace("(contractRef)", "(corrContractRef)");

async function bpCorr(
  conn: Connection,
  side: Side,
  name: string,
  dc: "Дт" | "Кт",
  fallback?: string,
): Promise<{ fields: Record<string, unknown>; notes: string[] }> {
  const account = side.corrAccount ?? fallback;
  if (!account)
    return refuse(`${name}.corrAccount: укажите корреспондирующий счёт (код, напр. 76.09 или 91.02).`);
  const r = await accountWithSubconto(conn, account, dc, {
    otherItemRef: side.otherItemRef,
    counterpartyRef: side.corrCounterpartyRef,
    contractRef: side.corrContractRef,
  }).catch((e: unknown) => {
    if (e instanceof InputError) throw new InputError(corrNames(e.message));
    throw e;
  });
  return { fields: { [`Счет${dc}_Key`]: r.ref, ...r.fields }, notes: r.notes.map(corrNames) };
}

async function bpPayload(
  conn: Connection,
  a: DebtAdjustmentInput,
  org: string,
): Promise<{ payload: Record<string, unknown>; notes: string[] }> {
  const notes: string[] = [];
  const header: Record<string, unknown> = {};
  let deb: Record<string, unknown>[] = [];
  let kr: Record<string, unknown>[] = [];
  let debtor: string;
  let creditor: string;
  let kind: Balance;
  let operation: string;
  if (a.operation === "offset") {
    operation = "ЗачетЗадолженности";
    debtor = a.debtor!.counterpartyRef;
    creditor = a.creditor!.counterpartyRef;
    const d = await bpRows(conn, org, a.debtor!, "debtor", true);
    const c = await bpRows(conn, org, a.creditor!, "creditor", false);
    deb = d.rows;
    kr = c.rows;
    kind = d.balances.has("customer_debt") ? "customer_debt" : [...d.balances][0]!;
  } else if (a.operation === "advance_offset") {
    operation = "ЗачетАвансов";
    debtor = creditor = a.debt!.counterpartyRef;
    // Аванс покупателя — кредитовый остаток (62.02) против долга (62.01); аванс поставщику — дебетовый (60.02) против
    // нашего долга (60.01).
    const customer = a.balance === "customer_advance";
    const adv = await bpRows(conn, org, a.advance!, "advance", !customer, {
      balance: customer ? "customer_advance" : "supplier_advance",
    });
    const debt = await bpRows(conn, org, a.debt!, "debt", customer, {
      balance: customer ? "customer_debt" : "supplier_debt",
    });
    deb = customer ? debt.rows : adv.rows;
    kr = customer ? adv.rows : debt.rows;
    kind = customer ? "customer_advance" : "supplier_advance";
  } else if (a.operation === "transfer") {
    operation = "ПереносЗадолженности";
    kind = a.balance!;
    debtor = a.from!.counterpartyRef;
    creditor = a.to!.counterpartyRef;
    const debit = DEBIT_BALANCE[kind];
    const r = await bpRows(conn, org, a.from!, "from", debit, { balance: kind, to: creditor });
    if (debit) deb = r.rows;
    else kr = r.rows;
  } else if (a.operation === "writeoff") {
    operation = "СписаниеЗадолженности";
    kind = a.balance!;
    debtor = creditor = a.from!.counterpartyRef;
    const debit = DEBIT_BALANCE[kind];
    const r = await bpRows(conn, org, a.from!, "from", debit, { balance: kind });
    // Дебетовый остаток списывается в дебет счёта (по умолчанию 91.02), кредитовый — в кредит (91.01).
    const corr = await bpCorr(conn, a.from!, "from", debit ? "Дт" : "Кт", debit ? "91.02" : "91.01");
    Object.assign(header, corr.fields);
    notes.push(...corr.notes);
    if (!a.from!.corrAccount)
      notes.push(
        `Счёт списания — ${debit ? "91.02 (прочие расходы)" : "91.01 (прочие доходы)"}; другой — corrAccount.`,
      );
    if (debit) deb = r.rows;
    else kr = r.rows;
  } else {
    operation = "Прочее";
    debtor = (a.debtor ?? a.creditor)!.counterpartyRef;
    creditor = (a.creditor ?? a.debtor)!.counterpartyRef;
    if (a.debtor) {
      deb = (await bpRows(conn, org, a.debtor, "debtor", true)).rows;
      const corr = await bpCorr(conn, a.debtor, "debtor", "Дт");
      Object.assign(header, corr.fields);
      notes.push(...corr.notes);
    }
    if (a.creditor) {
      kr = (await bpRows(conn, org, a.creditor, "creditor", false)).rows;
      const corr = await bpCorr(conn, a.creditor, "creditor", "Кт");
      Object.assign(header, corr.fields);
      notes.push(...corr.notes);
    }
    kind = a.debtor ? "customer_debt" : "supplier_debt";
  }
  const sum = (rows: Record<string, unknown>[]) =>
    cents(rows.reduce((s, r) => s + Number(r["Сумма"]), 0)) / 100;
  const payload: Record<string, unknown> = {
    Date: await docDate(conn, a.date),
    ВидОперации: operation,
    Организация_Key: org,
    ВалютаДокумента_Key: await rubOf(conn),
    КурсДокумента: 1,
    КратностьДокумента: "1",
    КонтрагентДебитор_Key: guid(debtor),
    КонтрагентКредитор_Key: guid(creditor),
    ВидАвансаЗадолженности: BP_KIND[kind],
    ТипАвансаЗадолженности: same(debtor, creditor) ? "СамогоКонтрагента" : "ТретьегоЛица",
    СуммаДтЗадолженности: sum(deb),
    СуммаКтЗадолженности: sum(kr),
    ...header,
    ...(a.comment ? { Комментарий: a.comment } : {}),
    ...(deb.length ? { ДебиторскаяЗадолженность: deb } : {}),
    ...(kr.length ? { КредиторскаяЗадолженность: kr } : {}),
  };
  if (!(await rubOf(conn)))
    notes.push(
      "Валюта договоров не проверена: рубль в справочнике «Валюты» не найден — коннектор считает расчёты рублёвыми.",
    );
  notes.push(
    "Документы расчётов (сделки) 1С подбирает при проведении сама — по остаткам договора.",
    "Документ создаётся непроведённым; провести — write.document.post_document (в ответе — проводки).",
  );
  return { payload, notes };
}

// ───────────────────────────── Управление торговлей ─────────────────────────────

/** Где искать объект расчётов по ссылке строки: договор, заказы, накладные. */
const UT_OBJECT_SETS = [
  "Catalog_ДоговорыКонтрагентов",
  "Document_ЗаказКлиента",
  "Document_ЗаказПоставщику",
  "Document_РеализацияТоваровУслуг",
  "Document_ПриобретениеТоваровУслуг",
  "Document_ПриобретениеУслугПрочихАктивов",
] as const;
const UT_TYPE = { customer: "РасчетыСКлиентом", supplier: "РасчетыСПоставщиком" } as const;
const UT_PARTY = { РасчетыСКлиентом: "Клиент", РасчетыСПоставщиком: "Поставщик" } as const;

interface UtObject {
  ref: string;
  type: "РасчетыСКлиентом" | "РасчетыСПоставщиком";
  partner: string;
  currency: string;
}

async function utObject(
  conn: Connection,
  ref: string,
  where: string,
  org: string,
  counterparty: string,
): Promise<UtObject> {
  const id = guid(ref);
  const available = await conn.available();
  // Состав объекта расчётов разный в версиях УТ 11 (в 11.4 нет валюты взаиморасчётов): читаем то, что есть в схеме.
  const props = new Set(
    (await conn.getMetadata()).entities.get("Catalog_ОбъектыРасчетов")?.properties.map((p) => p.name) ?? [],
  );
  const missing = ["ТипРасчетов", "Партнер_Key", "Организация_Key"].filter((f) => !props.has(f));
  if (missing.length)
    refuse(
      `У объектов расчётов этой базы нет ${missing.join(", ")} — взаимозачёт коннектор здесь не собирает.`,
    );
  const select = [
    "Ref_Key",
    "ТипРасчетов",
    "Партнер_Key",
    "Организация_Key",
    "ВалютаВзаиморасчетов_Key",
    "DeletionMark",
    "Контрагент",
  ].filter((f) => f === "Ref_Key" || props.has(f));
  let obj: ODataEntity | undefined;
  try {
    obj = await conn.client.getEntity<ODataEntity>(
      `Catalog_ОбъектыРасчетов(${odataGuid(id)})${buildQuery({ select })}`,
    );
  } catch {
    obj = undefined;
  }
  for (const set of UT_OBJECT_SETS) {
    if (obj || !available.has(set)) continue;
    obj = (
      await conn.client.getCollection<ODataEntity>(
        `Catalog_ОбъектыРасчетов${buildQuery({ filter: `Объект eq cast(${odataGuid(id)}, '${set}')`, select })}`,
      )
    ).value[0];
  }
  if (!obj)
    return refuse(
      `${where}: у ${ref} нет объекта расчётов — нужен договор, заказ или накладная этой организации, записанные в 1С.`,
    );
  if (obj["DeletionMark"] === true) refuse(`${where}: объект расчётов помечен на удаление.`);
  if (!same(obj["Организация_Key"], org)) refuse(`${where}: объект расчётов другой организации.`);
  // У партнёра бывает несколько юрлиц: объект другого контрагента того же партнёра 1С проведёт, но шапка разойдётся
  // с объектом (ревью 1.5.0, живая копия УТ).
  const objCounterparty = String(obj["Контрагент"] ?? "");
  if (objCounterparty && !/^0{8}-/.test(objCounterparty) && !same(objCounterparty, counterparty))
    refuse(
      `${where}: объект расчётов другого контрагента (того же партнёра) — укажите договор или документ этого контрагента.`,
    );
  const type = String(obj["ТипРасчетов"]);
  if (type !== UT_TYPE.customer && type !== UT_TYPE.supplier)
    refuse(`${where}: расчёты «${type}» — коннектор зачитывает только расчёты с клиентами и поставщиками.`);
  return {
    ref: String(obj["Ref_Key"]),
    type: type as UtObject["type"],
    partner: String(obj["Партнер_Key"] ?? ""),
    currency: String(obj["ВалютаВзаиморасчетов_Key"] ?? (await rubOf(conn)) ?? ""),
  };
}

/** Стабильный идентификатор строки: предпросмотр и подтверждение дают одну и ту же запись. */
function rowId(...parts: unknown[]): string {
  const h = createHash("sha1").update(parts.map(String).join("|")).digest("hex");
  return `${h.slice(0, 8)}-${h.slice(8, 12)}-5${h.slice(13, 16)}-a${h.slice(17, 20)}-${h.slice(20, 32)}`;
}

async function utPartner(conn: Connection, counterparty: string, where: string): Promise<string> {
  try {
    const c = await conn.client.getEntity<ODataEntity>(
      `Catalog_Контрагенты(${odataGuid(guid(counterparty))})${buildQuery({ select: ["Партнер_Key", "DeletionMark"] })}`,
    );
    if (c["DeletionMark"] === true) refuse(`${where}: контрагент помечен на удаление.`);
    return String(c["Партнер_Key"] ?? "");
  } catch (e) {
    if (e instanceof InputError) throw e;
    return refuse(`${where}: контрагент ${counterparty} не найден.`);
  }
}

async function utRows(
  conn: Connection,
  org: string,
  side: Side,
  name: string,
  expect: UtObject["type"] | undefined,
  pick: (l: Line) => string | undefined,
  label: string,
): Promise<{ rows: Record<string, unknown>[]; type: UtObject["type"]; currency: string }> {
  const partner = await utPartner(conn, side.counterpartyRef, name);
  const rows: Record<string, unknown>[] = [];
  let type: UtObject["type"] | undefined = expect;
  let currency = "";
  for (const [i, l] of side.lines.entries()) {
    const where = lineText(name, i);
    const ref = pick(l);
    if (!ref) refuse(`${where}: укажите ${label} — договор, заказ или накладную (объект расчётов).`);
    const o = await utObject(conn, ref!, where, org, side.counterpartyRef);
    if (!same(o.partner, partner))
      refuse(`${where}: объект расчётов другого партнёра, не контрагента ${name}.`);
    if (type && o.type !== type)
      refuse(`${where}: расчёты «${o.type}», а нужны «${type}» — проверьте договор или документ строки.`);
    if (currency && !same(currency, o.currency))
      refuse(`${where}: другая валюта взаиморасчётов, чем у первой строки.`);
    type = o.type;
    currency = o.currency;
    rows.push({
      LineNumber: String(i + 1),
      ТипРасчетов: o.type,
      Партнер_Key: partner,
      СуммаВзаиморасчетов: l.amount,
      ВалютаВзаиморасчетов_Key: o.currency,
      ИдентификаторСтроки: rowId(name, i, o.ref, l.amount),
      Организация_Key: org,
      ОбъектРасчетов_Key: o.ref,
    });
  }
  return { rows, type: type!, currency };
}

async function utPayload(
  conn: Connection,
  a: DebtAdjustmentInput,
  org: string,
): Promise<{ payload: Record<string, unknown>; notes: string[] }> {
  await requireEntity(conn, [UT_SET], "Документ «Взаимозачёт задолженности»");
  await requireEntity(conn, ["Catalog_ОбъектыРасчетов"], "Справочник «Объекты расчётов»");
  if (a.operation === "advance_offset")
    refuse(
      "В Управлении торговлей аванс зачитывается при проведении реализации или приобретения по тому же объекту " +
        "расчётов; перенести аванс на другой договор или заказ — operation=transfer, balance=customer_advance или " +
        "supplier_advance.",
    );
  if (a.operation === "writeoff")
    refuse(
      "В Управлении торговлей списания в документе взаимозачёта нет: оформите списание задолженности в 1С отдельным " +
        "документом.",
    );
  for (const s of [a.debtor, a.creditor, a.from].filter(Boolean) as Side[])
    if (s.corrAccount || s.otherItemRef || s.corrCounterpartyRef || s.corrContractRef)
      refuse(
        "В Управлении торговлей счетов нет: уберите corrAccount, otherItemRef, corrCounterpartyRef, corrContractRef.",
      );
  const by = (l: Line) => l.documentRef ?? l.contractRef;
  if ([a.debtor, a.creditor, a.from].some((s) => s?.lines.some((l) => l.documentRef && l.contractRef)))
    refuse("В Управлении торговлей строка — один объект расчётов: contractRef или documentRef, не оба.");
  let operation: string;
  let deb: Awaited<ReturnType<typeof utRows>>;
  let kr: Awaited<ReturnType<typeof utRows>>;
  let debtor: string;
  let creditor: string;
  if (a.operation === "transfer") {
    const b = a.balance!;
    const customer = b === "customer_debt" || b === "customer_advance";
    const type = customer ? UT_TYPE.customer : UT_TYPE.supplier;
    debtor = a.from!.counterpartyRef;
    creditor = a.to!.counterpartyRef;
    const src = await utRows(conn, org, a.from!, "from", type, by, "contractRef или documentRef");
    const toSide: Side = {
      counterpartyRef: creditor,
      lines: a.from!.lines.map((l) => ({
        amount: l.amount,
        contractRef: l.toContractRef,
        documentRef: l.toDocumentRef,
      })),
    };
    if (a.from!.lines.some((l) => l.toContractRef && l.toDocumentRef))
      refuse("Перенос: получатель строки — toContractRef или toDocumentRef, не оба.");
    const dst = await utRows(conn, org, toSide, "to", type, by, "toContractRef или toDocumentRef");
    // Долг 1С переносит из «Дебиторской» в «Кредиторскую», аванс — наоборот: проверено по остаткам объектов расчётов
    // проведённого переноса аванса клиента в копии (ЗВУТ-000005: остаток ушёл с объекта «Кредиторской» на объект
    // «Дебиторской») и переноса долга поставщику (ЗВУТ-000001 — с «Дебиторской» на «Кредиторскую»).
    const advance = b.endsWith("advance");
    [deb, kr] = advance ? [dst, src] : [src, dst];
    if (advance) [debtor, creditor] = [creditor, debtor];
    const what = advance ? "Аванса" : "Долга";
    const party = customer ? "Клиента" : "Поставщику";
    const where = same(debtor, creditor) ? "ОрганизацияКонтрагент" : "МеждуКонтрагентами";
    operation = `Перенос${what}${party}${where}`;
  } else {
    // offset — клиент против поставщика («Бартер» в 1С), other — любые сочетания («Произвольный»).
    const d = a.operation === "offset" ? a.debtor! : a.debtor;
    const c = a.operation === "offset" ? a.creditor! : a.creditor;
    if (!d || !c)
      return refuse("Управление торговлей, operation=other: нужны обе стороны — debtor и creditor.");
    debtor = d.counterpartyRef;
    creditor = c.counterpartyRef;
    deb = await utRows(
      conn,
      org,
      d,
      "debtor",
      a.operation === "offset" ? UT_TYPE.customer : undefined,
      by,
      "contractRef или documentRef",
    );
    kr = await utRows(
      conn,
      org,
      c,
      "creditor",
      a.operation === "offset" ? UT_TYPE.supplier : undefined,
      by,
      "contractRef или documentRef",
    );
    if (cents(total(d.lines)) !== cents(total(c.lines)))
      refuse(`Суммы сторон должны совпадать: ${total(d.lines)} и ${total(c.lines)}.`);
    operation = a.operation === "offset" ? "Бартер" : "Произвольный";
  }
  if (!same(deb.currency, kr.currency))
    refuse("Валюта взаиморасчётов сторон разная — коннектор такой зачёт не делает.");
  const sum = total(a.operation === "transfer" ? a.from!.lines : a.debtor!.lines);
  const payload: Record<string, unknown> = {
    Date: await docDate(conn, a.date),
    Организация_Key: org,
    ВидОперации: operation,
    КонтрагентДебитор: guid(debtor),
    КонтрагентДебитор_Type: "StandardODATA.Catalog_Контрагенты",
    КонтрагентКредитор: guid(creditor),
    КонтрагентКредитор_Type: "StandardODATA.Catalog_Контрагенты",
    ТипДебитора: UT_PARTY[deb.type],
    ТипКредитора: UT_PARTY[kr.type],
    Валюта_Key: deb.currency,
    СуммаДокумента: sum,
    ...(a.comment ? { Комментарий: a.comment } : {}),
    ДебиторскаяЗадолженность: deb.rows,
    КредиторскаяЗадолженность: kr.rows,
  };
  return {
    payload,
    notes: [
      a.operation === "transfer"
        ? a.balance!.endsWith("advance")
          ? "Аванс: строки from — в «Кредиторской» задолженности 1С (откуда), строки получателя — в «Дебиторской» (куда)."
          : "Долг: строки from — в «Дебиторской» задолженности 1С (откуда), строки получателя — в «Кредиторской» (куда)."
        : "Дебитор — задолженность перед нами, кредитор — наша задолженность; зачитываются равные суммы.",
      "Документ создаётся непроведённым; провести — write.document.post_document (сверяет движения по расчётам).",
    ],
  };
}

// ───────────────────────────── Розница и УНФ ─────────────────────────────

/**
 * Где искать документ расчётов строки. Сторону и вид остатка тип документа НЕ определяет: у приходной накладной бывает
 * возврат от покупателя, у поступления в кассу — операция «От поставщика», у расхода — «Прочие расчёты» (ревью 1.5.0,
 * раунд 2: такой документ 1С проводила, и у покупателя появлялся остаток в расчётах с поставщиками). Сторону и вид
 * задаёт открытый остаток, который числится за самим документом, — см. unfOpenBalance.
 */
type Party = "customer" | "supplier";
const UNF_DOCS: ReadonlyArray<{ set: string; payment: boolean }> = [
  { set: "Document_РасходнаяНакладная", payment: false },
  { set: "Document_ПриходнаяНакладная", payment: false },
  { set: "Document_ПоступлениеВКассу", payment: true },
  { set: "Document_РасходИзКассы", payment: true },
  { set: "Document_ПоступлениеНаСчет", payment: true },
  { set: "Document_РасходСоСчета", payment: true },
];
const PARTY_TEXT: Record<Party, string> = { customer: "покупателя", supplier: "поставщика" };
const PARTY_REGISTER: Record<Party, string> = {
  customer: "AccumulationRegister_РасчетыСПокупателями",
  supplier: "AccumulationRegister_РасчетыСПоставщиками",
};

/**
 * Открытый остаток, который числится за самим документом: нужной стороны (регистр расчётов с покупателями или с
 * поставщиками), вида (долг — положительный, аванс — отрицательный), по этому контрагенту и договору. Так заполняет
 * строки кнопка «Заполнить» формы 1С. Движение регистратора не годится: платёж, закрывший накладную, пишет долг по
 * накладной, возврат — по отгрузке (ревью 1.5.0, третья находка класса; решение владельца — проверка по остатку).
 * 0 — остатка нет.
 */
/** Тип заказа строки, когда заказа нет: так пишет форма 1С (Дебитор/Кредитор — по стороне расчётов). */
const EMPTY_ORDER_TYPE: Record<Party, string> = {
  customer: "StandardODATA.Document_ЗаказПокупателя",
  supplier: "StandardODATA.Document_ЗаказПоставщику",
};
const EMPTY_REF = "00000000-0000-0000-0000-000000000000";

/** Строка остатка документа: заказ (пустой — без заказа) и открытая сумма, руб. */
interface OpenSlice {
  order: string;
  orderType: string;
  open: number;
}

async function unfOpenBalance(
  conn: Connection,
  d: { set: string; ref: string },
  counterparty: string,
  contract: string,
  party: Party,
  advance: boolean,
): Promise<OpenSlice[]> {
  const condition =
    `Документ eq cast(${odataGuid(guid(d.ref))}, '${d.set}') and Контрагент_Key eq ${odataGuid(guid(counterparty))} ` +
    `and Договор_Key eq ${odataGuid(contract)} and ТипРасчетов eq '${advance ? "Аванс" : "Долг"}'`;
  // Заказ в расчётах с покупателями — составное поле, с поставщиками — ссылка на заказ поставщику (живая rtl).
  const orderFields = party === "customer" ? ["Заказ", "Заказ_Type"] : ["Заказ_Key"];
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${PARTY_REGISTER[party]}/Balance(Condition='${condition.replace(/'/g, "''")}')${buildQuery({
      select: [...orderFields, "СуммаBalance"],
    })}`,
  );
  const byOrder = new Map<string, OpenSlice>();
  for (const r of value) {
    const raw = String((party === "customer" ? r["Заказ"] : r["Заказ_Key"]) ?? "");
    const order = raw && !/^0{8}-/.test(raw) ? guid(raw) : EMPTY_REF;
    const orderType =
      order !== EMPTY_REF && party === "customer" && r["Заказ_Type"]
        ? String(r["Заказ_Type"])
        : EMPTY_ORDER_TYPE[party];
    const prev = byOrder.get(order);
    const amount = cents(Number(r["СуммаBalance"] ?? 0)) * (advance ? -1 : 1);
    byOrder.set(order, { order, orderType, open: (prev ? cents(prev.open) : 0) / 100 + amount / 100 });
  }
  // Сначала остаток без заказа, затем заказы по ссылке — порядок один и тот же при предпросмотре и подтверждении.
  return [...byOrder.values()]
    .map((x) => ({ ...x, open: cents(x.open) / 100 }))
    .filter((x) => x.open > 0)
    .sort((a, b) =>
      a.order === EMPTY_REF ? -1 : b.order === EMPTY_REF ? 1 : a.order.localeCompare(b.order),
    );
}

interface UnfDoc {
  set: string;
  ref: string;
  payment: boolean;
  /** Договоры документа: у накладной — из шапки, у платежа — из строк расшифровки. */
  contracts: string[];
  counterparty: string;
}

async function unfDoc(conn: Connection, ref: string, where: string, org: string): Promise<UnfDoc> {
  const id = guid(ref);
  const available = await conn.available();
  for (const d of UNF_DOCS) {
    if (!available.has(d.set)) continue;
    let doc: ODataEntity;
    try {
      doc = await conn.client.getEntity<ODataEntity>(
        `${d.set}(${odataGuid(id)})${buildQuery({
          select: [
            "Ref_Key",
            "Posted",
            "Организация_Key",
            "Контрагент_Key",
            d.payment ? "РасшифровкаПлатежа" : "Договор_Key",
          ],
        })}`,
      );
    } catch {
      continue;
    }
    if (doc["Posted"] !== true) refuse(`${where}: документ расчётов не проведён — по нему нет остатка.`);
    if (!same(doc["Организация_Key"], org)) refuse(`${where}: документ расчётов другой организации.`);
    const rows = (doc["РасшифровкаПлатежа"] as ODataEntity[] | undefined) ?? [];
    const contracts = d.payment
      ? [
          ...new Set(
            rows.map((r) => guid(String(r["Договор_Key"] ?? ""))).filter((c) => c && !/^0{8}-/.test(c)),
          ),
        ]
      : [guid(String(doc["Договор_Key"] ?? ""))];
    return {
      set: d.set,
      ref: String(doc["Ref_Key"]),
      payment: d.payment,
      contracts,
      counterparty: String(doc["Контрагент_Key"] ?? ""),
    };
  }
  return refuse(
    `${where}: ${ref} — не накладная и не платёж (${UNF_DOCS.map((d) => d.set.replace("Document_", "")).join(", ")}).`,
  );
}

/** Валюта договора Розницы против рубля; пустая — не валютный (ревью 1.5.0). */
async function unfCurrency(conn: Connection, contract: string, rub: string, where: string): Promise<void> {
  let c: ODataEntity;
  try {
    c = await conn.client.getEntity<ODataEntity>(
      `Catalog_ДоговорыКонтрагентов(${odataGuid(contract)})${buildQuery({ select: ["ВалютаРасчетов_Key"] })}`,
    );
  } catch (e) {
    return refuse(
      `${where}: договор ${contract} не прочитан (${e instanceof Error ? e.message : String(e)}).`,
    );
  }
  const cur = String(c["ВалютаРасчетов_Key"] ?? "");
  if (cur && !/^0{8}-/.test(cur) && !same(cur, rub))
    refuse(`${where}: договор в валюте — курс коннектор не подбирает; оформите корректировку в 1С.`);
}

async function unfRows(
  conn: Connection,
  org: string,
  side: Side,
  name: string,
  advance: boolean,
  party: Party,
): Promise<Record<string, unknown>[]> {
  const rub = await rubOf(conn);
  const checked = new Set<string>();
  /** Строки остатка по документу и договору; их суммы уменьшаются по мере раскладки строк. */
  const slices = new Map<string, OpenSlice[]>();
  const opened = new Map<string, number>();
  const requested = new Map<string, number>();
  const pieces: Record<string, unknown>[] = [];
  for (const [i, l] of side.lines.entries()) {
    const where = lineText(name, i);
    if (!l.documentRef)
      refuse(
        `${where}: в Рознице у строки обязателен documentRef — накладная или платёж, по которым есть остаток.`,
      );
    const d = await unfDoc(conn, l.documentRef!, where, org);
    if (!same(d.counterparty, side.counterpartyRef))
      refuse(`${where}: документ расчётов другого контрагента.`);
    const contract = l.contractRef
      ? guid(l.contractRef)
      : d.contracts.length === 1
        ? d.contracts[0]
        : undefined;
    if (l.contractRef && !d.contracts.includes(contract!))
      refuse(
        `${where}: contractRef — не договор этого документа; уберите его, договор берётся из документа.`,
      );
    if (!contract)
      refuse(
        d.contracts.length
          ? `${where}: в платеже несколько договоров — укажите contractRef одного из них.`
          : `${where}: у документа нет договора — по нему нет расчётов.`,
      );
    const key = `${d.ref}|${contract}`;
    if (!slices.has(key)) {
      const found = await unfOpenBalance(conn, d, side.counterpartyRef, contract!, party, advance);
      slices.set(key, found);
      opened.set(key, cents(found.reduce((t, x) => t + x.open, 0)));
    }
    const open = slices.get(key)!;
    // Открыто по документу — до раскладки строк (несколько строк по одному документу: отказ по сумме, а не «нет остатка»).
    requested.set(key, (requested.get(key) ?? 0) + cents(l.amount));
    if (!opened.get(key))
      refuse(
        `${where}: за документом ${d.set.replace("Document_", "")} нет открытого ${advance ? "аванса" : "долга"} ` +
          `в расчётах ${PARTY_TEXT[party]} по этому контрагенту и договору — нужен документ с остатком ` +
          `(${party === "customer" ? (advance ? "оплата от покупателя" : "продажа покупателю") : advance ? "оплата поставщику" : "поступление от поставщика"}).`,
      );
    // Строки — как «Заполнить» формы 1С: по строкам остатка документа (без заказа и по каждому заказу); сумма строки
    // раскладывается по ним по порядку. Строка без заказа там, где остаток числится за заказом, 1С не проводит или
    // проводит мимо заказа (ревью 1.5.0, живая rtl).
    let rest = cents(l.amount);
    for (const x of open) {
      if (!rest) break;
      const take = Math.min(rest, cents(x.open));
      if (take <= 0) continue;
      x.open = (cents(x.open) - take) / 100;
      rest -= take;
      pieces.push({
        Договор_Key: contract,
        Документ: d.ref,
        Документ_Type: `StandardODATA.${d.set}`,
        Заказ: x.order,
        Заказ_Type: x.orderType,
        ПризнакАванса: advance,
        Курс: 1,
        Кратность: "1",
        СуммаРасчетов: take / 100,
        СуммаУчета: take / 100,
      });
    }
    if (rest)
      refuse(
        `${where}: по документу открыто ${opened.get(key)! / 100}, а в строках по нему — ${requested.get(key)! / 100}: сумма больше остатка.`,
      );
    if (rub && !checked.has(contract!)) {
      checked.add(contract!);
      await unfCurrency(conn, contract!, rub, where);
    }
  }
  return pieces.map((r, i) => ({ LineNumber: String(i + 1), ...r }));
}

async function unfPayload(
  conn: Connection,
  a: DebtAdjustmentInput,
  org: string,
): Promise<{ payload: Record<string, unknown>; notes: string[] }> {
  await requireEntity(conn, [UNF_SET], "Документ «Корректировка долга»");
  for (const s of [a.debtor, a.creditor, a.from, a.advance, a.debt].filter(Boolean) as Side[])
    if (s.corrAccount || s.otherItemRef || s.corrCounterpartyRef || s.corrContractRef)
      refuse(
        "В Рознице и УНФ счетов в корректировке долга коннектор не задаёт: уберите corrAccount и аналитику счёта.",
      );
  if (a.operation === "writeoff" || a.operation === "other")
    refuse(
      "В Рознице и УНФ корректировку долга (списание) и прочий взаимозачёт коннектор не создаёт: им нужен счёт " +
        "управленческого учёта, а план счетов не опубликован в OData, и через OData 1С не проводит такой документ " +
        "(проверено 17.12.2026). Оформите их в 1С; взаимозачёт, переуступку долга и зачёт аванса — этим инструментом.",
    );
  let header: Record<string, unknown>;
  let deb: Record<string, unknown>[] = [];
  let kr: Record<string, unknown>[] = [];
  let sum: number;
  if (a.operation === "offset") {
    // Форма Розницы пишет поставщика в «Контрагент», покупателя — в «Контрагент-источник» (проверено чтением).
    deb = await unfRows(conn, org, a.debtor!, "debtor", false, "customer");
    kr = await unfRows(conn, org, a.creditor!, "creditor", false, "supplier");
    header = {
      ВидОперации: "Взаимозачет",
      Контрагент_Key: guid(a.creditor!.counterpartyRef),
      КонтрагентИсточник_Key: guid(a.debtor!.counterpartyRef),
    };
    sum = total(a.debtor!.lines);
  } else if (a.operation === "advance_offset") {
    const customer = a.balance === "customer_advance";
    const adv = await unfRows(conn, org, a.advance!, "advance", true, customer ? "customer" : "supplier");
    const debt = await unfRows(conn, org, a.debt!, "debt", false, customer ? "customer" : "supplier");
    // Обе формы: «Авансы» — таблица «Дебитор», «Долги» — «Кредитор».
    deb = adv;
    kr = debt;
    header = {
      ВидОперации: customer ? "ЗачетАвансовПокупателя" : "ЗачетАвансовПоставщику",
      Контрагент_Key: guid(a.debt!.counterpartyRef),
      КонтрагентИсточник_Key: guid(a.debt!.counterpartyRef),
    };
    sum = total(a.debt!.lines);
  } else {
    const b = a.balance!;
    if (b.endsWith("advance"))
      refuse(
        "В Рознице переуступка — только долга (customer_debt, supplier_debt); аванс переносят возвратом и новой оплатой.",
      );
    const customer = b === "customer_debt";
    const toContracts = new Set(a.from!.lines.map((l) => l.toContractRef && guid(l.toContractRef)));
    if (a.from!.lines.some((l) => l.toDocumentRef))
      refuse("В Рознице получатель долга задаётся договором (toContractRef), документа у него ещё нет.");
    if (toContracts.size !== 1 || toContracts.has(undefined))
      refuse(
        "В Рознице у переуступки один договор получателя: одинаковый toContractRef во всех строках from.",
      );
    const toContract = [...toContracts][0]!;
    await unfContract(conn, toContract, a.to!.counterpartyRef, org, customer);
    const rows = await unfRows(conn, org, a.from!, "from", false, customer ? "customer" : "supplier");
    if (customer) deb = rows;
    else kr = rows;
    header = {
      ВидОперации: customer ? "ПереуступкаДолгаПокупателя" : "ПереуступкаДолгаПоставщику",
      Контрагент_Key: guid(a.to!.counterpartyRef),
      КонтрагентИсточник_Key: guid(a.from!.counterpartyRef),
      Договор_Key: toContract,
    };
    sum = total(a.from!.lines);
  }
  const payload: Record<string, unknown> = {
    Date: await docDate(conn, a.date),
    Организация_Key: org,
    ...header,
    Курс: 1,
    Кратность: "1",
    СуммаРасчетов: sum,
    СуммаУчета: sum,
    ...(a.comment ? { Комментарий: a.comment } : {}),
    ...(deb.length ? { Дебитор: deb } : {}),
    ...(kr.length ? { Кредитор: kr } : {}),
  };
  return {
    payload,
    notes: [
      ...((await rubOf(conn))
        ? []
        : [
            "Валюта договоров не проверена: справочник «Валюты» не опубликован в OData — коннектор считает расчёты " +
              "рублёвыми; по валютному договору оформите корректировку в 1С.",
          ]),
      "Договор строки — из её документа расчётов; сторона, вид и сумма строки сверены с открытым остатком документа.",
      "Документ создаётся непроведённым; провести — write.document.post_document (сверяет движения по расчётам).",
    ],
  };
}

async function unfContract(
  conn: Connection,
  ref: string,
  owner: string,
  org: string,
  customer: boolean,
): Promise<void> {
  let c: ODataEntity;
  try {
    c = await conn.client.getEntity<ODataEntity>(
      `Catalog_ДоговорыКонтрагентов(${odataGuid(guid(ref))})${buildQuery({ select: ["Owner", "Организация_Key", "ВидДоговора", "DeletionMark", "ВалютаРасчетов_Key"] })}`,
    );
  } catch {
    return refuse(`toContractRef: договор ${ref} не найден.`);
  }
  if (c["DeletionMark"] === true) refuse("toContractRef: договор помечен на удаление.");
  if (!same(c["Owner"], owner)) refuse("toContractRef: договор принадлежит не контрагенту to.");
  if (!same(c["Организация_Key"], org)) refuse("toContractRef: договор другой организации.");
  const rub = await rubOf(conn);
  const cur = String(c["ВалютаРасчетов_Key"] ?? "");
  if (rub && cur && !/^0{8}-/.test(cur) && !same(cur, rub))
    refuse("toContractRef: договор в валюте — курс коннектор не подбирает; оформите корректировку в 1С.");
  const want = customer ? "СПокупателем" : "СПоставщиком";
  if (c["ВидДоговора"] !== want)
    refuse(`toContractRef: нужен договор вида ${want}, а этот — ${String(c["ВидДоговора"])}.`);
}

// ───────────────────────────── Общее ─────────────────────────────

export async function createDebtAdjustment(
  conn: Connection,
  a: DebtAdjustmentInput,
  confirm: boolean,
): Promise<CallToolResult> {
  checkShape(a);
  rubles.delete(conn);
  const config = await configOf(conn);
  const org = await resolveOrgRef(conn, a.organization);
  if (config === "accounting") {
    await requireEntity(conn, [BP_SET], "Документ «Корректировка долга»");
    // Вторая сторона (corr…) нужна не каждой операции: непрочитанное называем.
    const sides = (["debtor", "creditor", "from", "advance", "debt"] as const).flatMap((k) =>
      a[k] ? [[k, tracked(a[k])] as const] : [],
    );
    const { payload, notes } = await bpPayload(
      conn,
      { ...a, ...Object.fromEntries(sides.map(([k, t]) => [k, t.input])) },
      org,
    );
    const unused = sides.flatMap(([k, t]) => t.unused().map((name) => `${k}.${name}`));
    return withUnusedNote(await createCore(conn, BP_SET, payload, confirm, notes), unused);
  }
  const { payload, notes } =
    config === "trade" ? await utPayload(conn, a, org) : await unfPayload(conn, a, org);
  return createCore(conn, config === "trade" ? UT_SET : UNF_SET, payload, confirm, notes, () => undefined);
}

/** Регистры расчётов, которые двигает документ: Управление торговлей и Розница. */
const SETTLEMENT_REGISTERS: Record<string, readonly string[]> = {
  [UT_SET]: ["AccumulationRegister_РасчетыСКлиентами", "AccumulationRegister_РасчетыСПоставщиками"],
  [UNF_SET]: ["AccumulationRegister_РасчетыСПокупателями", "AccumulationRegister_РасчетыСПоставщиками"],
};

/**
 * Сверка движений после проведения (Управление торговлей, Розница): каждая строка двигает расчёты на свою сумму —
 * исходная и встречная стороны, поэтому оборот по регистрам расчётов равен удвоенной сумме документа. Бухгалтерия —
 * проводки (общая ветка post_document).
 */
export async function verifyDebtAdjustmentMovements(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  const registers = SETTLEMENT_REGISTERS[entitySet];
  if (!registers) return undefined;
  const id = guid(ref);
  let found = 0;
  let turnover = 0;
  try {
    for (const register of registers) {
      const { value } = await conn.client.getCollection<ODataEntity>(
        `${register}_RecordType${buildQuery({
          filter: `Recorder eq cast(${odataGuid(id)}, '${entitySet}')`,
          select: ["Сумма", "Active"],
        })}`,
      );
      const rows = value.filter((r) => r["Active"] !== false);
      found += rows.length;
      turnover += rows.reduce((s, r) => s + Math.abs(cents(Number(r["Сумма"] ?? 0))), 0);
    }
  } catch (e) {
    // Проведение уже прошло: сбой чтения регистров — пояснение, а не ошибка проведённого документа (ревью 1.5.0).
    return {
      movementsNote:
        `${post ? "Проведено" : "Проведение отменено"}; движения по расчётам прочитать не удалось ` +
        `(${e instanceof Error ? e.message : String(e)}) — опубликуйте ${registers.join(", ")} или проверьте в 1С.`,
    };
  }
  const mismatches: string[] = [];
  if (!post) {
    if (found) mismatches.push(`после отмены проведения в регистрах расчётов осталось записей: ${found}`);
  } else {
    const field = entitySet === UT_SET ? "СуммаДокумента" : "СуммаРасчетов";
    const doc = await conn.client.getEntity<ODataEntity>(
      `${entitySet}(${odataGuid(id)})${buildQuery({ select: [field] })}`,
    );
    const expected = 2 * cents(Number(doc[field] ?? 0));
    if (turnover !== expected)
      mismatches.push(
        `оборот по расчётам ${turnover / 100}, ожидалось ${expected / 100} (обе стороны документа)`,
      );
  }
  const matched = !mismatches.length;
  return {
    movementsVerified: matched,
    movements: { register: registers.join(", "), found, ...(matched ? {} : { mismatches }) },
    ...(matched
      ? {}
      : {
          verified: false,
          note: post
            ? "Документ проведён, но движения по расчётам не совпали с суммой документа — проверьте документ в 1С."
            : "Проведение отменено, но движения по расчётам остались — проверьте документ в 1С.",
        }),
  };
}

export function registerDebtAdjustmentTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.money.create_debt_adjustment",
    {
      title: "Создать корректировку долга",
      _meta: traits({ write: "create" }),
      description:
        "Взаимозачёт, перенос (переуступка) долга или аванса, зачёт аванса, списание задолженности — один документ " +
        "корректировки долга: в Бухгалтерии «Корректировка долга», в Управлении торговлей «Взаимозачёт задолженности», " +
        "в Рознице и УНФ «Корректировка долга». operation: offset — долг покупателя (debtor) против нашего долга " +
        "поставщику (creditor), суммы равны; advance_offset — аванс (advance) против долга (debt) одного контрагента, " +
        "balance customer_advance или supplier_advance; transfer — перенос остатка balance со строк from на контрагента " +
        "to (договор получателя — toContractRef в строке); writeoff — списание остатка balance (Бухгалтерия: в дебет " +
        "91.02 или кредит 91.01, другой счёт — corrAccount, статья — otherItemRef); other — Бухгалтерия «Прочее» с " +
        "corrAccount у каждой стороны, Управление торговлей — «произвольный» зачёт любых сторон. Строки: Бухгалтерия — " +
        "contractRef (документы расчётов 1С подбирает сама); Управление торговлей — contractRef или documentRef " +
        "(заказ, накладная); Розница — documentRef (накладная или платёж с остатком). Договор чужого контрагента или " +
        "организации — отказ. Не поддержано (отказ с причиной): Управление торговлей — advance_offset, writeoff и " +
        "перенос между организациями; Розница — writeoff, other и перенос аванса. Документ НЕПРОВЕДЁННЫЙ; провести — " +
        "post_document (Бухгалтерия — проводки, УТ и Розница — сверка движений по расчётам). dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        operation: z.enum(OPERATIONS).describe("offset, advance_offset, transfer, writeoff, other"),
        balance: z
          .enum(BALANCES)
          .optional()
          .describe(
            "transfer, writeoff, advance_offset: какой остаток — долг или аванс покупателя или поставщика",
          ),
        debtor: sideSchema.optional().describe("offset, other: дебиторская сторона — долг перед нами"),
        creditor: sideSchema.optional().describe("offset, other: кредиторская сторона — наш долг"),
        from: sideSchema.optional().describe("transfer, writeoff: чей остаток переносится или списывается"),
        to: z
          .object({ counterpartyRef: z.string().trim().min(1).describe("Ref_Key контрагента-получателя") })
          .optional()
          .describe("transfer: новый контрагент (тот же — перенос между договорами)"),
        advance: sideSchema.optional().describe("advance_offset: где аванс (договор или платёж)"),
        debt: sideSchema.optional().describe("advance_offset: какой долг закрывается"),
        date: z
          .string()
          .regex(/^\d{4}-\d{2}-\d{2}$/, "дата — YYYY-MM-DD")
          .optional()
          .describe("Дата документа YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        comment: z.string().trim().max(500).optional().describe("Комментарий"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.money.create_debt_adjustment", async () =>
        createDebtAdjustment(ctx.db(a.database), a, a.confirm),
      ),
  );
}
