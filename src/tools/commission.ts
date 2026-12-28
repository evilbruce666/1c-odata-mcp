import { traits } from "./traits.js";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { accountsByCode, num, readByRefs, resolveNames } from "../odata/accounting.js";
import { fetchAllForAggregation } from "../odata/aggregate.js";
import { tradeWriting, unfRetail } from "../odata/configuration.js";
import { requireEntity } from "../odata/publication.js";
import { and, buildQuery, odataGuid, refGuid } from "../odata/query.js";
import { refOf } from "../odata/settlements-aging.js";
import { balancePath } from "../odata/stock.js";
import { dayOf, normRef } from "../odata/supplier-orders.js";
import { commissionPendingResultSchema, createResultSchema } from "../schemas/output.js";
import { databaseField, guard, ok, organizationField } from "./_shared.js";
import { recordsOf } from "./trade-money.js";
import { round2 } from "../odata/money.js";
import { confirmField, createCore, docDate, resolveCatalogItem, resolveOrgRef } from "./write-core.js";

/**
 * Комиссия и агентская схема: что продано из чужого и ещё не попало в отчёт комитенту (принципалу), и сам отчёт.
 *
 * Бухгалтерия (рабочая база, 24.12.2026: 636 агентских продаж, 2005 отчётов, все устроены одинаково): комитент — в строке
 * «Агентские услуги» реализации; строка отчёта ссылается на реализацию («Документ расчётов»), по этой связи и видно, что
 * без отчёта. Управление торговлей, КА 2 и ERP 2: два регистра «к оформлению» — услуги принципалов и товары комитентов;
 * без остатка в них 1С отчёт не проводит, а ключ аналитики и соглашение строки отчёта берутся только оттуда.
 */
const BP_REPORT = "Document_ОтчетКомитентуОПродажах";
const BP_SALE = "Document_РеализацияТоваровУслуг";
const BP_ROWS = "АгентскиеУслуги";
export const TRADE_REPORT = "Document_ОтчетКомитенту";
const SERVICES = "AccumulationRegister_УслугиКОформлениюОтчетовПринципалу";
const GOODS = "AccumulationRegister_ТоварыКОформлениюОтчетовКомитенту";
const ITEM_KEYS = "Catalog_КлючиАналитикиУчетаНоменклатуры";
const STOCK_KINDS = "Catalog_ВидыЗапасов";
const ITEMS = "Catalog_Номенклатура";
const COUNTERPARTIES = "Catalog_Контрагенты";
const PARTNERS = "Catalog_Партнеры";
const CONTRACTS = "Catalog_ДоговорыКонтрагентов";
const MAX_LINES = 1000;

const refuse = (message: string): never => {
  throw new InputError(`${message} Ничего не записано.`);
};
const key = (v: unknown): string => normRef(refOf(v) ?? "");
const cents = (v: unknown): number => Math.round(num(v) * 100);

/** Непокрытая отчётом часть продажи или остатка регистра. */
interface Lot {
  kind: "services" | "goods";
  /** Комитент: в Бухгалтерии — контрагент, в УТ — партнёр. */
  principal: string;
  item: string;
  quantity: number;
  amount: number;
  /** Бухгалтерия: продажа, её дата, покупатель, договор с комитентом и исходная строка. */
  sale?: ODataEntity;
  row?: ODataEntity;
  /** Часть этой услуги уже в отчётах: сумма — остаток. */
  partial?: boolean;
  contract?: string;
  /** УТ: ключ аналитики и соглашение — их строка отчёта берёт из регистра. */
  analytics?: string;
  agreement?: string;
}

async function hasBpAgents(conn: Connection): Promise<boolean> {
  const meta = (await conn.getMetadata()).entities;
  return meta.has(BP_REPORT) && meta.has(`${BP_SALE}_${BP_ROWS}`);
}

/** Сумма строки с НДС: в документе «без НДС в цене» он лежит отдельно, а отчёт комитенту — всегда с НДС. */
const gross = (doc: ODataEntity, r: ODataEntity): number =>
  cents(r["Сумма"]) + (doc["СуммаВключаетНДС"] === false ? cents(r["СуммаНДС"]) : 0);

interface Pending {
  lots: Lot[];
  notes: string[];
}

/** Бухгалтерия: строка отчёта ссылается на реализацию; без отчёта — реализация, по которой его нет или он меньше. */
async function bpPending(conn: Connection, org: string | undefined, to?: string): Promise<Pending> {
  const own = org ? `Организация_Key eq ${odataGuid(org)}` : undefined;
  const until = to ? `Date le datetime'${to}T23:59:59'` : undefined;
  const sales = (
    await fetchAllForAggregation(conn, BP_SALE, {
      select: ["Ref_Key", "Number", "Date", "Контрагент_Key", "Организация_Key", "СуммаВключаетНДС", BP_ROWS],
      filter: and("Posted eq true", "ВидОперации eq 'ПродажаКомиссия'", own, until),
      orderby: "Date",
    })
  ).rows.filter((d) => ((d[BP_ROWS] as unknown[] | undefined) ?? []).length);
  const reports = (
    await fetchAllForAggregation(conn, BP_REPORT, {
      select: ["Ref_Key", "Контрагент_Key", "СуммаВключаетНДС", "Товары"],
      // Отчёт позже даты закрывает продажу до неё, поэтому отчёты берутся все.
      filter: and("Posted eq true", own),
    })
  ).rows;
  /** Сколько отчитано: продажа + комитент → услуга → копейки. */
  const reported = new Map<string, Map<string, number>>();
  let unlinked = 0;
  for (const d of reports)
    for (const r of (d["Товары"] as ODataEntity[] | undefined) ?? []) {
      const sale = key(r["ДокументРасчетов"]);
      if (!sale) {
        unlinked += gross(d, r);
        continue;
      }
      const k = `${sale} ${key(d["Контрагент_Key"])}`;
      const byItem = reported.get(k) ?? new Map<string, number>();
      const item = key(r["Номенклатура_Key"]);
      byItem.set(item, (byItem.get(item) ?? 0) + gross(d, r));
      reported.set(k, byItem);
    }
  const lots: Lot[] = [];
  let over = 0;
  for (const sale of sales) {
    const groups = new Map<string, ODataEntity[]>();
    for (const r of sale[BP_ROWS] as ODataEntity[]) {
      const k = `${key(r["Контрагент_Key"])} ${key(r["Номенклатура_Key"])}`;
      groups.set(k, [...(groups.get(k) ?? []), r]);
    }
    for (const principal of new Set([...groups.keys()].map((k) => k.split(" ")[0]!))) {
      const done = new Map(reported.get(`${key(sale["Ref_Key"])} ${principal}`) ?? []);
      const own = [...groups].filter(([k]) => k.startsWith(`${principal} `));
      const open: Array<{ rows: ODataEntity[]; item: string; left: number; whole: boolean }> = [];
      for (const [k, rows] of own) {
        const item = k.split(" ")[1]!;
        const sold = rows.reduce((t, r) => t + gross(sale, r), 0);
        const got = done.get(item) ?? 0;
        done.set(item, Math.max(0, got - sold));
        if (sold > got) open.push({ rows, item, left: sold - got, whole: !got });
      }
      // Отчитано под другой услугой, чем продано, или больше строки: такая сумма закрывает оставшееся по порядку строк —
      // общий остаток продажи от порядка не зависит.
      let extra = [...done.values()].reduce((t, n) => t + n, 0);
      for (const o of open) {
        const used = Math.min(extra, o.left);
        if (!used) continue;
        o.left -= used;
        o.whole = false;
        extra -= used;
      }
      over += extra;
      for (const o of open) {
        if (!o.left) continue;
        for (const row of o.whole ? o.rows : [o.rows[0]!])
          lots.push({
            kind: "services",
            principal,
            item: o.item,
            quantity: o.whole ? num(row["Количество"]) : 0,
            amount: o.whole ? gross(sale, row) / 100 : o.left / 100,
            sale,
            row,
            partial: !o.whole,
            contract: key(row["ДоговорКонтрагента_Key"]),
          });
      }
    }
  }
  const notes = [
    ...(unlinked
      ? [`В отчётах без ссылки на продажу — ${unlinked / 100}: к какой продаже они относятся, не видно.`]
      : []),
    ...(over
      ? [`По части продаж отчётов больше, чем продано, — на ${over / 100}: проверьте эти отчёты в 1С.`]
      : []),
  ];
  return { lots, notes };
}

const MEASURES = ["КоличествоBalance", "СуммаВыручкиBalance"] as const;
/** Измерения строки остатка одной строкой: по ним сопоставляются остатки двух дат и движения. */
const dims = (r: ODataEntity, names: readonly string[]) => names.map((k) => String(r[k] ?? "")).join(" ");

/**
 * Остаток «к оформлению». На дату to — проданное по этот день и не отчитанное до сих пор, как в Бухгалтерии: отчёт за
 * ноябрь от 5 декабря ноябрьский остаток регистра не уменьшает, но продажи уже закрыл. Поэтому из остатка на дату
 * вычитаются списания после неё, и он не больше остатка на сейчас.
 */
async function toReport(conn: Connection, register: string, to: string | undefined): Promise<ODataEntity[]> {
  const read = async (path: string, filter?: string) =>
    (await fetchAllForAggregation(conn, path, filter ? { filter } : {})).rows;
  const now = await read(balancePath(register));
  if (!to) return now;
  const then = await read(balancePath(register, to));
  const names = Object.keys(then[0] ?? {}).filter((k) => !/Balance$|_Type$|@/.test(k));
  const later = new Map<string, [number, number]>();
  const records = `${register}_RecordType`;
  if (then.length && (await conn.available()).has(records))
    for (const r of await read(records, `Period gt datetime'${to}T23:59:59' and Active eq true`)) {
      if (r["RecordType"] !== "Expense") continue;
      const [q, s] = later.get(dims(r, names)) ?? [0, 0];
      later.set(dims(r, names), [q + num(r["Количество"]), s + num(r["СуммаВыручки"])]);
    }
  const current = new Map(now.map((r) => [dims(r, names), r]));
  return then.map((r) => {
    const k = dims(r, names);
    const left = MEASURES.map((m, i) => {
      const [was, is] = [num(r[m]), num(current.get(k)?.[m])];
      if (was <= 0) return Math.min(0, Math.max(was, is));
      return Math.max(0, Math.min(was - (later.get(k)?.[i] ?? 0), is));
    });
    return { ...r, КоличествоBalance: round3(left[0]!), СуммаВыручкиBalance: round2(left[1]!) };
  });
}
const round3 = (n: number) => Math.round(n * 1000) / 1000;

/** УТ, КА, ERP: остатки двух регистров «к оформлению» — по проданному на конец дня to или на сейчас. */
async function tradePending(conn: Connection, org: string | undefined, to?: string): Promise<Pending> {
  const available = await conn.available();
  const lots: Lot[] = [];
  const notes: string[] = [];
  const read = async (register: string) => {
    if (!available.has(register)) return [];
    const rows = await toReport(conn, register, to);
    return rows.filter((r) => !org || key(r["Организация_Key"]) === normRef(org));
  };
  const services = await read(SERVICES);
  const goods = await read(GOODS);
  if (!available.has(SERVICES) && !available.has(GOODS))
    await requireEntity(conn, [SERVICES], "Регистр «Услуги к оформлению отчётов принципалу»");
  const keys = await readByRefs(
    conn,
    ITEM_KEYS,
    [...services, ...goods].map((r) => key(r["АналитикаУчетаНоменклатуры_Key"])),
    ["Ref_Key", "Номенклатура_Key"],
  );
  const itemOf = (r: ODataEntity) =>
    key(keys.get(key(r["АналитикаУчетаНоменклатуры_Key"]))?.["Номенклатура_Key"]);
  const cards = await readByRefs(conn, ITEMS, services.map(itemOf), ["Ref_Key", "Принципал", "Контрагент"]);
  for (const r of services) {
    const [quantity, amount] = [num(r["КоличествоBalance"]), num(r["СуммаВыручкиBalance"])];
    if (!quantity && !amount) continue;
    lots.push({
      kind: "services",
      principal: key(cards.get(itemOf(r))?.["Принципал"]),
      item: itemOf(r),
      quantity,
      amount,
      analytics: key(r["АналитикаУчетаНоменклатуры_Key"]),
      agreement: key(r["Соглашение_Key"]),
    });
  }
  const owners = await readByRefs(
    conn,
    STOCK_KINDS,
    goods.map((r) => key(r["ВидЗапасов_Key"])),
    ["Ref_Key", "ВладелецТовара", "Соглашение_Key"],
  );
  for (const r of goods) {
    const [quantity, amount] = [num(r["КоличествоBalance"]), num(r["СуммаВыручкиBalance"])];
    if (!quantity && !amount) continue;
    const owner = owners.get(key(r["ВидЗапасов_Key"]));
    lots.push({
      kind: "goods",
      principal: key(owner?.["ВладелецТовара"]),
      item: itemOf(r),
      quantity,
      amount,
      analytics: key(r["АналитикаУчетаНоменклатуры_Key"]),
      agreement: key(owner?.["Соглашение_Key"]),
    });
  }
  return { lots, notes };
}

async function refuseRetail(conn: Connection): Promise<void> {
  if (await unfRetail(conn))
    throw new InputError("В Рознице и УНФ отчёты комитентам коннектор не читает и не создаёт.");
}

async function pendingLots(conn: Connection, org: string | undefined, to?: string): Promise<Pending> {
  if (await tradeWriting(conn)) return tradePending(conn, org, to);
  if (await hasBpAgents(conn)) return bpPending(conn, org, to);
  await requireEntity(conn, [BP_REPORT], "Документ «Отчет комитенту»");
  throw new InputError(
    "В реализации этой базы нет таблицы «Агентские услуги»: комитентов в продажах не видно.",
  );
}

/** Комитент по ссылке на контрагента: сам контрагент (Бухгалтерия) или его партнёр (УТ). */
async function principalOf(conn: Connection, given: string) {
  const ref = refGuid(given);
  const trade = await tradeWriting(conn);
  const cp = [
    ...(
      await readByRefs(
        conn,
        COUNTERPARTIES,
        [ref],
        ["Ref_Key", "Description", "DeletionMark", ...(trade ? ["Партнер_Key"] : [])],
      )
    ).values(),
  ][0];
  if (!cp || cp["DeletionMark"] === true)
    throw new InputError(`Комитент ${given} не найден среди контрагентов или помечен на удаление.`);
  const partner = trade ? key(cp["Партнер_Key"]) : undefined;
  if (trade && !partner) throw new InputError(`У контрагента ${given} нет партнёра.`);
  return { ref: key(cp["Ref_Key"]), name: String(cp["Description"] ?? ""), partner };
}

async function getPending(
  conn: Connection,
  q: {
    organization?: string | undefined;
    principalRef?: string | undefined;
    to?: string | undefined;
    limit: number;
  },
): Promise<CallToolResult> {
  await refuseRetail(conn);
  const org = q.organization ? await resolveOrgRef(conn, q.organization) : undefined;
  const principal = q.principalRef ? await principalOf(conn, q.principalRef) : undefined;
  const { lots: all, notes } = await pendingLots(conn, org, q.to);
  const lots = principal ? all.filter((l) => l.principal === (principal.partner ?? principal.ref)) : all;
  const trade = await tradeWriting(conn);
  const names = new Map(
    [
      ...(await resolveNames(
        conn,
        trade ? PARTNERS : COUNTERPARTIES,
        lots.map((l) => l.principal),
      )),
    ].map(([r, n]) => [normRef(r), n]),
  );
  const groups = new Map<string, { lots: Lot[]; amount: number }>();
  for (const l of lots) {
    const g = groups.get(l.principal) ?? { lots: [], amount: 0 };
    g.lots.push(l);
    g.amount += cents(l.amount);
    groups.set(l.principal, g);
  }
  const principals = [...groups]
    .map(([ref, g]) => ({
      principal: names.get(ref) ?? (ref || "не указан"),
      ...(ref ? { principalRef: ref } : {}),
      amount: g.amount / 100,
      lines: g.lots.length,
      ...(g.lots.some((l) => l.sale)
        ? { oldestSale: g.lots.map((l) => dayOf(l.sale?.["Date"]) ?? "").sort()[0]! }
        : {}),
    }))
    .sort((a, b) => b.amount - a.amount);
  const rank = new Map(principals.map((p, i) => [p.principalRef ?? "", i]));
  const sorted = [...lots].sort(
    (a, b) => rank.get(a.principal)! - rank.get(b.principal)! || b.amount - a.amount,
  );
  const page = sorted.slice(0, q.limit);
  const items = new Map(
    [...(await resolveNames(conn, ITEMS, page.map((l) => l.item).filter(Boolean)))].map(([r, n]) => [
      normRef(r),
      n,
    ]),
  );
  if (lots.some((l) => l.amount < 0))
    notes.push("Есть отрицательные остатки (возвраты или отчёт больше продаж): проверьте их в 1С.");
  if (!lots.length) notes.push("Продаж без отчёта комитенту по этому отбору нет.");
  return ok({
    database: conn.cfg.name,
    ...(q.to ? { to: q.to } : {}),
    count: lots.length,
    totalAmount: lots.reduce((t, l) => t + cents(l.amount), 0) / 100,
    principals,
    ...(notes.length ? { note: notes.join(" ") } : {}),
    items: page.map((l) => ({
      kind: l.kind,
      principal: names.get(l.principal) ?? (l.principal || "не указан"),
      ...(l.item ? { item: items.get(l.item) ?? l.item, itemRef: l.item } : {}),
      ...(l.quantity ? { quantity: l.quantity } : {}),
      amount: l.amount,
      ...(l.sale
        ? {
            saleRef: String(l.sale["Ref_Key"]),
            saleNumber: String(l.sale["Number"] ?? "").trim(),
            saleDate: dayOf(l.sale["Date"]) ?? "",
            ...(l.partial ? { partial: true } : {}),
          }
        : {}),
      ...(l.agreement ? { agreementRef: l.agreement } : {}),
    })),
  });
}

// ─── Отчёт ───

interface ReportLine {
  saleRef: string;
  itemRef?: string | undefined;
  amount?: number | undefined;
  reward?: number | undefined;
}
interface ReportInput {
  organization?: string | undefined;
  principalRef: string;
  contractRef?: string | undefined;
  agreementRef?: string | undefined;
  from?: string | undefined;
  to?: string | undefined;
  date?: string | undefined;
  rewardPercent?: number | undefined;
  rewardAmount?: number | undefined;
  rewardServiceRef?: string | undefined;
  withholdReward: boolean;
  comment?: string | undefined;
  lines?: ReadonlyArray<ReportLine> | undefined;
}

/** Вознаграждение по строкам: процент — от каждой строки, сумма — пропорционально; округление расходится по строкам. */
export function splitReward(
  amounts: readonly number[],
  o: { percent?: number | undefined; amount?: number | undefined },
): number[] {
  if (o.amount === undefined) return amounts.map((a) => round2((a * (o.percent ?? 0)) / 100));
  // Нарастающим итогом: каждая строка отличается от своей доли не больше чем на копейку, сумма — точная.
  const total = amounts.reduce((t, a) => t + cents(a), 0);
  let [sum, given] = [0, 0];
  return amounts.map((a) => {
    sum += cents(a);
    const part = Math.round((cents(o.amount) * sum) / total) - given;
    given += part;
    return part / 100;
  });
}

async function createReport(conn: Connection, a: ReportInput, confirm: boolean): Promise<CallToolResult> {
  await refuseRetail(conn);
  if (a.rewardPercent !== undefined && a.rewardAmount !== undefined)
    refuse("Укажите одно из двух: rewardPercent или rewardAmount.");
  const org = await resolveOrgRef(conn, a.organization);
  const principal = await principalOf(conn, a.principalRef);
  const to = a.to ?? a.date?.slice(0, 10);
  const { lots: all } = await pendingLots(conn, org, to);
  let lots = all.filter(
    (l) =>
      l.principal === (principal.partner ?? principal.ref) &&
      (!a.contractRef || principal.partner || l.contract === normRef(refGuid(a.contractRef))) &&
      (!a.agreementRef || l.agreement === normRef(refGuid(a.agreementRef))) &&
      (!a.from || !l.sale || (dayOf(l.sale["Date"]) ?? "") >= a.from),
  );
  const notes: string[] = [];
  const negative = lots.filter((l) => l.amount <= 0);
  if (negative.length) {
    lots = lots.filter((l) => l.amount > 0);
    notes.push(`Не вошли строки с отрицательным остатком: ${negative.length}. Проверьте их в 1С.`);
  }
  if (!lots.length)
    refuse(
      `У «${principal.name}» нет продаж без отчёта${to ? ` на ${to}` : ""}: список — read.analytics.get_commission_pending.`,
    );
  if (a.lines) {
    if (principal.partner)
      refuse(
        "lines — только для Бухгалтерии: в Управлении торговлей и КА остаток «к оформлению» не делится по продажам.",
      );
    const own = a.lines.filter((l) => l.reward !== undefined).length;
    if (own && (own !== a.lines.length || a.rewardPercent !== undefined || a.rewardAmount !== undefined))
      refuse("reward указывают во всех строках lines сразу и без rewardPercent и rewardAmount.");
    // Каждая продажа — одной строкой: две части сверялись бы с одним и тем же остатком и вместе превысили бы его.
    const taken = new Set<Lot>();
    lots = a.lines.map((line, i) => {
      const lot = findLot(lots, line, i);
      if (taken.has(lot))
        refuse(`Строка ${i + 1}: эта продажа уже есть в lines — сложите суммы и укажите её один раз.`);
      taken.add(lot);
      return partOf(lot, line, i);
    });
  }
  if (lots.length > MAX_LINES)
    refuse(`Строк ${lots.length}, больше ${MAX_LINES}: сузьте период (to) или выберите продажи (lines).`);
  const draft = await openDraft(conn, org, principal);
  if (draft) notes.push(draft);
  return principal.partner
    ? tradeReport(
        conn,
        a,
        { org, principal: { ...principal, partner: principal.partner }, lots, notes },
        confirm,
      )
    : bpReport(conn, a, { org, principal, lots, notes }, confirm);
}

/** Непроведённый отчёт того же комитента: остаток он не уменьшает, и те же продажи попали бы в оба. */
async function openDraft(
  conn: Connection,
  org: string,
  principal: { ref: string },
): Promise<string | undefined> {
  const set = (await tradeWriting(conn)) ? TRADE_REPORT : BP_REPORT;
  if (!(await conn.available()).has(set)) return undefined;
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${set}${buildQuery({
      select: ["Ref_Key", "Number", "Date"],
      filter: and(
        "Posted eq false",
        "DeletionMark eq false",
        `Организация_Key eq ${odataGuid(org)}`,
        `Контрагент_Key eq ${odataGuid(principal.ref)}`,
      ),
      orderby: "Date desc",
      top: 1,
    })}`,
  );
  const d = value[0];
  return d
    ? `ВНИМАНИЕ: у этого комитента уже есть непроведённый отчёт № ${String(d["Number"]).trim()} от ${dayOf(d["Date"])}: в нём могут быть те же продажи. Проведите его или пометьте на удаление, прежде чем создавать новый.`
    : undefined;
}

/** Продажа, которую назвали в lines. */
function findLot(lots: readonly Lot[], line: ReportLine, i: number): Lot {
  const [sale, item] = [normRef(line.saleRef), line.itemRef && normRef(line.itemRef)];
  const found = lots.filter((l) => key(l.sale!["Ref_Key"]) === sale && (!item || l.item === item));
  const where = `Строка ${i + 1}`;
  if (!found.length) return refuse(`${where}: по этой продаже у комитента нечего отчитывать.`);
  if (found.length > 1)
    return refuse(
      `${where}: в продаже несколько услуг комитента без отчёта — укажите itemRef (или одинаковые строки не выбирайте по одной): ${found.map((l) => `${l.item} — ${l.amount}`).join(", ")}.`,
    );
  return found[0]!;
}

/** Вся продажа или часть (отчёт по мере оплаты покупателем). */
function partOf(lot: Lot, line: ReportLine, i: number): Lot {
  const where = `Строка ${i + 1}`;
  if (line.amount === undefined || cents(line.amount) === cents(lot.amount)) return lot;
  if (cents(line.amount) > cents(lot.amount))
    return refuse(`${where}: сумма ${line.amount} больше остатка ${lot.amount}.`);
  return { ...lot, amount: line.amount, quantity: 0, partial: true };
}

interface Built {
  org: string;
  principal: { ref: string; name: string; partner?: string | undefined };
  lots: Lot[];
  notes: string[];
}

const one = (values: readonly string[], what: string, param: string): string => {
  const distinct = [...new Set(values)];
  if (distinct.length > 1)
    refuse(`Продажи относятся к разным ${what}: ${distinct.join(", ")}. Отчёт — на одно, укажите ${param}.`);
  return distinct[0] ?? "";
};

async function bpReport(conn: Connection, a: ReportInput, b: Built, confirm: boolean) {
  const contract = one(
    b.lots.map((l) => l.contract ?? ""),
    "договорам",
    "contractRef",
  );
  // Счета, номенклатурная группа и услуга вознаграждения — как в последнем проведённом отчёте организации.
  const last = (
    await conn.client.getCollection<ODataEntity>(
      `${BP_REPORT}${buildQuery({ filter: and("Posted eq true", `Организация_Key eq ${odataGuid(b.org)}`), orderby: "Date desc", top: 1 })}`,
    )
  ).value[0];
  const service = a.rewardServiceRef
    ? normRef(refGuid(a.rewardServiceRef))
    : key(last?.["УслугаПоВознаграждению_Key"]);
  if (!service) refuse("Укажите rewardServiceRef — услугу, которой оформляется вознаграждение.");
  const ACCOUNTS = {
    СчетУчетаРасчетовСКонтрагентом_Key: "62.01",
    СчетУчетаРасчетовПоАвансам_Key: "76.09",
    СчетДоходов_Key: "90.01.1",
    СчетУчетаНДСПоРеализации_Key: "90.03",
  } as const;
  const accounts: Record<string, unknown> = {};
  const byCode = last ? new Map<string, string>() : await accountsByCode(conn, Object.values(ACCOUNTS));
  for (const [field, code] of Object.entries(ACCOUNTS))
    accounts[field] =
      key(last?.[field]) ||
      byCode.get(code) ||
      refuse(`Счёт ${code} не найден в плане счетов: первый отчёт комитенту оформите в 1С.`);
  const card = [
    ...(
      await readByRefs(conn, ITEMS, [service], ["Ref_Key", "Description", "НоменклатурнаяГруппа_Key"])
    ).values(),
  ][0];
  if (!card) return refuse(`Услуга вознаграждения ${service} не найдена.`);
  const group = key(last?.["Субконто"]) || key(card["НоменклатурнаяГруппа_Key"]);
  if (!group)
    refuse(
      `У услуги «${String(card["Description"])}» не заполнена номенклатурная группа: без неё нет аналитики счёта 90.01.`,
    );
  const contractCard = [
    ...(
      await readByRefs(conn, CONTRACTS, [contract], ["Ref_Key", "ПроцентКомиссионногоВознаграждения"])
    ).values(),
  ][0];
  const byLine = a.lines?.every((l) => l.reward !== undefined) ? a.lines.map((l) => l.reward!) : undefined;
  const given = a.rewardAmount !== undefined || !!byLine;
  const percent =
    a.rewardPercent ?? (!given ? num(contractCard?.["ПроцентКомиссионногоВознаграждения"]) : undefined);
  if (!given && a.rewardPercent === undefined) {
    if (!percent) refuse("Укажите вознаграждение: rewardPercent или rewardAmount (в договоре процента нет).");
    b.notes.push(`Вознаграждение ${percent}% — из договора с комитентом.`);
  }
  const rewards =
    byLine ??
    splitReward(
      b.lots.map((l) => l.amount),
      { percent, amount: a.rewardAmount },
    );
  const units = await readByRefs(
    conn,
    ITEMS,
    b.lots.map((l) => l.item),
    ["Ref_Key", "ЕдиницаИзмерения_Key"],
  );
  const total = b.lots.reduce((t, l) => t + cents(l.amount), 0) / 100;
  const reward = rewards.reduce((t, r) => t + cents(r), 0) / 100;
  const rows = b.lots.map((l, i) => ({
    LineNumber: i + 1,
    Номенклатура_Key: l.item,
    ...(key(units.get(l.item)?.["ЕдиницаИзмерения_Key"])
      ? { ЕдиницаИзмерения_Key: key(units.get(l.item)!["ЕдиницаИзмерения_Key"]) }
      : {}),
    Коэффициент: 1,
    // Количество — как в строке продажи: в рабочей базе его часто не заполняют.
    Количество: l.quantity,
    Цена:
      l.partial || l.sale!["СуммаВключаетНДС"] === false
        ? round2(l.amount / (l.quantity || 1))
        : num(l.row!["Цена"]),
    Сумма: l.amount,
    СтавкаНДС: l.row!["СтавкаНДС"],
    ...(l.row!["СуммаНДС"]
      ? { СуммаНДС: round2((num(l.row!["СуммаНДС"]) * cents(l.amount)) / gross(l.sale!, l.row!)) }
      : {}),
    СуммаВознаграждения: rewards[i],
    Покупатель_Key: key(l.sale!["Контрагент_Key"]),
    ДатаРеализации: `${dayOf(l.sale!["Date"])}T00:00:00`,
    ...(l.row!["Содержание"] ? { Содержание: l.row!["Содержание"] } : {}),
    ДокументРасчетов: key(l.sale!["Ref_Key"]),
    ДокументРасчетов_Type: `StandardODATA.${BP_SALE}`,
  }));
  const currency =
    key(last?.["ВалютаДокумента_Key"]) ||
    (await resolveCatalogItem(conn, ["Catalog_Валюты"], "Справочник «Валюты»", "643")).ref;
  const payload = {
    Date: await docDate(conn, a.date),
    Posted: false,
    ВидОперации: "ОтчетОПродажах",
    Организация_Key: b.org,
    Контрагент_Key: b.principal.ref,
    ДоговорКонтрагента_Key: contract,
    СпособРасчетаКомиссионногоВознаграждения: percent ? "ПроцентОтСуммыПродажи" : "НеРассчитывается",
    ...(percent ? { ПроцентКомиссионногоВознаграждения: percent } : {}),
    СтавкаНДСВознаграждения: String(last?.["СтавкаНДСВознаграждения"] || "БезНДС"),
    ...accounts,
    Субконто: group,
    Субконто_Type: "StandardODATA.Catalog_НоменклатурныеГруппы",
    УдержатьВознаграждение: a.withholdReward,
    УслугаПоВознаграждению_Key: service,
    ...(last?.["Содержание_УСН"] ? { Содержание_УСН: last["Содержание_УСН"] } : {}),
    ВалютаДокумента_Key: currency,
    КурсВзаиморасчетов: 1,
    КратностьВзаиморасчетов: "1",
    СуммаВключаетНДС: true,
    ВыписыватьСчетаФактурыСводно: true,
    СуммаДокумента: total,
    СуммаВознаграждения: reward,
    ...(a.comment ? { Комментарий: a.comment } : {}),
    Товары: rows,
  };
  b.notes.unshift(
    `Комитент «${b.principal.name}»: продаж ${rows.length} на ${total}, вознаграждение ${reward} (услуга «${String(card["Description"])}»), ${a.withholdReward ? "удерживается из его денег" : "не удерживается"}.`,
  );
  if (last)
    b.notes.push("Счета учёта и номенклатурная группа — как в последнем проведённом отчёте организации.");
  b.notes.push(
    "Таблица «Денежные средства» (когда покупатели заплатили) не заполняется: если она нужна, нажмите «Заполнить» в 1С.",
  );
  return createCore(conn, BP_REPORT, payload, confirm, b.notes, (created) =>
    cents(created["СуммаВознаграждения"]) === cents(reward)
      ? undefined
      : "1С сохранила другое вознаграждение. Проверьте документ, прежде чем проводить.",
  );
}

async function tradeReport(conn: Connection, a: ReportInput, b: Built, confirm: boolean) {
  await requireEntity(conn, [TRADE_REPORT], "Документ «Отчет комитенту»");
  if (b.lots.some((l) => l.kind === "goods"))
    refuse(
      "У комитента товары на комиссии: в строках такого отчёта 1С указывает покупателя и его счёт-фактуру (НДС комитента), а остаток «к оформлению» их не хранит. Создайте отчёт в 1С кнопкой «Заполнить»; что в него войдёт — read.analytics.get_commission_pending.",
    );
  const agreement = one(
    b.lots.map((l) => l.agreement ?? ""),
    "соглашениям",
    "agreementRef",
  );
  if (!agreement)
    refuse(
      "Продажа записана «к оформлению» без соглашения, такой отчёт 1С не проводит: заведите агентское соглашение, действующее с даты не позже продажи (write.catalog.create_agreement, agency=true), и перепроведите продажу.",
    );
  const contract = a.contractRef ? refGuid(a.contractRef) : undefined;
  const card = contract
    ? [
        ...(
          await readByRefs(conn, CONTRACTS, [contract], ["Ref_Key", "ПорядокРасчетов", "Контрагент_Key"])
        ).values(),
      ][0]
    : undefined;
  if (contract && key(card?.["Контрагент_Key"]) !== b.principal.ref)
    refuse(`Договор ${a.contractRef} — не этого комитента.`);
  if (a.rewardPercent === undefined && a.rewardAmount === undefined)
    refuse("Укажите вознаграждение: rewardPercent или rewardAmount (0 — без вознаграждения).");
  // «Не рассчитывается» стирает и сумму, и услугу вознаграждения: только когда его действительно нет.
  const none = !(a.rewardPercent || a.rewardAmount);
  const service = a.rewardServiceRef ? refGuid(a.rewardServiceRef) : undefined;
  if (!none && !service) refuse("Укажите rewardServiceRef — услугу, которой оформляется вознаграждение.");
  const noVat = (await resolveCatalogItem(conn, ["Catalog_СтавкиНДС"], "Ставка НДС", "Без НДС")).ref;
  const rewards = none
    ? b.lots.map(() => 0)
    : splitReward(
        b.lots.map((l) => l.amount),
        { percent: a.rewardPercent, amount: a.rewardAmount },
      );
  const reward = rewards.reduce((t, r) => t + cents(r), 0) / 100;
  const total = b.lots.reduce((t, l) => t + cents(l.amount), 0) / 100;
  const date = await docDate(conn, a.date);
  const day = date.slice(0, 10);
  const rows = b.lots.map((l, i) => {
    const price = l.quantity ? round2(l.amount / l.quantity) : l.amount;
    return {
      LineNumber: i + 1,
      Номенклатура_Key: l.item,
      Количество: l.quantity,
      КоличествоУпаковок: l.quantity,
      Цена: price,
      Сумма: l.amount,
      СтавкаНДС_Key: noVat,
      СуммаСНДС: l.amount,
      ЦенаПродажи: price,
      СуммаПродажи: l.amount,
      СуммаВознаграждения: rewards[i],
      // Без ключа из регистра «к оформлению» отчёт не находит продажу и не проводится.
      АналитикаУчетаНоменклатуры_Key: l.analytics,
    };
  });
  const payload = {
    Date: date,
    Posted: false,
    Организация_Key: b.org,
    Партнер_Key: b.principal.partner,
    Контрагент_Key: b.principal.ref,
    Соглашение_Key: agreement,
    ...(contract ? { Договор_Key: contract, ПорядокРасчетов: card?.["ПорядокРасчетов"] } : {}),
    Валюта_Key: (await resolveCatalogItem(conn, ["Catalog_Валюты"], "Справочник «Валюты»", "643")).ref,
    СуммаДокумента: total,
    НалогообложениеНДС: "ПродажаНеОблагаетсяНДС",
    ЦенаВключаетНДС: true,
    СпособРасчетаВознаграждения: none ? "НеРассчитывается" : "ПроизвольнаяСумма",
    ...(none
      ? {}
      : {
          СуммаВознаграждения: reward,
          СтавкаНДСВознаграждения_Key: noVat,
          // Отрицательное вознаграждение (комитенту доплачиваем) из его денег не удержать.
          УдержатьВознаграждение: a.withholdReward && reward > 0,
          Услуга_Key: service,
        }),
    НачалоПериода: `${a.from ?? `${day.slice(0, 7)}-01`}T00:00:00`,
    КонецПериода: `${a.to ?? day}T23:59:59`,
    ДатаПлатежа: `${day}T00:00:00`,
    ...(a.comment ? { Комментарий: a.comment } : {}),
    Товары: rows,
  };
  b.notes.unshift(
    `Комитент «${b.principal.name}»: строк ${rows.length} на ${total}, ${none ? "вознаграждение не рассчитывается" : `вознаграждение ${reward}, ${a.withholdReward ? "удерживается из его денег" : "не удерживается"}`}.`,
  );
  if (!contract)
    b.notes.push(
      "Договор не указан (contractRef): если расчёты с комитентом ведутся по договорам, 1С отчёт не проведёт.",
    );
  return createCore(conn, TRADE_REPORT, payload, confirm, b.notes, (created) =>
    cents(created["СуммаВознаграждения"]) === cents(reward) && (none || key(created["Услуга_Key"]))
      ? undefined
      : "1С не сохранила вознаграждение или его услугу. Проверьте документ, прежде чем проводить.",
  );
}

export async function tradeReportSet(conn: Connection): Promise<string | undefined> {
  return (await tradeWriting(conn)) && (await conn.available()).has(TRADE_REPORT) ? TRADE_REPORT : undefined;
}

/** Проведение отчёта в УТ и КА: регистр «к оформлению» уменьшился ровно на сумму отчёта. */
export async function verifyTradeReport(conn: Connection, entitySet: string, docRef: string, post: boolean) {
  if (entitySet !== TRADE_REPORT || !(await tradeReportSet(conn))) return undefined;
  const guid = refGuid(docRef);
  try {
    const available = await conn.available();
    const records: ODataEntity[] = [];
    for (const r of [SERVICES, GOODS])
      if (available.has(r)) records.push(...(await recordsOf(conn, r, entitySet, guid)));
    const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(${odataGuid(guid)})?$format=json`);
    const want = post
      ? ((doc["Товары"] as ODataEntity[] | undefined) ?? []).reduce((t, r) => t + cents(r["СуммаПродажи"]), 0)
      : 0;
    const got = records
      .filter((r) => r["RecordType"] === "Expense")
      .reduce((t, r) => t + cents(r["СуммаВыручки"]), 0);
    const matched = got === want && (post || !records.length);
    return {
      movementsVerified: matched,
      movements: { register: `${SERVICES}, ${GOODS}`, expected: want / 100, found: got / 100 },
      ...(matched
        ? {}
        : {
            verified: false,
            note: "Списано «к оформлению» не столько, сколько в отчёте. Проверьте документ в 1С.",
          }),
    };
  } catch (e) {
    return {
      movementsVerified: false,
      movementsNote: `Проведение выполнено, движения прочитать не удалось: ${e instanceof Error ? e.message : String(e)}`,
    };
  }
}

const dayField = z.string().regex(/^\d{4}-\d{2}-\d{2}$/, "дата — YYYY-MM-DD");

export function registerCommissionTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.analytics.get_commission_pending",
    {
      title: "Продано без отчёта комитенту",
      _meta: traits({ page: { list: "items", countIsTotal: true } }),
      description:
        "Чужие товары и агентские услуги, которые уже проданы, а отчёта комитенту (принципалу) ещё нет: по комитентам " +
        "(principals — сумма, число строк) и по строкам (items). Бухгалтерия — реализации с таблицей «Агентские услуги» " +
        "против «Отчётов комитенту», по ссылке строки отчёта на продажу; oldestSale — самая ранняя такая продажа, partial — часть уже в отчётах, сумма — остаток. " +
        "Управление торговлей, КА и ERP — остатки регистров «к оформлению»: kind=services — услуги принципалов, " +
        "goods — товары на комиссии. to — проданное по этот день и до сих пор не отчитанное. Оформить отчёт — write.sales.create_commission_report. " +
        "Долг перед комитентом по деньгам — get_partner_settlements (УТ) или get_reconciliation. В Рознице — отказ.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        principalRef: z.string().trim().min(1).optional().describe("Ref_Key контрагента-комитента"),
        to: dayField
          .optional()
          .describe("Продажи по этот день включительно, YYYY-MM-DD (по умолчанию — все)"),
        limit: z.number().int().positive().max(1000).default(200).describe("Сколько строк вернуть"),
      }),
      outputSchema: commissionPendingResultSchema,
    },
    ({ database, ...q }) =>
      guard("read.analytics.get_commission_pending", async () => getPending(ctx.db(database), q)),
  );

  server.registerTool(
    "write.sales.create_commission_report",
    {
      title: "Создать отчёт комитенту",
      _meta: traits({ write: "create" }),
      description:
        "Отчёт комитенту (принципалу) о продажах: строки собирает сам — всё, что у этого комитента продано без отчёта на " +
        "дату to (что войдёт, видно в предпросмотре; список — read.analytics.get_commission_pending). Вознаграждение — " +
        "процентом rewardPercent или суммой rewardAmount, НЕ выбирайте сами — уточните у пользователя; в Бухгалтерии без " +
        "них берётся процент из договора. По умолчанию удерживается из денег комитента. Бухгалтерия: «Отчет комитенту», " +
        "счета — как в последнем отчёте организации. Управление торговлей, КА, ERP: нужны соглашение у продаж и, если " +
        "расчёты по договорам, contractRef; только агентские услуги (товары на комиссии — отказ с причиной); после проведения сверяется списание «к оформлению». НЕПРОВЕДЁННЫЙ; провести — " +
        "post_document. Строки не правятся: ошибочный отчёт пометьте на удаление. dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        principalRef: z.string().trim().min(1).describe("Ref_Key контрагента-комитента"),
        contractRef: z
          .string()
          .trim()
          .min(1)
          .optional()
          .describe(
            "Ref_Key договора с комитентом (если их несколько; в УТ и КА — для расчётов по договорам)",
          ),
        agreementRef: z
          .string()
          .trim()
          .min(1)
          .optional()
          .describe("Управление торговлей: Ref_Key соглашения с комитентом (если их несколько)"),
        from: dayField
          .optional()
          .describe("Начало периода отчёта; в Бухгалтерии — только продажи с этого дня"),
        to: dayField.optional().describe("Продажи по этот день включительно (по умолчанию — дата отчёта)"),
        date: z.string().optional().describe("Дата отчёта YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        rewardPercent: z.number().min(0).max(100).optional().describe("Вознаграждение, % от продаж"),
        rewardAmount: z
          .number()
          .optional()
          .describe("Вознаграждение суммой; отрицательное — продали дешевле, чем должны комитенту"),
        rewardServiceRef: z
          .string()
          .trim()
          .min(1)
          .optional()
          .describe("Ref_Key услуги-вознаграждения (в Бухгалтерии по умолчанию — как в последнем отчёте)"),
        withholdReward: z.boolean().default(true).describe("Удержать вознаграждение из денег комитента"),
        lines: z
          .array(
            z.object({
              saleRef: z
                .string()
                .trim()
                .min(1)
                .describe("Ref_Key реализации (saleRef из get_commission_pending)"),
              itemRef: z
                .string()
                .trim()
                .min(1)
                .optional()
                .describe("Ref_Key услуги, если их в продаже несколько"),
              amount: z
                .number()
                .positive()
                .optional()
                .describe("Сумма, если отчитываетесь за часть (покупатель заплатил не всё)"),
              reward: z
                .number()
                .optional()
                .describe(
                  "Вознаграждение этой строки суммой: во всех строках сразу, вместо rewardPercent и rewardAmount",
                ),
            }),
          )
          .min(1)
          .optional()
          .describe("Бухгалтерия: только эти продажи и суммы; без параметра — всё, что без отчёта"),
        comment: z.string().optional().describe("Комментарий"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, confirm, ...a }) =>
      guard("write.sales.create_commission_report", async () => createReport(ctx.db(database), a, confirm)),
  );
}
