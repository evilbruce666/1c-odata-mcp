import { currencyField, currencySplit } from "../odata/doc-currency.js";
import { noteUnknownRef } from "../odata/known-ref.js";
import { outcomeUnknown } from "./write-core.js";
import { traits } from "./traits.js";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { num, readByRefs, resolveNames } from "../odata/accounting.js";
import { fetchAllForAggregation } from "../odata/aggregate.js";
import { fetchAll } from "../odata/pagination.js";
import { requireEntity } from "../odata/publication.js";
import { and, odataGuid, odataString, or, refGuid } from "../odata/query.js";
import { localToday, refOf } from "../odata/settlements-aging.js";
import { dayOf, normRef } from "../odata/supplier-orders.js";
import { createResultSchema, dealsResultSchema, patchResultSchema } from "../schemas/output.js";
import { writableHint } from "../config/env.js";
import { databaseField, guard, ok, withContent } from "./_shared.js";
import { confirmField, createCore } from "./write-core.js";

/**
 * Сделки с клиентами (CRM) в КА 2.6; в УТ 11 и ERP 2 объекты те же, но вживую не проверялись. Объекты появляются в
 * составе OData только после включения «Сделки с клиентами» и «Управление сделками» в 1С.
 *
 * Живая КА 2.6.3.50 (24.12.2026): текущий этап — строка регистра «Статистика сделок» с результатом «В работе», ключ
 * строки — этап и сделка. Сама КА при записи через OData первый этап не ставит и чужой этап не отвергает, а при закрытии
 * сделки закрывает её текущий этап. Возврат назад в форме 1С стирает строки более поздних этапов, а перескок ставит
 * пропущенным сегодняшние даты; коннектор назад не переводит и пропущенным этапам дат не придумывает.
 */
export const DEALS = "Catalog_СделкиСКлиентами";
const KINDS = "Catalog_ВидыСделокСКлиентами";
const STAGES = "Catalog_СостоянияПроцессов";
const HISTORY = "InformationRegister_СтатистикаСделокСКлиентами";
const LOSS_REASONS = "Catalog_ПричиныПроигрышаСделок";
const PARTNERS = "Catalog_Партнеры";
const COUNTERPARTIES = "Catalog_Контрагенты";
const AGREEMENTS = "Catalog_СоглашенияСКлиентами";
const USERS = "Catalog_Пользователи";
const ORDERS = "Document_ЗаказКлиента";
const FILES = "Catalog_СделкиСКлиентамиПрисоединенныеФайлы";
/** Только у этого вида сделки этап меняет человек; остальные ведёт бизнес-процесс 1С или этапов у них нет. */
const MANUAL_KIND = "СделкиСРучнымПереходомПоЭтапам";
const OPEN = "ВРаботе";
const WON = "Выиграна";
const LOST = "Проиграна";
const NO_DATE = "0001-01-01T00:00:00";

const DEAL_FIELDS = [
  "Ref_Key",
  "Code",
  "Description",
  "DeletionMark",
  "ВидСделки_Key",
  "ДатаНачала",
  "ДатаОкончания",
  "Закрыта",
  "Комментарий",
  "Ответственный_Key",
  "Партнер_Key",
  "ПотенциальнаяСуммаПродажи",
  "ПричинаПроигрышаСделки_Key",
  "Статус",
];
const STAGE_FIELDS = ["ЭтапПроцесса_Key", "Сделка_Key", "ДатаНачала", "ДатаОкончания", "Результат"];
const DEAL_CHUNK = 20;
const MAX_ORDERS = 100;
const DAY_MS = 86_400_000;

const refuse = (message: string): never => {
  throw new InputError(`${message} Ничего не записано.`);
};
/** Объект по ссылке не подходит — и в чтении, и в записи. */
const unfit = (message: string): never => {
  throw new InputError(message);
};
const key = (v: unknown): string => normRef(refOf(v) ?? "");
const daysBetween = (from: string, to: string): number =>
  Math.max(0, Math.round((Date.parse(to) - Date.parse(from)) / DAY_MS));

async function requireDeals(conn: Connection): Promise<void> {
  const available = await conn.available();
  // Партнёров нет ни в Бухгалтерии, ни в Рознице: совет включить сделки там был бы неверным.
  if (!available.has(PARTNERS) && !available.has(DEALS))
    unfit(
      "Сделки с клиентами (CRM) есть в Комплексной автоматизации, Управлении торговлей и ERP; в этой базе их нет. " +
        "Документы по клиенту — read.counterparty.get_customer_history.",
    );
  const hint = " — включите в 1С «Сделки с клиентами» и «Управление сделками» (CRM и маркетинг)";
  await requireEntity(conn, [DEALS], `Справочник «Сделки с клиентами»${hint}`);
}

// ─── Виды сделок и этапы ───

interface Kind {
  ref: string;
  name: string;
  manual: boolean;
  /** Этапы в порядке прохождения. */
  stages: Array<{ ref: string; name: string }>;
}

async function readKinds(conn: Connection, refs?: readonly string[]): Promise<Map<string, Kind>> {
  await requireEntity(conn, [KINDS], "Справочник «Виды сделок с клиентами»");
  const select = ["Ref_Key", "Description", "DeletionMark", "ТипСделки", "ЭтапыСделкиПоПродаже"];
  const rows = refs
    ? [...(await readByRefs(conn, KINDS, refs, select)).values()]
    : (await fetchAll<ODataEntity>(conn.client, KINDS, { select, filter: "DeletionMark eq false" }, 100, 500))
        .rows;
  const stagesOf = (r: ODataEntity) =>
    [...((r["ЭтапыСделкиПоПродаже"] as ODataEntity[] | undefined) ?? [])]
      .sort((a, b) => Number(a["LineNumber"]) - Number(b["LineNumber"]))
      .map((s) => key(s["ЭтапПроцессаПродажи_Key"]))
      .filter(Boolean);
  const names = await stageNames(conn, rows.flatMap(stagesOf));
  return new Map(
    rows.map((r) => [
      key(r["Ref_Key"]),
      {
        ref: key(r["Ref_Key"]),
        name: String(r["Description"] ?? ""),
        manual: r["ТипСделки"] === MANUAL_KIND,
        stages: stagesOf(r).map((ref) => ({ ref, name: names.get(ref) ?? ref })),
      },
    ]),
  );
}

const namesBy = async (conn: Connection, set: string, refs: Iterable<string>) =>
  new Map([...(await resolveNames(conn, set, refs))].map(([ref, name]) => [normRef(ref), name]));
const stageNames = (conn: Connection, refs: Iterable<string>) => namesBy(conn, STAGES, refs);

/** Один элемент по ссылке или точному названию; не найден или найдено несколько — отказ со списком. */
function choose<T extends { ref: string; name: string }>(all: readonly T[], asked: string, what: string): T {
  const wanted = asked.trim().toLowerCase();
  const found = all.filter((x) => x.ref === normRef(asked) || x.name.trim().toLowerCase() === wanted);
  if (found.length === 1) return found[0]!;
  const list = all.map((x) => `«${x.name}» (${x.ref})`).join(", ") || "нет ни одного";
  return refuse(
    found.length
      ? `${what} «${asked}»: таких несколько, укажите Ref_Key. Есть: ${list}.`
      : `${what} «${asked}» не найден. Есть: ${list}.`,
  );
}

// ─── Чтение сделок ───

interface StageRow {
  deal: string;
  stage: string;
  from?: string | undefined;
  to?: string | undefined;
  result: string;
}
const stageRow = (r: ODataEntity): StageRow => ({
  deal: key(r["Сделка_Key"]),
  stage: key(r["ЭтапПроцесса_Key"]),
  from: dayOf(r["ДатаНачала"]),
  to: dayOf(r["ДатаОкончания"]),
  result: String(r["Результат"] ?? ""),
});

/** Строки этапов сделок по их ссылкам. */
async function readHistory(conn: Connection, deals: readonly string[]): Promise<Map<string, StageRow[]>> {
  await requireEntity(conn, [HISTORY], "Регистр сведений «Статистика сделок с клиентами»");
  const out = new Map<string, StageRow[]>(deals.map((d) => [d, []]));
  for (let i = 0; i < deals.length; i += DEAL_CHUNK) {
    const chunk = deals.slice(i, i + DEAL_CHUNK);
    const { rows } = await fetchAllForAggregation(conn, HISTORY, {
      select: STAGE_FIELDS,
      filter: or(...chunk.map((d) => `Сделка_Key eq ${odataGuid(d)}`)),
    });
    for (const r of rows.map(stageRow)) out.get(r.deal)?.push(r);
  }
  return out;
}

const order = (kind: Kind | undefined, stage: string): number =>
  kind?.stages.findIndex((s) => s.ref === stage) ?? -1;
/** Этапы по порядку вида сделки; этап, которого в виде уже нет, — по дате. */
const sorted = (rows: readonly StageRow[], kind: Kind | undefined): StageRow[] =>
  [...rows].sort(
    (a, b) => order(kind, a.stage) - order(kind, b.stage) || (a.from ?? "").localeCompare(b.from ?? ""),
  );
/** Текущий этап: «в работе», самый дальний; у закрытой сделки — последний пройденный. */
const currentStage = (rows: readonly StageRow[], kind: Kind | undefined): StageRow | undefined => {
  const all = sorted(rows, kind);
  return all.filter((r) => r.result === OPEN).at(-1) ?? all.at(-1);
};

/** Партнёр по ссылке на партнёра или контрагента: сделки ведутся по партнёру. */
async function partnerByRef(conn: Connection, given: string): Promise<{ ref: string; name: string }> {
  const ref = refGuid(given);
  const fields = ["Ref_Key", "Description", "DeletionMark"];
  const partner = [...(await readByRefs(conn, PARTNERS, [ref], fields)).values()][0];
  if (partner) {
    if (partner["DeletionMark"] === true) unfit(`Партнёр ${given} помечен на удаление.`);
    return { ref: key(partner["Ref_Key"]), name: String(partner["Description"] ?? "") };
  }
  const cp = [...(await readByRefs(conn, COUNTERPARTIES, [ref], ["Ref_Key", "Партнер_Key"])).values()][0];
  const own = cp && key(cp["Партнер_Key"]);
  if (!own) return unfit(`Клиент ${given} не найден ни среди партнёров, ни среди контрагентов.`);
  return { ref: own, name: (await namesBy(conn, PARTNERS, [own])).get(own) ?? own };
}

async function readDeal(conn: Connection, given: string): Promise<ODataEntity> {
  await requireDeals(conn);
  const deal = [...(await readByRefs(conn, DEALS, [refGuid(given)], DEAL_FIELDS)).values()][0];
  if (!deal) return unfit(`Сделка ${given} не найдена.`);
  if (deal["DeletionMark"] === true) unfit(`Сделка ${given} помечена на удаление.`);
  return deal;
}

/** Сделка для документа (dealRef в заказе): существует, не закрыта, того же партнёра. */
export async function dealForDocument(conn: Connection, dealRef: string, partner: string): Promise<string> {
  const deal = await readDeal(conn, dealRef);
  if (deal["Закрыта"] === true) refuse(`Сделка «${String(deal["Description"])}» закрыта.`);
  if (key(deal["Партнер_Key"]) !== normRef(partner))
    refuse(`Сделка «${String(deal["Description"])}» — другого клиента, чем контрагент документа.`);
  return key(deal["Ref_Key"]);
}

interface DealsQuery {
  dealRef?: string | undefined;
  customerRef?: string | undefined;
  status: "open" | "won" | "lost" | "all";
  stage?: string | undefined;
  managerRef?: string | undefined;
  minDaysOnStage?: number | undefined;
  limit: number;
}
const STATUS = { open: OPEN, won: WON, lost: LOST } as const;
const STATUS_NAME: Record<string, string> = { [OPEN]: "open", [WON]: "won", [LOST]: "lost" };

async function getDeals(conn: Connection, q: DealsQuery): Promise<CallToolResult> {
  await requireDeals(conn);
  const today = localToday();
  const customer = q.customerRef ? await partnerByRef(conn, q.customerRef) : undefined;
  const found = q.dealRef
    ? [await readDeal(conn, q.dealRef)]
    : (
        await fetchAllForAggregation(conn, DEALS, {
          select: DEAL_FIELDS,
          filter: and(
            "DeletionMark eq false",
            q.status === "all" ? undefined : `Статус eq ${odataString(STATUS[q.status])}`,
            customer ? `Партнер_Key eq ${odataGuid(customer.ref)}` : undefined,
            q.managerRef ? `Ответственный_Key eq ${odataGuid(refGuid(q.managerRef))}` : undefined,
          ),
        })
      ).rows;
  if (!found.length) await noteUnknownRef(conn, "user", q.managerRef);
  const kinds = await readKinds(conn, [...new Set(found.map((d) => key(d["ВидСделки_Key"])))]);
  const history = await readHistory(
    conn,
    found.map((d) => key(d["Ref_Key"])),
  );
  const wanted = q.stage?.trim().toLowerCase();
  // Этап, исключённый из вида сделки, остаётся в истории: его название читаем отдельно.
  const known = new Map([...kinds.values()].flatMap((k) => k.stages.map((s) => [s.ref, s.name] as const)));
  const extra = [...history.values()].flat().flatMap((r) => (known.has(r.stage) ? [] : [r.stage]));
  for (const [ref, name] of await stageNames(conn, extra)) known.set(ref, name);

  const deals = found
    .map((d) => {
      const kind = kinds.get(key(d["ВидСделки_Key"]));
      const now = currentStage(history.get(key(d["Ref_Key"])) ?? [], kind);
      const days = now?.from ? daysBetween(now.from, now.to ?? today) : undefined;
      return { d, kind, now, days, stage: now ? (known.get(now.stage) ?? now.stage) : undefined };
    })
    .filter((x) => !wanted || x.now?.stage === normRef(q.stage!) || x.stage?.trim().toLowerCase() === wanted)
    .filter((x) => q.minDaysOnStage === undefined || (x.days ?? 0) >= q.minDaysOnStage)
    // Дольше всех без движения — первыми.
    .sort((a, b) => (b.days ?? 0) - (a.days ?? 0) || String(a.d["Code"]).localeCompare(String(b.d["Code"])));

  const page = deals.slice(0, q.limit);
  const customers = await namesBy(conn, PARTNERS, page.map((x) => key(x.d["Партнер_Key"])).filter(Boolean));
  const managers = await namesBy(conn, USERS, page.map((x) => key(x.d["Ответственный_Key"])).filter(Boolean));
  const reasons = await namesBy(
    conn,
    LOSS_REASONS,
    page.map((x) => key(x.d["ПричинаПроигрышаСделки_Key"])).filter(Boolean),
  );
  const items = page.map(({ d, kind, now, days, stage }) => {
    const [customerRef, managerRef, reason] = [
      key(d["Партнер_Key"]),
      key(d["Ответственный_Key"]),
      key(d["ПричинаПроигрышаСделки_Key"]),
    ];
    const status = String(d["Статус"] ?? "");
    return {
      ref: String(d["Ref_Key"]),
      code: String(d["Code"] ?? ""),
      name: String(d["Description"] ?? ""),
      ...(customerRef ? { customer: customers.get(customerRef) ?? customerRef, customerRef } : {}),
      ...(kind ? { kind: kind.name } : {}),
      status: STATUS_NAME[status] ?? status,
      ...(now ? { stage, stageRef: now.stage } : {}),
      ...(now?.from ? { stageSince: now.from, daysOnStage: days } : {}),
      amount: num(d["ПотенциальнаяСуммаПродажи"]),
      ...(managerRef ? { manager: managers.get(managerRef) ?? managerRef, managerRef } : {}),
      ...(dayOf(d["ДатаНачала"]) ? { startDate: dayOf(d["ДатаНачала"]) } : {}),
      ...(dayOf(d["ДатаОкончания"]) ? { endDate: dayOf(d["ДатаОкончания"]) } : {}),
      ...(reason ? { lossReason: reasons.get(reason) ?? reason } : {}),
      ...(d["Комментарий"] ? { comment: String(d["Комментарий"]) } : {}),
    };
  });

  const byStage = new Map<string, { stage: string; count: number; amount: number; at: number }>();
  for (const { d, kind, now, stage } of deals) {
    if (d["Статус"] !== OPEN) continue;
    const name = stage ?? "этап не задан";
    const s = byStage.get(name) ?? {
      stage: name,
      count: 0,
      amount: 0,
      at: now ? order(kind, now.stage) : -1,
    };
    s.count++;
    s.amount = Math.round((s.amount + num(d["ПотенциальнаяСуммаПродажи"])) * 100) / 100;
    byStage.set(name, s);
  }
  const notes: string[] = [];
  let detail: Record<string, unknown> = {};
  if (q.dealRef && deals[0]) {
    const { d, kind } = deals[0];
    const rows = sorted(history.get(key(d["Ref_Key"])) ?? [], kind);
    const passed = new Set(rows.map((r) => r.stage));
    detail = {
      history: rows.map((r) => ({
        stage: known.get(r.stage) ?? r.stage,
        stageRef: r.stage,
        ...(r.from ? { from: r.from } : {}),
        ...(r.to ? { to: r.to } : {}),
        ...(r.from ? { days: daysBetween(r.from, r.to ?? today) } : {}),
        result: STATUS_NAME[r.result] ?? r.result,
      })),
      nextStages: d["Закрыта"] === true ? [] : (kind?.stages.filter((s) => !passed.has(s.ref)) ?? []),
    };
    detail["files"] = await dealFiles(conn, key(d["Ref_Key"]));
    if (kind && !kind.manual)
      notes.push("Этапы сделки этого вида ведёт сама 1С: сменить этап коннектором нельзя.");
  }
  if (q.dealRef || customer)
    detail = {
      ...detail,
      ...(await customerOrders(
        conn,
        q.dealRef
          ? `Сделка_Key eq ${odataGuid(refGuid(q.dealRef))}`
          : `Партнер_Key eq ${odataGuid(customer!.ref)}`,
        notes,
      )),
    };
  if (!deals.length) notes.push("По заданному отбору сделок нет.");
  return ok({
    database: conn.cfg.name,
    today,
    count: deals.length,
    totalAmount: Math.round(deals.reduce((t, x) => t + num(x.d["ПотенциальнаяСуммаПродажи"]), 0) * 100) / 100,
    ...(customer ? { customer: customer.name, customerRef: customer.ref } : {}),
    byStage: [...byStage.values()].sort((a, b) => a.at - b.at).map(({ at: _at, ...s }) => s),
    ...detail,
    ...(notes.length ? { note: notes.join(" ") } : {}),
    items,
  });
}

/** Файлы сделки: только названия — содержимое в OData двоичное, открывают его в 1С. */
async function dealFiles(conn: Connection, deal: string) {
  if (!(await conn.available()).has(FILES)) return [];
  const fields = new Set((await conn.getMetadata()).entities.get(FILES)?.properties.map((p) => p.name) ?? []);
  const { rows } = await fetchAll<ODataEntity>(
    conn.client,
    FILES,
    {
      select: [
        "Ref_Key",
        "Description",
        ...["Расширение", "ДатаСоздания", "Размер"].filter((f) => fields.has(f)),
      ],
      filter: and("DeletionMark eq false", `ВладелецФайла_Key eq ${odataGuid(deal)}`),
    },
    MAX_ORDERS,
    MAX_ORDERS,
  );
  return rows.map((r) => ({
    name: `${String(r["Description"] ?? "")}${r["Расширение"] ? `.${String(r["Расширение"])}` : ""}`,
    ...(dayOf(r["ДатаСоздания"]) ? { date: dayOf(r["ДатаСоздания"]) } : {}),
  }));
}

/** Заказы сделки или клиента: новые первыми, помеченные не входят, непроведённые в сумму не входят. */
async function customerOrders(conn: Connection, filter: string, notes: string[]) {
  const fields = (await conn.getMetadata()).entities.get(ORDERS)?.properties ?? [];
  if (!fields.some((p) => p.name === "Сделка_Key")) {
    notes.push("Заказы не показаны: «Заказ клиента» не опубликован или в нём нет сделки.");
    return {};
  }
  const currency = currencyField(new Set(fields.map((p) => p.name)));
  const { rows, truncated } = await fetchAll<ODataEntity>(
    conn.client,
    ORDERS,
    {
      select: [
        "Ref_Key",
        "Number",
        "Date",
        "Posted",
        "СуммаДокумента",
        "Статус",
        "Сделка_Key",
        ...(currency ? [currency] : []),
      ],
      filter: and("DeletionMark eq false", filter),
      orderby: "Date desc",
    },
    MAX_ORDERS,
    MAX_ORDERS,
  );
  if (truncated) notes.push(`Показаны последние ${MAX_ORDERS} заказов, итог — только по ним.`);
  const currencyOf = (r: ODataEntity) => (currency ? r[currency] : undefined);
  const split = await currencySplit(conn, rows.map(currencyOf));
  let total = 0;
  for (const r of rows) {
    const cents = Math.round(num(r["СуммаДокумента"]) * 100);
    if (r["Posted"] === true && split.main(currencyOf(r), { cents, isIn: true })) total += cents;
  }
  const mixed = split.note();
  if (mixed) notes.push(mixed);
  return {
    ordersAmount: total / 100,
    ...split.extra(true),
    orders: rows.map((r) => ({
      ref: String(r["Ref_Key"]),
      number: String(r["Number"] ?? "").trim(),
      date: dayOf(r["Date"]) ?? "",
      posted: r["Posted"] === true,
      status: String(r["Статус"] ?? ""),
      amount: num(r["СуммаДокумента"]),
      ...(split.label(currencyOf(r)) ? { currency: split.label(currencyOf(r)) } : {}),
      ...(key(r["Сделка_Key"]) ? { dealRef: key(r["Сделка_Key"]) } : {}),
    })),
  };
}

// ─── Запись ───

const recordPath = (stage: string, deal: string): string =>
  `${HISTORY}(ЭтапПроцесса_Key=${odataGuid(stage)}, Сделка_Key=${odataGuid(deal)})?$format=json`;

/** Открывает этап; сумма и ответственный — как в карточке, так их записывает и форма 1С. */
const openStage = (conn: Connection, deal: Record<string, unknown>, stage: string, date: string) =>
  conn.client.request(`${HISTORY}?$format=json`, "POST", {
    ЭтапПроцесса_Key: stage,
    Сделка_Key: key(deal["Ref_Key"]),
    ДатаНачала: `${date}T00:00:00`,
    ДатаОкончания: NO_DATE,
    Продолжительность: "0",
    Потенциал: num(deal["ПотенциальнаяСуммаПродажи"]),
    Результат: OPEN,
    ...(key(deal["Ответственный_Key"]) ? { Ответственный_Key: key(deal["Ответственный_Key"]) } : {}),
  });

interface CreateDeal {
  name: string;
  customerRef: string;
  kind?: string | undefined;
  agreementRef?: string | undefined;
  managerRef?: string | undefined;
  amount?: number | undefined;
  comment?: string | undefined;
  confirm: boolean;
}

async function createDeal(conn: Connection, a: CreateDeal): Promise<CallToolResult> {
  await requireDeals(conn);
  await requireEntity(conn, [HISTORY], "Регистр сведений «Статистика сделок с клиентами»");
  const customer = await partnerByRef(conn, a.customerRef);
  const kinds = [...(await readKinds(conn)).values()];
  const kind =
    a.kind === undefined && kinds.length === 1
      ? kinds[0]!
      : a.kind === undefined
        ? refuse(
            `Укажите kind — вид сделки. Есть: ${kinds.map((k) => `«${k.name}»`).join(", ") || "ни одного"}.`,
          )
        : choose(kinds, a.kind, "Вид сделки");
  if (!kind.manual)
    refuse(
      `Этапы вида «${kind.name}» ведёт сама 1С (бизнес-процесс): такую сделку создайте в 1С. Коннектор создаёт сделки с ручным переходом по этапам.`,
    );
  if (!kind.stages.length) refuse(`У вида сделки «${kind.name}» нет этапов: заполните их в 1С.`);
  const agreement = a.agreementRef
    ? [
        ...(
          await readByRefs(conn, AGREEMENTS, [refGuid(a.agreementRef)], ["Ref_Key", "Партнер_Key"])
        ).values(),
      ][0]
    : undefined;
  if (a.agreementRef && !agreement) refuse(`Соглашение ${a.agreementRef} не найдено.`);
  // Типовое соглашение партнёра не имеет и подходит всем.
  if (agreement && key(agreement["Партнер_Key"]) && key(agreement["Партнер_Key"]) !== customer.ref)
    refuse(`Соглашение ${a.agreementRef} — другого клиента.`);
  if (a.managerRef && !(await namesBy(conn, USERS, [refGuid(a.managerRef)])).size)
    refuse(`Пользователь ${a.managerRef} не найден: список — read.catalog.list_users.`);

  const first = kind.stages[0]!;
  const name = a.name.trim();
  const notes = [
    `Клиент: «${customer.name}». Вид сделки: «${kind.name}». Первый этап: «${first.name}», с сегодняшнего дня.`,
    ...(a.managerRef
      ? []
      : ["managerRef не указан: ответственным 1С поставит пользователя, под которым работает коннектор."]),
  ];
  if (!a.confirm) {
    const { rows } = await fetchAll<ODataEntity>(
      conn.client,
      DEALS,
      {
        select: ["Ref_Key", "Code"],
        filter: and(
          "DeletionMark eq false",
          "Закрыта eq false",
          `Партнер_Key eq ${odataGuid(customer.ref)}`,
          `Description eq ${odataString(name)}`,
        ),
      },
      1,
      1,
    );
    if (rows[0])
      notes.push(
        `ВНИМАНИЕ: у клиента уже есть открытая сделка с таким названием — ${String(rows[0]["Code"])} (${String(rows[0]["Ref_Key"])}).`,
      );
  }
  const payload: Record<string, unknown> = {
    Description: name,
    Партнер_Key: customer.ref,
    ВидСделки_Key: kind.ref,
    Статус: OPEN,
    Закрыта: false,
    ДатаНачала: `${localToday()}T00:00:00`,
    ...(agreement ? { СоглашениеСКлиентом_Key: key(agreement["Ref_Key"]) } : {}),
    ...(a.managerRef ? { Ответственный_Key: refGuid(a.managerRef) } : {}),
    ...(a.amount === undefined ? {} : { ПотенциальнаяСуммаПродажи: a.amount }),
    ...(a.comment?.trim() ? { Комментарий: a.comment.trim() } : {}),
  };
  const result = await createCore(conn, DEALS, payload, a.confirm, notes, () => undefined);
  if (!a.confirm || result.isError) return result;
  // Второй шаг: сама КА первый этап через OData не ставит. Повтор подтверждения доделывает его, а не создаёт сделку.
  const sc = result.structuredContent as Record<string, unknown>;
  const ref = key(sc["ref"]);
  try {
    if (!(await readHistory(conn, [ref])).get(ref)!.length)
      await openStage(conn, { ...payload, Ref_Key: ref }, first.ref, localToday());
    return withContent(result, { ...sc, stage: first.name });
  } catch (e) {
    return withContent(result, {
      ...sc,
      notes: [
        ...((sc["notes"] as string[] | undefined) ?? []),
        `Сделка создана, но первый этап ${outcomeUnknown(e) ? "не подтверждён" : "не записан"} (${e instanceof Error ? e.message : String(e)}). ` +
          `Повторите подтверждение с тем же operationId или поставьте его: write.crm.move_deal, stage «${first.name}».`,
      ],
    });
  }
}

interface UpdateDeal {
  dealRef: string;
  name?: string | undefined;
  amount?: number | undefined;
  probability?: number | undefined;
  managerRef?: string | undefined;
  comment?: string | undefined;
  confirm: boolean;
}

/** Поля карточки открытой сделки. Клиент, вид и статус здесь не меняются: от них зависят этапы и заказы. */
async function updateDeal(conn: Connection, a: UpdateDeal): Promise<CallToolResult> {
  const deal = await readDeal(conn, a.dealRef);
  const title = `«${String(deal["Description"])}»`;
  if (deal["Закрыта"] === true) refuse(`Сделка ${title} закрыта.`);
  if (a.managerRef && !(await namesBy(conn, USERS, [refGuid(a.managerRef)])).size)
    refuse(`Пользователь ${a.managerRef} не найден: список — read.catalog.list_users.`);
  const fields = {
    ...(a.name === undefined ? {} : { Description: a.name.trim() }),
    ...(a.amount === undefined ? {} : { ПотенциальнаяСуммаПродажи: a.amount }),
    ...(a.probability === undefined ? {} : { ВероятностьУспешногоЗавершения: a.probability }),
    ...(a.managerRef === undefined ? {} : { Ответственный_Key: refGuid(a.managerRef).toLowerCase() }),
    ...(a.comment === undefined ? {} : { Комментарий: a.comment.trim() }),
  };
  if (!Object.keys(fields).length)
    refuse("Укажите, что изменить: name, amount, probability, managerRef или comment.");
  const ref = key(deal["Ref_Key"]);
  const notes = [`Сделка ${title}: меняются поля ${Object.keys(fields).join(", ")}.`];
  if (!a.confirm) return preview(conn, DEALS, ref, fields, notes);
  await conn.client.patch(`${DEALS}(${odataGuid(ref)})?$format=json`, fields);
  const saved = await conn.client.getEntity<ODataEntity>(`${DEALS}(${odataGuid(ref)})?$format=json`);
  const lost = Object.entries(fields)
    .filter(([k, v]) => String(saved[k]) !== String(v))
    .map(([k]) => k);
  return ok({
    updated: true,
    verified: !lost.length,
    database: conn.cfg.name,
    entitySet: DEALS,
    ref,
    ...(lost.length ? { readbackNote: `1С не сохранила: ${lost.join(", ")}. Проверьте сделку в 1С.` } : {}),
    notes,
  });
}

interface MoveDeal {
  dealRef: string;
  stage?: string | undefined;
  close?: "won" | "lost" | undefined;
  lossReason?: string | undefined;
  date?: string | undefined;
  confirm: boolean;
}

async function moveDeal(conn: Connection, a: MoveDeal): Promise<CallToolResult> {
  await requireDeals(conn);
  if ((a.stage === undefined) === (a.close === undefined))
    refuse("Укажите одно из двух: stage — новый этап или close — закрыть сделку (won, lost).");
  if (a.lossReason && a.close !== "lost") refuse("lossReason — только вместе с close=lost.");
  const deal = await readDeal(conn, a.dealRef);
  const title = `«${String(deal["Description"])}»`;
  const ref = key(deal["Ref_Key"]);
  const today = localToday();
  const date = a.date ?? today;
  if (date > today) refuse(`Дата ${date} ещё не наступила.`);
  return a.close
    ? closeDeal(conn, deal, title, ref, date, a.close, a)
    : changeStage(conn, deal, title, ref, date, a.stage!, a.confirm);
}

const preview = (
  conn: Connection,
  set: string,
  ref: string,
  fields: Record<string, unknown>,
  notes: string[],
) =>
  ok({
    dryRun: true,
    database: conn.cfg.name,
    writableBase: conn.cfg.writable,
    willPatch: set,
    ref,
    fields,
    notes,
    note: conn.cfg.writable
      ? "Предпросмотр. Чтобы записать, повторите вызов с confirm=true."
      : `Предпросмотр. ВНИМАНИЕ: запись в базу "${conn.cfg.name}" сейчас запрещена — включите ${writableHint(conn.cfg)} (и READ_ONLY=false).`,
  });

async function changeStage(
  conn: Connection,
  deal: ODataEntity,
  title: string,
  ref: string,
  date: string,
  asked: string,
  confirm: boolean,
): Promise<CallToolResult> {
  if (deal["Закрыта"] === true) refuse(`Сделка ${title} закрыта, этап не сменить.`);
  const kind = (await readKinds(conn, [key(deal["ВидСделки_Key"])])).get(key(deal["ВидСделки_Key"]));
  if (!kind) return refuse(`У сделки ${title} не задан вид: этапов у неё нет.`);
  if (!kind.manual)
    refuse(`Этапы сделок вида «${kind.name}» ведёт сама 1С: сменить этап коннектором нельзя.`);
  const target = choose(kind.stages, asked, "Этап");
  const rows = (await readHistory(conn, [ref])).get(ref)!;
  const at = order(kind, target.ref);
  const nameOf = (stage: string) => kind.stages.find((s) => s.ref === stage)?.name ?? stage;
  const own = rows.find((r) => r.stage === target.ref);
  // Открытых строк больше одной, если прошлая запись оборвалась между двумя шагами: этот вызов её доделает.
  const stale = rows.filter((r) => r.result === OPEN && r.stage !== target.ref);
  const current = currentStage(rows, kind);
  const already = own?.result === OPEN;
  if (!already) {
    if (own || (current && order(kind, current.stage) > at))
      refuse(
        `Сделка ${title} сейчас на этапе «${nameOf(current!.stage)}», а этап «${target.name}» уже позади. Назад коннектор не переводит: 1С при возврате стирает даты более поздних этапов. Если это нужно, верните этап в карточке сделки в 1С.`,
      );
  } else if (stale.some((r) => order(kind, r.stage) > at))
    refuse(`У сделки ${title} открыто несколько этапов сразу: исправьте в карточке сделки в 1С.`);
  if (already && !stale.length)
    return ok({
      updated: true,
      verified: true,
      database: conn.cfg.name,
      ref,
      stage: target.name,
      notes: ["Сделка уже на этом этапе, ничего не изменилось."],
    });
  const started = already ? (own!.from ?? date) : date;
  const early = stale.find((r) => r.from && r.from > started);
  if (early) refuse(`Дата ${started} раньше начала этапа «${nameOf(early.stage)}» (${early.from}).`);

  const from = current ? order(kind, current.stage) : -1;
  const skipped = already ? [] : kind.stages.slice(from + 1, at).map((s) => `«${s.name}»`);
  const notes = [
    `Сделка ${title}: ${stale.length ? `${stale.map((r) => `«${nameOf(r.stage)}»`).join(", ")} → ` : ""}«${target.name}», ${started}.`,
    ...(skipped.length
      ? [`Пропущены этапы: ${skipped.join(", ")}. В истории их не будет, дат им коннектор не ставит.`]
      : []),
  ];
  if (!confirm)
    return preview(conn, HISTORY, ref, { stage: target.name, stageRef: target.ref, date: started }, notes);

  // Сначала новый этап, потом закрытие прежнего: при обрыве сделка не остаётся без этапа, а повтор закончит дело.
  if (!already) await openStage(conn, deal, target.ref, started);
  for (const r of stale)
    await conn.client.patch(recordPath(r.stage, ref), {
      ДатаОкончания: `${started}T00:00:00`,
      Продолжительность: String(r.from ? daysBetween(r.from, started) : 0),
      Результат: WON,
    });
  const after = (await readHistory(conn, [ref])).get(ref)!.filter((r) => r.result === OPEN);
  const verified = after.length === 1 && after[0]!.stage === target.ref;
  return ok({
    updated: true,
    verified,
    database: conn.cfg.name,
    entitySet: HISTORY,
    ref,
    stage: target.name,
    ...(verified ? {} : { readbackNote: "Контрольное чтение показало другой этап: проверьте сделку в 1С." }),
    notes,
  });
}

async function closeDeal(
  conn: Connection,
  deal: ODataEntity,
  title: string,
  ref: string,
  date: string,
  close: "won" | "lost",
  a: MoveDeal,
): Promise<CallToolResult> {
  const status = STATUS[close];
  if (deal["Закрыта"] === true) {
    if (deal["Статус"] !== status)
      refuse(`Сделка ${title} уже закрыта с другим итогом (${STATUS_NAME[String(deal["Статус"])] ?? ""}).`);
    return ok({
      updated: true,
      verified: true,
      database: conn.cfg.name,
      ref,
      status: close,
      notes: ["Сделка уже закрыта с этим итогом, ничего не изменилось."],
    });
  }
  const start = dayOf(deal["ДатаНачала"]);
  if (start && date < start) refuse(`Дата ${date} раньше начала сделки (${start}).`);
  const open = (await readHistory(conn, [ref]))
    .get(ref)!
    .find((r) => r.result === OPEN && r.from && r.from > date);
  if (open) refuse(`Дата ${date} раньше начала текущего этапа (${open.from}).`);
  let reason: { ref: string; name: string } | undefined;
  if (close === "lost" && (await conn.available()).has(LOSS_REASONS)) {
    const { rows } = await fetchAll<ODataEntity>(
      conn.client,
      LOSS_REASONS,
      { select: ["Ref_Key", "Description"], filter: "DeletionMark eq false" },
      100,
      500,
    );
    const all = rows.map((r) => ({ ref: key(r["Ref_Key"]), name: String(r["Description"] ?? "") }));
    if (a.lossReason) reason = choose(all, a.lossReason, "Причина проигрыша");
    else if (all.length)
      refuse(`Укажите lossReason — причину проигрыша. Есть: ${all.map((r) => `«${r.name}»`).join(", ")}.`);
  } else if (a.lossReason)
    refuse("Справочник «Причины проигрыша сделок» не опубликован: причину не записать.");
  const patch = {
    Статус: status,
    Закрыта: true,
    ДатаОкончания: `${date}T00:00:00`,
    ...(reason ? { ПричинаПроигрышаСделки_Key: reason.ref } : {}),
  };
  const notes = [
    `Сделка ${title} закрывается: ${close === "won" ? "выиграна" : `проиграна${reason ? `, причина «${reason.name}»` : ""}`}, ${date}. Текущий этап 1С закроет сама.`,
  ];
  if (!a.confirm) return preview(conn, DEALS, ref, patch, notes);
  await conn.client.patch(`${DEALS}(${odataGuid(ref)})?$format=json`, patch);
  const saved = await readDeal(conn, ref);
  const verified = saved["Закрыта"] === true && saved["Статус"] === status;
  return ok({
    updated: true,
    verified,
    database: conn.cfg.name,
    entitySet: DEALS,
    ref,
    status: close,
    ...(verified
      ? {}
      : { readbackNote: "Контрольное чтение не подтвердило закрытие: проверьте сделку в 1С." }),
    notes,
  });
}

// ─── Инструменты ───

const dayField = z.string().regex(/^\d{4}-\d{2}-\d{2}$/, "дата — YYYY-MM-DD");
const SCOPE =
  "Комплексная автоматизация 2 (проверено на КА 2.6), Управление торговлей 11 и ERP 2 (по схеме); в 1С должны быть " +
  "включены «Сделки с клиентами» и «Управление сделками». В Бухгалтерии и Рознице сделок нет — отказ. ";

export function registerDealTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.crm.get_deals",
    {
      title: "Сделки с клиентами (CRM)",
      _meta: traits({ page: { list: "items", countIsTotal: true } }),
      description:
        "Воронка и карточки сделок. " +
        SCOPE +
        "По умолчанию — открытые: byStage — сколько сделок и на какую сумму на каждом этапе (в порядке этапов), items — " +
        "сами сделки: клиент, этап, с какого дня (stageSince) и сколько дней на нём (daysOnStage), потенциальная сумма " +
        "(amount), менеджер; дольше всех без движения — первыми. customerRef — сделки и заказы одного клиента; dealRef — " +
        "одна сделка: history — пройденные этапы с датами, nextStages — что впереди, orders — заказы по ней " +
        "(ordersAmount — сумма проведённых), files — названия приложенных файлов (содержимое — в 1С). minDaysOnStage — застрявшие. Взаиморасчёты с клиентом — " +
        "get_partner_settlements, цепочка документов — get_deal_history.",
      inputSchema: z.object({
        database: databaseField,
        dealRef: z.string().trim().min(1).optional().describe("Ref_Key сделки: подробно одна сделка"),
        customerRef: z.string().trim().min(1).optional().describe("Ref_Key партнёра или контрагента"),
        status: z
          .enum(["open", "won", "lost", "all"])
          .default("open")
          .describe("open — в работе (по умолчанию), won — выиграны, lost — проиграны, all — все"),
        stage: z.string().trim().min(1).optional().describe("Этап: название или Ref_Key"),
        managerRef: z.string().trim().min(1).optional().describe("Ref_Key ответственного (list_users)"),
        minDaysOnStage: z
          .number()
          .int()
          .min(0)
          .optional()
          .describe("Только сделки, стоящие на этапе не меньше N дней"),
        limit: z.number().int().positive().max(500).default(100).describe("Сколько сделок вернуть"),
      }),
      outputSchema: dealsResultSchema,
    },
    ({ database, ...q }) => guard("read.crm.get_deals", async () => getDeals(ctx.db(database), q)),
  );

  server.registerTool(
    "write.crm.create_deal",
    {
      title: "Создать сделку с клиентом",
      _meta: traits({ write: "create", secondStep: true }),
      description:
        "Заводит сделку (CRM) и ставит её на первый этап. " +
        SCOPE +
        "Только для видов сделок с ручным переходом по этапам. Заказы к сделке — параметр dealRef в " +
        "write.sales.create_customer_order. По умолчанию предпросмотр; создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        name: z.string().trim().min(1).max(100).describe("Название сделки"),
        customerRef: z.string().trim().min(1).describe("Ref_Key партнёра или контрагента"),
        kind: z
          .string()
          .trim()
          .min(1)
          .optional()
          .describe("Вид сделки: название или Ref_Key (один в базе — сам)"),
        agreementRef: z.string().trim().min(1).optional().describe("Ref_Key соглашения с клиентом"),
        managerRef: z.string().trim().min(1).optional().describe("Ref_Key ответственного (list_users)"),
        amount: z.number().min(0).optional().describe("Потенциальная сумма продажи"),
        comment: z.string().trim().max(1000).optional().describe("Комментарий"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ...a }) => guard("write.crm.create_deal", async () => createDeal(ctx.db(database), a)),
  );

  server.registerTool(
    "write.crm.update_deal",
    {
      title: "Изменить карточку сделки",
      _meta: traits({ write: "edit", destructive: true }),
      description:
        "Меняет поля открытой сделки (CRM): название, потенциальная сумма, вероятность, ответственный, комментарий. " +
        SCOPE +
        "Этап и закрытие — write.crm.move_deal; клиента и вид сделки меняют в 1С. По умолчанию предпросмотр; запись — при " +
        "confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        dealRef: z.string().trim().min(1).describe("Ref_Key сделки"),
        name: z.string().trim().min(1).max(100).optional().describe("Новое название"),
        amount: z.number().min(0).optional().describe("Потенциальная сумма продажи"),
        probability: z.number().int().min(0).max(100).optional().describe("Вероятность успеха, %"),
        managerRef: z.string().trim().min(1).optional().describe("Ref_Key ответственного (list_users)"),
        comment: z.string().trim().max(1000).optional().describe("Комментарий (заменяет прежний)"),
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, ...a }) => guard("write.crm.update_deal", async () => updateDeal(ctx.db(database), a)),
  );

  server.registerTool(
    "write.crm.move_deal",
    {
      title: "Сменить этап или закрыть сделку",
      _meta: traits({ write: "edit", destructive: true }),
      description:
        "Переводит сделку (CRM) на другой этап (stage) или закрывает её (close: won — выиграна, lost — проиграна, с " +
        "причиной lossReason). " +
        SCOPE +
        "Только вперёд: возврат назад стёр бы в 1С даты более поздних этапов, поэтому на него — отказ. Этапы можно " +
        "пропускать: о пропущенных скажет предпросмотр, дат им не ставится. date — когда этап сменился на самом деле " +
        "(по умолчанию сегодня). Этапы сделки — read.crm.get_deals с dealRef. По умолчанию предпросмотр; запись — при " +
        "confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        dealRef: z.string().trim().min(1).describe("Ref_Key сделки"),
        stage: z.string().trim().min(1).optional().describe("Новый этап: название или Ref_Key"),
        close: z
          .enum(["won", "lost"])
          .optional()
          .describe("Закрыть сделку: won — выиграна, lost — проиграна"),
        lossReason: z.string().trim().min(1).optional().describe("Причина проигрыша: название или Ref_Key"),
        date: dayField.optional().describe("Дата перехода или закрытия YYYY-MM-DD, не позже сегодня"),
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, ...a }) => guard("write.crm.move_deal", async () => moveDeal(ctx.db(database), a)),
  );
}
