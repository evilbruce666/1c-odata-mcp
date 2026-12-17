import { unfRetail } from "./configuration.js";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { fetchAllForAggregation } from "./aggregate.js";
import { nextDay, num, readByRefs } from "./accounting.js";
import { requireEntity } from "./publication.js";
import { entitySetOfType, refOf } from "./settlements-aging.js";

/**
 * Расчёты с партнёрами в Управлении торговлей: регистры «Расчёты с клиентами / поставщиками по срокам». Это
 * управленческие расчёты по партнёрам и объектам расчётов, а не счёт 62/60 по договорам: в КА и ERP они могут
 * расходиться с бухучётом, поэтому инструмент отдельный от get_debtors / get_creditors.
 *
 * Регистр «по срокам» выбран вместо основного: в основном сумма только в валюте расчётов, а знак у поставщиков
 * обратный (−638 млн при долге 638 млн на базе УТ 11.5). «По срокам» даёт долг и предоплату отдельно, в
 * регламентированной валюте, с плановой датой погашения; итог по каждому ключу партнёра совпал с основным регистром.
 */

export type Side = "clients" | "suppliers";

const REGISTERS: Record<Side, { set: string; label: string }> = {
  clients: {
    set: "AccumulationRegister_РасчетыСКлиентамиПоСрокам",
    label: "Регистр накопления «Расчёты с клиентами по срокам»",
  },
  suppliers: {
    set: "AccumulationRegister_РасчетыСПоставщикамиПоСрокам",
    label: "Регистр накопления «Расчёты с поставщиками по срокам»",
  },
};

const KEY_NAV = "АналитикаУчетаПоПартнерам";
const OBJECT_NAV = "ОбъектРасчетов";
export const PARTNERS_CATALOG = "Catalog_Партнеры";

export interface SettlementRow {
  partnerRef?: string;
  organizationRef?: string;
  /** Плановая дата погашения YYYY-MM-DD; undefined — не задана. */
  dueDate?: string;
  debtCents: number;
  prepaymentCents: number;
  /** Менеджер объекта расчётов (пользователь 1С); есть, только если читали с withManager. */
  managerRef?: string;
}

/** Строки остатков «по срокам» с партнёром и организацией из ключа аналитики (тем же запросом, через $expand). */
/** Регистр стороны расчётов; не опубликован — отказ с его названием. */
export const requireSettlements = async (conn: Connection, side: Side): Promise<string> => {
  const reg = (await unfRetail(conn)) ? UNF_REGISTERS[side] : REGISTERS[side];
  return requireEntity(conn, [reg.set], reg.label);
};

/**
 * Розница и УНФ: регистры «Расчёты с покупателями / поставщиками» — остаток по контрагенту, договору и документу
 * расчётов, ТипРасчетов «Долг» (плюс — долг) или «Аванс» (минус — предоплата), сумма в валюте управленческого учёта
 * (Сумма): СуммаРег на rtl расходится с ней в 180 строках из 199 (зачёт аванса отражён только в управленческом учёте —
 * аванс покупателей 26,4 млн против 2,17 млн). Плановой даты в регистре нет: дата документа расчётов + срок оплаты договора (СрокОплатыПокупателя /
 * СрокОплатыПоставщику, дней); срок не задан — без даты. Партнёров в УНФ нет — партнёр строки — контрагент. Менеджера
 * у расчётов нет. Живая rtl, 17.12.2026: у покупателей 11 строк долга (все плюс) и 188 аванса (все минус).
 */
const UNF_REGISTERS: Record<Side, { set: string; label: string; term: string }> = {
  clients: {
    set: "AccumulationRegister_РасчетыСПокупателями",
    label: "Регистр накопления «Расчёты с покупателями»",
    term: "СрокОплатыПокупателя",
  },
  suppliers: {
    set: "AccumulationRegister_РасчетыСПоставщиками",
    label: "Регистр накопления «Расчёты с поставщиками»",
    term: "СрокОплатыПоставщику",
  },
};

async function readUnfSettlements(
  conn: Connection,
  side: Side,
  asOf?: string,
): Promise<{ rows: SettlementRow[]; scanned: number }> {
  const { set, label, term } = UNF_REGISTERS[side];
  const register = await requireEntity(conn, [set], label);
  const path = `${register}/Balance${asOf ? `(Period=datetime'${nextDay(asOf)}T00:00:00')` : ""}`;
  const { rows } = await fetchAllForAggregation(
    conn,
    path,
    {
      select: [
        "Организация_Key",
        "ТипРасчетов",
        "Контрагент_Key",
        "Договор_Key",
        "Документ",
        "Документ_Type",
        "СуммаBalance",
      ],
    },
    `расчёты на ${asOf ?? "сейчас"}`,
  );
  // Даты документов долга и сроки оплаты договоров — пачками по Ref_Key.
  const debts = rows.filter((r) => r["ТипРасчетов"] === "Долг");
  const docsByType = new Map<string, Set<string>>();
  for (const r of debts) {
    const type = entitySetOfType(r["Документ_Type"]);
    const ref = refOf(r["Документ"]);
    if (type && ref) docsByType.set(type, (docsByType.get(type) ?? new Set()).add(ref));
  }
  const available = await conn.available();
  const docDate = new Map<string, string>();
  for (const [type, refs] of docsByType) {
    if (!available.has(type)) continue;
    for (const [ref, doc] of await readByRefs(conn, type, refs, ["Ref_Key", "Date"]))
      if (typeof doc["Date"] === "string") docDate.set(ref.toLowerCase(), doc["Date"].slice(0, 10));
  }
  const contracts = [...new Set(debts.flatMap((r) => refOf(r["Договор_Key"]) ?? []))];
  const termOf = new Map<string, number>();
  const contractSet = "Catalog_ДоговорыКонтрагентов";
  const contractProps = new Set(
    (await conn.getMetadata()).entities.get(contractSet)?.properties.map((p) => p.name),
  );
  if (contracts.length && available.has(contractSet) && contractProps.has(term))
    for (const [ref, c] of await readByRefs(conn, contractSet, contracts, ["Ref_Key", term]))
      termOf.set(ref.toLowerCase(), num(c[term]));
  const plusDays = (day: string, n: number) => {
    const d = new Date(`${day}T00:00:00Z`);
    d.setUTCDate(d.getUTCDate() + n);
    return d.toISOString().slice(0, 10);
  };
  return {
    scanned: rows.length,
    rows: rows.map((r) => {
      const partnerRef = refOf(r["Контрагент_Key"]);
      const organizationRef = refOf(r["Организация_Key"]);
      const cents = Math.round(num(r["СуммаBalance"]) * 100);
      const debt = r["ТипРасчетов"] === "Долг";
      const day = docDate.get(String(refOf(r["Документ"]) ?? "").toLowerCase());
      const days = termOf.get(String(refOf(r["Договор_Key"]) ?? "").toLowerCase());
      const dueDate = debt && day && days && days > 0 ? plusDays(day, days) : undefined;
      return {
        ...(partnerRef ? { partnerRef } : {}),
        ...(organizationRef ? { organizationRef } : {}),
        ...(dueDate ? { dueDate } : {}),
        debtCents: debt ? cents : 0,
        prepaymentCents: debt ? 0 : -cents,
      };
    }),
  };
}

export async function readSettlements(
  conn: Connection,
  side: Side,
  asOf?: string,
  /** Менеджер — из объекта расчётов строки, тем же запросом ($expand): только когда нужен отбор или итоги по нему. */
  withManager = false,
): Promise<{ rows: SettlementRow[]; scanned: number }> {
  if (await unfRetail(conn)) return readUnfSettlements(conn, side, asOf);
  const { set, label } = REGISTERS[side];
  const register = await requireEntity(conn, [set], label);
  const path = `${register}/Balance${asOf ? `(Period=datetime'${nextDay(asOf)}T00:00:00')` : ""}`;
  const { rows } = await fetchAllForAggregation(
    conn,
    path,
    {
      select: [
        `${KEY_NAV}_Key`,
        `${KEY_NAV}/Партнер_Key`,
        `${KEY_NAV}/Организация_Key`,
        "ДатаПлановогоПогашения",
        "ДолгРеглBalance",
        "ПредоплатаРеглBalance",
        ...(withManager ? [`${OBJECT_NAV}/Менеджер_Key`] : []),
      ],
      expand: withManager ? [KEY_NAV, OBJECT_NAV] : [KEY_NAV],
    },
    `расчёты на ${asOf ?? "сейчас"}`,
  );
  return {
    scanned: rows.length,
    rows: rows.map((r) => {
      const key = (r[KEY_NAV] ?? {}) as ODataEntity;
      const partnerRef = refOf(key["Партнер_Key"]);
      const managerRef = refOf(((r[OBJECT_NAV] ?? {}) as ODataEntity)["Менеджер_Key"]);
      const organizationRef = refOf(key["Организация_Key"]);
      const due =
        typeof r["ДатаПлановогоПогашения"] === "string" ? r["ДатаПлановогоПогашения"].slice(0, 10) : "";
      return {
        ...(partnerRef ? { partnerRef } : {}),
        ...(organizationRef ? { organizationRef } : {}),
        ...(managerRef ? { managerRef } : {}),
        ...(due && !due.startsWith("0001") ? { dueDate: due } : {}),
        debtCents: Math.round(num(r["ДолгРеглBalance"]) * 100),
        prepaymentCents: Math.round(num(r["ПредоплатаРеглBalance"]) * 100),
      };
    }),
  };
}

/** Дней между датами YYYY-MM-DD (b − a). */
export function daysBetween(a: string, b: string): number {
  return Math.round((Date.parse(`${b}T00:00:00Z`) - Date.parse(`${a}T00:00:00Z`)) / 86_400_000);
}

export const AGE_BUCKETS = [
  "notDue",
  "days1to30",
  "days31to90",
  "days91to180",
  "over180",
  "noDueDate",
] as const;
export type AgeBucket = (typeof AGE_BUCKETS)[number];

/** Корзина срока долга на дату: в срок, просрочка по интервалам или срок не задан. */
export function ageBucket(dueDate: string | undefined, on: string): AgeBucket {
  if (!dueDate) return "noDueDate";
  const late = daysBetween(dueDate, on);
  if (late <= 0) return "notDue";
  if (late <= 30) return "days1to30";
  if (late <= 90) return "days31to90";
  if (late <= 180) return "days91to180";
  return "over180";
}
