import type { Connection } from "../context.js";
import { InputError } from "../errors.js";
import type { ODataEntity } from "../types/odata.js";
import { num, readByRefs } from "./accounting.js";
import { fetchAllForAggregation } from "./aggregate.js";
import { pageCached } from "./cache.js";
import { callPageStart } from "./call-context.js";
import { tradeWriting, unfRetail } from "./configuration.js";
import { requireEntity } from "./publication.js";
import { refOf } from "./settlements-aging.js";
import { qty } from "./stock.js";
import {
  UNF_CUSTOMER,
  dayOf,
  money,
  normRef,
  readUnfOrderLines,
  type SupplierOrderLine,
} from "./supplier-orders.js";

/**
 * Незакрытые заказы клиентов: заказано и ещё не отгружено.
 *
 * УТ 11, КА 2, ERP 2: оборотный регистр «Распоряжения на отгрузку и возврат» — по строке заказа показатели «Заказано»
 * (пишет заказ) и «Отгружено» (пишет любой закрывающий документ, не только реализация). Копия рабочей УТ 11.5
 * (24.12.2026): у всех 78 заказов «Заказано» равно количеству в заказе; из 74 со статусом «К обеспечению» не отгружены 10.
 * По самому статусу или по реализациям это не узнать: остальные закрыты отчётами комитенту о закупках.
 * Розница и УНФ: остатки регистра «Заказы покупателей».
 */
const REGISTER = "AccumulationRegister_РаспоряженияНаОтгрузкуИВозврат";
const LABEL = "Регистр накопления «Распоряжения на отгрузку и возврат»";
const ORDERS = "Document_ЗаказКлиента";
const ORDERED = "Заказано";
const SHIPPED = "Отгружено";
const CLOSED = "Закрыт";

export function readCustomerOrderLines(
  conn: Connection,
  args: { warehouses?: readonly string[] | undefined; from?: string | undefined },
): Promise<SupplierOrderLine[]> {
  const warehouses = [...new Set((args.warehouses ?? []).map(normRef))].sort();
  const { from } = args;
  return pageCached(
    conn,
    `customer-orders:${from ?? ""}:${warehouses.join(",")}`,
    callPageStart() === 0,
    async () => {
      if (await unfRetail(conn)) {
        const lines = await readUnfOrderLines(conn, warehouses, UNF_CUSTOMER);
        return from ? lines.filter((l) => !l.orderDate || l.orderDate >= from) : lines;
      }
      if (!(await tradeWriting(conn)) && !(await conn.available()).has(REGISTER))
        throw new InputError(
          "Заказов клиентов в этой конфигурации нет: они есть в Управлении торговлей, КА, ERP и Рознице. В Бухгалтерии неоплаченные счета — read.analytics.get_unpaid_invoices.",
        );
      const register = await requireEntity(conn, [REGISTER], LABEL);
      const documents = await requireEntity(conn, [ORDERS], "Документ «Заказ клиента»");
      const { rows } = await fetchAllForAggregation(
        conn,
        // «Заказано» пишет сам заказ своей датой, поэтому обороты с from — это заказы с from; отгрузки более ранних заказов
        // приходят без «Заказано» и отбрасываются.
        `${register}/Turnovers(Dimensions='Распоряжение,Номенклатура,Характеристика,КодСтроки,Склад,Показатель'${from ? `,StartPeriod=datetime'${from}T00:00:00'` : ""})`,
        {
          filter: `isof(Распоряжение, '${ORDERS}') and (Показатель eq '${ORDERED}' or Показатель eq '${SHIPPED}')`,
        },
        "незакрытые заказы клиентов",
        undefined,
        "Укажите from — только заказы не раньше этой даты",
      );
      interface Open {
        row: ODataEntity;
        ordered: number;
        shipped: number;
        amount: number;
      }
      // Склад берётся из строки «Заказано»: отгрузить могли с другого, и строка заказа от этого не закрывается дважды.
      const lines = new Map<string, Open>();
      for (const r of rows) {
        const k = [r["Распоряжение"], r["КодСтроки"], r["Номенклатура_Key"], r["Характеристика_Key"]].join(
          "|",
        );
        const l = lines.get(k) ?? { row: r, ordered: 0, shipped: 0, amount: 0 };
        if (r["Показатель"] === ORDERED) {
          l.row = r;
          l.ordered += num(r["КоличествоTurnover"]);
          l.amount += num(r["СуммаTurnover"]);
        } else l.shipped += num(r["КоличествоTurnover"]);
        lines.set(k, l);
      }
      const allowed = warehouses.length ? new Set(warehouses) : undefined;
      const open = [...lines.values()].filter((l) => {
        if (l.ordered <= 0 || qty(l.ordered - l.shipped) <= 0) return false;
        const wh = refOf(l.row["Склад_Key"]);
        return !allowed || (!!wh && allowed.has(normRef(wh)));
      });
      const headers = await readByRefs(
        conn,
        documents,
        [...new Set(open.map((l) => String(l.row["Распоряжение"])))],
        ["Ref_Key", "Number", "Date", "Партнер_Key", "Контрагент_Key", "ДатаОтгрузки", "Статус"],
      );
      const byRef = new Map([...headers].map(([ref, h]) => [normRef(ref), h] as const));
      return open.flatMap((l): SupplierOrderLine[] => {
        const orderRef = String(l.row["Распоряжение"]);
        const h = byRef.get(normRef(orderRef));
        // Закрытый заказ с остатком — от него отказались: регистр остаток хранит, но отгружать нечего.
        if (h?.["Статус"] === CLOSED) return [];
        const [itemRef, characteristicRef, warehouseRef] = [
          refOf(l.row["Номенклатура_Key"]),
          refOf(l.row["Характеристика_Key"]),
          refOf(l.row["Склад_Key"]),
        ];
        const [partnerRef, counterpartyRef] = [refOf(h?.["Партнер_Key"]), refOf(h?.["Контрагент_Key"])];
        const [orderDate, expectedDate] = [dayOf(h?.["Date"]), dayOf(h?.["ДатаОтгрузки"])];
        const left = qty(l.ordered - l.shipped);
        const number = String(h?.["Number"] ?? "").trim();
        return [
          {
            orderRef,
            ...(number ? { orderNumber: number } : {}),
            ...(orderDate ? { orderDate } : {}),
            ...(partnerRef ? { partnerRef } : {}),
            ...(counterpartyRef ? { counterpartyRef } : {}),
            ...(itemRef ? { itemRef } : {}),
            ...(characteristicRef ? { characteristicRef } : {}),
            ...(warehouseRef ? { warehouseRef } : {}),
            lineCode: num(l.row["КодСтроки"]),
            ordered: qty(l.ordered),
            notReceived: left,
            amount: money(l.ordered ? (l.amount / l.ordered) * left : 0),
            ...(expectedDate ? { expectedDate } : {}),
            noHeader: !h,
          },
        ];
      });
    },
  );
}

/** «Заказ как счёт»: такие заказы 1С проводит, но отгрузку по ним не отслеживает — в регистре их нет (живая КА 2.6). */
export async function ordersAsInvoices(conn: Connection): Promise<boolean> {
  if (await unfRetail(conn)) return false;
  const meta = await conn.getMetadata();
  if (!meta.entities.get(ORDERS)?.properties.some((p) => p.name === "ЭтоЗаказКакСчет")) return false;
  const filter = encodeURIComponent("Posted eq true and DeletionMark eq false and ЭтоЗаказКакСчет eq true");
  // Только заметка: из-за неё отчёт не падает.
  const r = await conn.client
    .getCollection<ODataEntity>(`${ORDERS}?$format=json&$top=1&$select=Ref_Key&$filter=${filter}`)
    .catch(() => undefined);
  return !!r?.value.length;
}
