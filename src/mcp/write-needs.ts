import type { Connection } from "../context.js";
import { CATALOGS, WRITE_DOCUMENTS } from "../config/mapping.js";
import { describeObject, publicationHelp, RECHECK_AFTER_MS } from "../odata/publication.js";
import {
  KIND_FIELDS,
  MECHANISMS,
  PRICE_DOC,
  UNF_KINDS,
  UNF_PRICE_FIELDS,
  UNF_PRICES,
  type MechanismSchema,
} from "../odata/pricing.js";
import { DELIVERY_OFF, DELIVERY_POINTS } from "../tools/delivery.js";
import { LOAN_CONTRACTS } from "../tools/loans.js";
import { TRADE_REPORT } from "../tools/commission.js";
import { TRADE_ADVANCE } from "../tools/trade-advance.js";
import { CORRECTION_SETS } from "../tools/trade-correction.js";
import { PARTNERS } from "../tools/trade-counterparty.js";
import { MONEY_DOCS, MONEY_HEAD, type MoneyKind } from "../tools/trade-money.js";
import { KINDS, UNITS } from "../odata/configuration.js";
import { SALES_DOCS, SALES_HEAD, type SalesKind } from "../tools/trade-sales.js";
import { STOCK_DOCS, STOCK_HEAD, STOCK_ROWS, type StockKind } from "../tools/trade-warehouse.js";

/**
 * Почему защита записи отказала. Решение «пустить или нет» принимает `ready` в server.ts; здесь — только причина, по тем
 * же спискам полей: объект не опубликован, устроен иначе или инструмент для этой конфигурации не сделан. Раньше все три
 * случая звучали как «только для Бухгалтерии» (#77).
 */
export interface Need {
  /** Объект «Состава OData»; несколько имён — подойдёт любой. */
  sets: readonly string[];
  /** Поля объекта, без которых инструмент не работает. */
  fields?: readonly string[];
  /** Табличная часть и её поля. */
  rows?: { table: string; fields: readonly string[] };
}

const one = (set: string, fields?: readonly string[]): Need => ({
  sets: [set],
  ...(fields ? { fields } : {}),
});

const PARTNER_NEEDS: readonly Need[] = [one("Catalog_Контрагенты", ["Партнер_Key"]), one(PARTNERS)];
const NOMENCLATURE_NEEDS: readonly Need[] = [
  one("Catalog_Номенклатура", ["ВидНоменклатуры_Key", "ЕдиницаИзмерения_Key"]),
  one(KINDS),
  one(UNITS),
];
const priceNeeds = (m: MechanismSchema): readonly Need[] => [
  { sets: [PRICE_DOC], fields: m.header, rows: { table: m.rows, fields: m.row } },
  one(m.kinds, KIND_FIELDS),
  { sets: [m.register], rows: { table: "RecordType", fields: m.record } },
];

/** Цены Розницы и УНФ: по этому же списку решает защита записи (unfPrices). */
export const UNF_PRICE_NEEDS: readonly Need[] = [
  one(PRICE_DOC),
  one(UNF_KINDS),
  one(UNF_PRICES, UNF_PRICE_FIELDS),
];

/** Что нужно объекту торговой базы, чтобы запись в него работала. */
const TRADE_NEEDS = new Map<string, readonly Need[]>([
  ...(Object.entries(SALES_DOCS) as Array<[SalesKind, string]>).map(
    ([k, set]) => [set, [one(set, SALES_HEAD[k])]] as const,
  ),
  ...(Object.entries(MONEY_DOCS) as Array<[MoneyKind, string]>).map(
    ([k, set]) =>
      [
        set,
        [{ sets: [set], fields: MONEY_HEAD[k], rows: { table: "РасшифровкаПлатежа", fields: ["Сумма"] } }],
      ] as const,
  ),
  ...(Object.entries(STOCK_DOCS) as Array<[StockKind, string]>).map(
    ([k, set]) =>
      [
        set,
        [{ sets: [set], fields: STOCK_HEAD[k], rows: { table: "Товары", fields: STOCK_ROWS[k] } }],
      ] as const,
  ),
  ...CORRECTION_SETS.map(
    (set) => [set, [{ sets: [set], rows: { table: "Расхождения", fields: ["ВариантОтражения"] } }]] as const,
  ),
  [
    TRADE_ADVANCE,
    [
      {
        sets: [TRADE_ADVANCE],
        fields: ["ПодотчетноеЛицо_Key"],
        rows: { table: "ПрочиеРасходы", fields: ["СтатьяРасходов"] },
      },
    ],
  ],
  [TRADE_REPORT, [one(TRADE_REPORT)]],
  ["Document_СборкаТоваров", [one("Document_СборкаТоваров")]],
  ["Document_ВзаимозачетЗадолженности", [one("Document_ВзаимозачетЗадолженности")]],
  ["Catalog_Номенклатура", NOMENCLATURE_NEEDS],
  ["Catalog_Контрагенты", PARTNER_NEEDS],
  [PARTNERS, PARTNER_NEEDS],
]);

/** Объекты, запись в которые проверяется по партнёрам: сам справочник и партнёры с контрагентами. */
const partnerOwned = (set: string): readonly Need[] => [one(set), ...PARTNER_NEEDS];

/** Требования объекта торговой базы. Цены — по механизму, до которого базе не хватает меньше всего. */
export async function tradeNeeds(conn: Connection, set: string): Promise<readonly Need[]> {
  if (set === PRICE_DOC) {
    const options = [priceNeeds(MECHANISMS["2.5"]), priceNeeds(MECHANISMS.legacy)];
    const gaps = await Promise.all(options.map((o) => findGaps(conn, o)));
    const size = (g: Gaps) => g.missing.length * 100 + g.fields.length;
    return size(gaps[0]!) < size(gaps[1]!) ? options[0]! : options[1]!;
  }
  const known = TRADE_NEEDS.get(set);
  if (known) return known;
  return [
    "Catalog_ДоговорыКонтрагентов",
    "Catalog_СоглашенияСКлиентами",
    "Catalog_СоглашенияСПоставщиками",
    "Catalog_БанковскиеСчетаКонтрагентов",
    "Catalog_КонтактныеЛицаПартнеров",
    LOAN_CONTRACTS,
  ].includes(set)
    ? partnerOwned(set)
    : [one(set)];
}

export interface Gaps {
  /** Чего нет в «Составе OData». */
  missing: Need[];
  /** Объект есть, а полей не хватает. */
  fields: Array<{ set: string; names: string[] }>;
}

export async function findGaps(conn: Connection, needs: readonly Need[]): Promise<Gaps> {
  const available = await conn.available();
  const { entities } = await conn.getMetadata();
  const lacks = (set: string, want: readonly string[]) => {
    const have = new Set(entities.get(set)?.properties.map((p) => p.name) ?? []);
    return want.filter((f) => !have.has(f));
  };
  const gaps: Gaps = { missing: [], fields: [] };
  for (const need of needs) {
    const set = need.sets.find((s) => available.has(s));
    if (!set) {
      gaps.missing.push(need);
      continue;
    }
    const names = [
      ...lacks(set, need.fields ?? []),
      ...(need.rows
        ? lacks(`${set}_${need.rows.table}`, need.rows.fields).map((f) => `${need.rows!.table}.${f}`)
        : []),
    ];
    if (names.length) gaps.fields.push({ set, names });
  }
  return gaps;
}

/** Всё нужное есть: решение и причина отказа — по одному списку. */
export async function hasAll(conn: Connection, needs: readonly Need[]): Promise<boolean> {
  const gaps = await findGaps(conn, needs);
  return !gaps.missing.length && !gaps.fields.length;
}

/**
 * Причина отказа по требованиям инструмента или undefined, если всё на месте. Схема перечитывается: объект могли
 * опубликовать после её чтения; тогда вызывающий решает заново.
 */
export async function gapRefusal(
  conn: Connection,
  needs: () => Promise<readonly Need[]>,
): Promise<{ text: string; kind: string } | undefined> {
  let gaps = await findGaps(conn, await needs());
  if (gaps.missing.length && (await conn.client.refreshIfOlderThan(RECHECK_AFTER_MS)))
    gaps = await findGaps(conn, await needs());
  if (gaps.missing.length) {
    const missing = gaps.missing.map((n) => ({ label: "Нужен этому инструменту", candidates: n.sets }));
    return {
      kind: "not_published",
      text:
        `${publicationHelp(missing)}\nЕсли объекта нет в списке «Состава», включите его функцию в настройках 1С и ` +
        "откройте «Состав» заново. " +
        (gaps.missing.some((n) => n.sets.includes(DELIVERY_POINTS)) ? `${DELIVERY_OFF} ` : "") +
        "Ничего не записано.",
    };
  }
  if (!gaps.fields.length) return undefined;
  return {
    kind: "refused",
    text:
      "Объект в этой базе опубликован, но устроен не так, как ждёт коннектор: " +
      `${gaps.fields.map((g) => `${describeObject(g.set)} — нет полей: ${g.names.join(", ")}`).join("; ")}. ` +
      "Вероятно, это другой релиз конфигурации или доработка, публикация здесь ни при чём. Ничего не записано. " +
      "Сообщите об этом в https://github.com/evilbruce666/1c-odata-mcp/issues: точный релиз конфигурации и этот текст.",
  };
}

/** Главный объект инструментов записи Бухгалтерии (для --check): имена — любое из списка. */
export const ACCOUNTING_OBJECTS: Readonly<Record<string, readonly string[]>> = {
  "write.counterparty.create_counterparty": CATALOGS.counterparties,
  "write.catalog.create_contract": CATALOGS.contracts,
  "write.catalog.create_nomenclature": CATALOGS.nomenclature,
  "write.counterparty.create_bank_account": CATALOGS.bankAccounts,
  "write.pricing.create_price_setting": WRITE_DOCUMENTS.priceSetting,
  "write.sales.create_invoice": WRITE_DOCUMENTS.customerInvoice,
  "write.sales.create_shipment": WRITE_DOCUMENTS.sales,
  "write.sales.create_act": WRITE_DOCUMENTS.sales,
  "write.sales.create_services_act": WRITE_DOCUMENTS.servicesAct,
  "write.sales.create_issued_invoice": WRITE_DOCUMENTS.issuedInvoice,
  "write.purchase.create_purchase": WRITE_DOCUMENTS.purchases,
  "write.purchase.create_supplier_invoice": WRITE_DOCUMENTS.supplierInvoice,
  "write.purchase.create_received_invoice": WRITE_DOCUMENTS.receivedInvoice,
  "write.money.create_payment": WRITE_DOCUMENTS.bankIn,
  "write.money.create_bank_writeoff": WRITE_DOCUMENTS.bankOut,
  "write.money.create_payout_order": WRITE_DOCUMENTS.paymentOrder,
  "write.money.create_cash_receipt": WRITE_DOCUMENTS.cashIn,
  "write.money.create_cash_payment": WRITE_DOCUMENTS.cashOut,
  "write.money.create_advance_report": WRITE_DOCUMENTS.advanceReport,
  "write.warehouse.create_return_from_customer": WRITE_DOCUMENTS.returnFromCustomer,
  "write.warehouse.create_return_to_supplier": WRITE_DOCUMENTS.returnToSupplier,
  "write.warehouse.create_transfer": WRITE_DOCUMENTS.transfer,
  "write.warehouse.create_surplus": WRITE_DOCUMENTS.surplus,
  "write.warehouse.create_writeoff": WRITE_DOCUMENTS.writeoff,
  "write.warehouse.create_inventory": WRITE_DOCUMENTS.inventory,
  "write.warehouse.create_requisition": WRITE_DOCUMENTS.requisition,
};
