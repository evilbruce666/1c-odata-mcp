import { convertUnits, copiedPacks, packFields, pricedQuantity, type Packed } from "./line-units.js";
import { outcomeUnknown } from "./write-core.js";
import { requirePublished } from "../odata/publication.js";
import { round2, vatAmount } from "../odata/money.js";
import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { ODataError } from "../odata/errors.js";
import { resolveNames } from "../odata/accounting.js";
import { buildQuery, cmp, odataGuid, refGuid } from "../odata/query.js";
import { tradeWriting } from "../odata/configuration.js";
import { ok } from "./_shared.js";
import { InputError } from "../errors.js";
import { dealForDocument } from "./deals.js";
import { deliveryHead, orderDeliveryNote, type DeliveryInput } from "./delivery.js";
import { createCore, docDate, resolveCatalogItem, resolveOrgRef } from "./write-core.js";
import { partnerOf } from "./trade-counterparty.js";
import { checkAgreement, checkBasis, checkContract, headOrganization, NotFoundHere } from "./ownership.js";
import {
  CHARACTERISTICS_SET,
  characteristicField,
  characteristicNotes,
  characteristicOf,
  namesCharacteristic,
  refuseLostCharacteristics,
  seriesWithout,
  withNotes,
} from "./characteristic.js";
import { orderedWarehouses, rowsSavedNote, seriesSavedNote } from "./trade-warehouse.js";
import { FOREIGN_NOTE, ORG_BANKS, ownedBy, settlementInDocCurrency } from "./trade-money.js";
import { invoicesOnBasisNote } from "../odata/invoice-duplicates.js";

/**
 * Продажи и закупки Управления торговлей: реализация (товары и услуги), приобретение, возвраты, счёт клиенту, заказы
 * клиента и поставщику, счета-фактуры выданный и полученный. Проверено на копии рабочей УТ 11.5 (21.11.2026): через
 * OData 1С не заполняет налогообложение НДС, график оплаты и склад строки — без них реализация не проводится; объект
 * расчётов, виды запасов и ключи аналитики заполняет сама. Серии — статус 2 в строке и таблица «Серии» со складом,
 * как во всех документах базы (без статуса 1С очищает серии при записи).
 */

export const SALES_DOCS = {
  shipment: "Document_РеализацияТоваровУслуг",
  purchase: "Document_ПриобретениеТоваровУслуг",
  returnFromCustomer: "Document_ВозвратТоваровОтКлиента",
  returnToSupplier: "Document_ВозвратТоваровПоставщику",
  invoice: "Document_СчетНаОплатуКлиенту",
  customerOrder: "Document_ЗаказКлиента",
  supplierOrder: "Document_ЗаказПоставщику",
  issuedInvoice: "Document_СчетФактураВыданный",
  receivedInvoice: "Document_СчетФактураПолученный",
} as const;
export type SalesKind = keyof typeof SALES_DOCS;

/** Документы Бухгалтерии без аналога в УТ, КА и ERP: замену называют и сами инструменты, и защита записи. */
export const SERVICES_ACT_IN_TRADE =
  "В Управлении торговлей услуги продаются реализацией: используйте write.sales.create_act. Ничего не записано.";
export const SUPPLIER_INVOICE_IN_TRADE =
  "В Управлении торговлей счёт поставщика не документ: оплату согласуют заявкой на расходование " +
  "(write.money.create_payment_request), товар принимают приобретением (write.purchase.create_purchase). " +
  "Ничего не записано.";

/** Хозяйственные операции: первая — по умолчанию (решения владельца, 21.11.2026: комиссия — приём и возврат). */
export const SALES_OPS: Partial<Record<SalesKind, readonly string[]>> = {
  shipment: ["РеализацияКлиенту"],
  purchase: ["ЗакупкаУПоставщика", "ПриемНаКомиссию"],
  returnFromCustomer: ["ВозвратТоваровОтКлиента"],
  returnToSupplier: ["ВозвратТоваровПоставщику", "ВозвратТоваровКомитенту"],
  customerOrder: ["РеализацияКлиенту"],
  supplierOrder: ["ЗакупкаУПоставщика", "ПриемНаКомиссию"],
};
const SALES_EXCLUDED: Record<string, string> = {
  ВозвратОтРозничногоПокупателя: "возврат от розничного покупателя оформляет касса (розница)",
  ПоставкаПодПринципала: "поставка под принципала (агентская схема) коннектором не поддержана",
};

export const SALES_HEAD: Record<SalesKind, readonly string[]> = {
  shipment: ["ХозяйственнаяОперация", "Соглашение_Key", "НалогообложениеНДС", "Статус"],
  purchase: ["ХозяйственнаяОперация", "НалогообложениеНДС", "Склад_Key"],
  returnFromCustomer: ["ХозяйственнаяОперация", "Соглашение_Key", "НалогообложениеНДС"],
  returnToSupplier: ["ХозяйственнаяОперация", "ДокументПоступления_Key", "НалогообложениеНДС"],
  invoice: ["Партнер_Key", "Договор_Key", "ДокументОснование"],
  customerOrder: ["ХозяйственнаяОперация", "Соглашение_Key", "Статус"],
  supplierOrder: ["ХозяйственнаяОперация", "Статус", "Склад_Key"],
  // Партнёр — поле только УТ: без него сигнатура совпала бы со счётом-фактурой Бухгалтерии (ревью выпуска 5).
  issuedInvoice: ["ДокументОснование", "ДатаВыставления", "КодВидаОперации", "Партнер_Key"],
  receivedInvoice: ["ДатаСоставления", "КодВидаОперации", "Контрагент", "Партнер_Key"],
};

/** Документ продаж или закупок УТ: у документа поля УТ, а база — УТ, КА 2 или ERP 2. */
export async function tradeSalesSet(conn: Connection, kind: SalesKind): Promise<string | undefined> {
  const set = SALES_DOCS[kind];
  if (!(await conn.available()).has(set)) return undefined;
  if (!(await tradeWriting(conn))) return undefined;
  const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name) ?? []);
  return SALES_HEAD[kind].every((f) => props.has(f)) ? set : undefined;
}

// ─── Строки ───

export interface SalesLine {
  nomenclatureRef: string;
  quantity: number;
  price: number;
  /** Ставка как в Бухгалтерии: БезНДС, НДС0, НДС5, НДС7, НДС10, НДС20, НДС22. */
  vatRate: string;
  content?: string | undefined;
  seriesRef?: string | undefined;
  characteristicRef?: string | undefined;
  /** Единица количества и цены; без неё — единица хранения (line-units.ts). */
  unit?: string | undefined;
  /** Поступление: Ref_Key номера ГТД строки (найден по customsDeclaration в create_purchase). */
  customsDeclarationKey?: string | undefined;
}
export const RATE: Record<string, { percent: number; name: string }> = {
  БезНДС: { percent: 0, name: "Без НДС" },
  НДС0: { percent: 0, name: "0%" },
  НДС5: { percent: 5, name: "5%" },
  НДС7: { percent: 7, name: "7%" },
  НДС10: { percent: 10, name: "10%" },
  НДС20: { percent: 20, name: "20%" },
  НДС22: { percent: 22, name: "22%" },
};
const refuse = (text: string): never => {
  throw new InputError(`${text} Ничего не записано.`);
};

export async function rateRefs(conn: Connection, lines: readonly SalesLine[]): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  for (const code of new Set(lines.map((l) => l.vatRate))) {
    const r = RATE[code];
    if (!r) refuse(`Ставка НДС «${code}» не поддержана; допустимы: ${Object.keys(RATE).join(", ")}.`);
    out.set(code, (await resolveCatalogItem(conn, ["Catalog_СтавкиНДС"], "Ставка НДС", r!.name)).ref);
  }
  return out;
}

/**
 * Строки товаров или услуг: количество упаковок равно количеству (без упаковок, как в документах базы), суммы по
 * признаку «цена включает НДС», склад в строке у товаров (без него реализация не проводится), серии — в таблице.
 */
function rows(
  lines: ReadonlyArray<Packed<SalesLine>>,
  rates: Map<string, string>,
  opts: { priceIncludesVat: boolean; warehouse?: string | undefined; services?: boolean },
): { Товары: Array<Record<string, unknown>>; Серии?: Array<Record<string, unknown>>; total: number } {
  let total = 0;
  const Товары = lines.map((l, i) => {
    const r = RATE[l.vatRate]!;
    const sum = round2(pricedQuantity(l) * l.price);
    const vat = vatAmount(sum, r.percent, opts.priceIncludesVat);
    const withVat = opts.priceIncludesVat ? sum : round2(sum + vat);
    total += withVat;
    return {
      LineNumber: i + 1,
      Номенклатура_Key: refGuid(l.nomenclatureRef),
      ...characteristicField(l.characteristicRef),
      Количество: l.quantity,
      ...(opts.services ? {} : packFields(l)),
      Цена: l.price,
      Сумма: sum,
      СтавкаНДС_Key: rates.get(l.vatRate),
      ...(vat ? { СуммаНДС: vat } : {}),
      СуммаСНДС: withVat,
      ...(l.content ? { Содержание: l.content } : {}),
      ...(opts.warehouse && !opts.services ? { Склад_Key: opts.warehouse } : {}),
      ...(l.seriesRef ? { СтатусУказанияСерий: 2 } : {}),
      ...(l.customsDeclarationKey ? { НомерГТД_Key: l.customsDeclarationKey } : {}),
    };
  });
  const series = lines.filter((l) => l.seriesRef);
  return {
    Товары,
    total: round2(total),
    ...(series.length
      ? {
          Серии: series.map((l, i) => ({
            LineNumber: i + 1,
            Номенклатура_Key: refGuid(l.nomenclatureRef),
            ...characteristicField(l.characteristicRef),
            Серия_Key: refGuid(l.seriesRef!),
            Количество: l.quantity,
            ...(opts.warehouse ? { Склад_Key: opts.warehouse } : {}),
          })),
        }
      : {}),
  };
}

/**
 * Налогообложение НДС: через OData 1С его у реализации не заполняет, и проведение отказывает. Задано — как есть; нет —
 * как в последнем проведённом документе этого вида у организации (у организации оно одно), с заметкой; нет такого —
 * отказ с просьбой указать.
 */
export async function vatTaxation(
  conn: Connection,
  set: string,
  org: string,
  given: string | undefined,
): Promise<{ value: string; note?: string }> {
  if (given) return { value: given };
  // Сначала документ того же вида, затем реализация: налогообложение у организации одно (заказов клиента может не быть).
  let last: ODataEntity | undefined;
  for (const from of [...new Set([set, SALES_DOCS.shipment])]) {
    last = (
      await conn.client.getCollection<ODataEntity>(
        `${from}${buildQuery({
          filter: `${cmp("Организация_Key", "eq", odataGuid(org))} and Posted eq true and DeletionMark eq false`,
          orderby: "Date desc",
          top: 1,
          select: ["Number", "Date", "НалогообложениеНДС"],
        })}`,
      )
    ).value[0];
    if (last?.["НалогообложениеНДС"]) break;
  }
  const value = String(last?.["НалогообложениеНДС"] ?? "");
  if (!value)
    refuse(
      "Налогообложение НДС не задано, а взять его не из чего: у организации нет проведённых документов этого вида. Укажите vatTaxation (например, ПродажаНеОблагаетсяНДС или ПродажаОблагаетсяНДС).",
    );
  return {
    value,
    note: `Налогообложение НДС «${value}» — как в последнем проведённом документе организации № ${String(last!["Number"])} от ${String(last!["Date"]).slice(0, 10)}.`,
  };
}

// ─── Создание ───

export interface SalesInput {
  organization?: string | undefined;
  operationKind?: string | undefined;
  counterpartyRef?: string | undefined;
  contractRef?: string | undefined;
  agreementRef?: string | undefined;
  /** Склад: Ref_Key (разрешает инструмент). */
  warehouse?: string | undefined;
  lines?: SalesLine[] | undefined;
  priceIncludesVat?: boolean | undefined;
  vatTaxation?: string | undefined;
  paymentDueDate?: string | undefined;
  /** Заказ поставщику: дата поступления всех строк. */
  arrivalDate?: string | undefined;
  status?: string | undefined;
  /** Основание: реализация для возврата клиента и счёта-фактуры, приобретение для возврата поставщику. */
  basisRef?: string | undefined;
  /** Реализация по заказу клиента: строки и шапка получают ссылку на заказ. */
  orderRef?: string | undefined;
  /** Заказ клиента: дата отгрузки — строки сразу в состоянии «Отгрузить». */
  shipDate?: string | undefined;
  /** Заказ клиента и продажа без заказа: сделка (CRM). */
  dealRef?: string | undefined;
  basisSet?: string | undefined;
  orgBankAccount?: string | undefined;
  /** Реализация услуг (акт): строки — услуги, без склада. */
  services?: boolean | undefined;
  incomingNumber?: string | undefined;
  incomingDate?: string | undefined;
  operationCode?: string | undefined;
  date?: string | undefined;
  comment?: string | undefined;
  /** Заказ клиента и реализация: доставка (delivery.ts). */
  delivery?: DeliveryInput | undefined;
}

const AGREEMENTS: Record<"client" | "supplier", string> = {
  client: "Catalog_СоглашенияСКлиентами",
  supplier: "Catalog_СоглашенияСПоставщиками",
};

/**
 * Банковский счёт организации или её головной — как в Бухгалтерии. Справочник счетов недоступен — документ создаётся без
 * счёта, заметка это говорит: счёт в документе необязателен.
 */
async function orgAccount(
  conn: Connection,
  org: string,
  query: string,
  field: string,
  notes: string[],
): Promise<Record<string, string>> {
  const label = "Банковский счёт организации";
  const skipped = (why: string) => {
    notes.push(`Счёт orgBankAccount не записан: ${why}. Укажите его в документе в 1С.`);
    return {};
  };
  if (!(await conn.available()).has(ORG_BANKS)) return skipped(`${ORG_BANKS} не опубликован в OData`);
  try {
    return { [field]: await ownedBy(conn, ORG_BANKS, org, query, label) };
  } catch (e) {
    if (e instanceof ODataError && e.kind === "auth") return skipped("нет прав на счета организаций");
    if (!(e instanceof InputError)) throw e;
    const head = await headOrganization(conn, org);
    if (!head) throw e;
    const ref = await ownedBy(conn, ORG_BANKS, head, query, label).catch((other: unknown) => {
      // «Не найден и у головной» — исходный отказ; сбой чтения — сам по себе.
      throw other instanceof InputError ? e : other;
    });
    notes.push("Банковский счёт — головной организации.");
    return { [field]: ref };
  }
}

/**
 * Соглашение: задано — сверяется с партнёром; нет — единственное действующее соглашение партнёра с организацией (как договор по
 * умолчанию в Бухгалтерии), с заметкой; несколько или ни одного — отказ со списком.
 */
export async function agreementOf(
  conn: Connection,
  side: "client" | "supplier",
  partner: string,
  org: string,
  given: string | undefined,
): Promise<{ ref: string; note?: string }> {
  const set = AGREEMENTS[side];
  if (given) {
    const notes = await checkAgreement(conn, set, refGuid(given), partner);
    return { ref: refGuid(given), ...(notes.length ? { note: notes.join(" ") } : {}) };
  }
  const rows = (
    await conn.client.getCollection<ODataEntity>(
      `${set}${buildQuery({
        filter: `${cmp("Партнер_Key", "eq", odataGuid(partner))} and DeletionMark eq false`,
        select: ["Ref_Key", "Description", "Организация_Key", "Статус"],
      })}`,
    )
  ).value.filter(
    (a) =>
      (!a["Организация_Key"] ||
        /^0{8}-/.test(String(a["Организация_Key"])) ||
        a["Организация_Key"] === org) &&
      a["Статус"] !== "Закрыто",
  );
  if (rows.length === 1)
    return {
      ref: String(rows[0]!["Ref_Key"]),
      note: `Соглашение — единственное у партнёра: «${String(rows[0]!["Description"])}».`,
    };
  return refuse(
    `Укажите agreementRef — соглашение с ${side === "client" ? "клиентом" : "поставщиком"}: ${rows.length ? `у партнёра их несколько (${rows.map((a) => `«${a["Description"]}» ${a["Ref_Key"]}`).join(", ")})` : "у партнёра нет действующих"}.`,
  );
}

/** Вариант обеспечения строки заказа, при котором 1С отгружает её по заказу. */
const TO_SHIP = "Отгрузить";

/** Заказ клиента, который отгружает реализация: строки с кодами, соглашение. */
interface OrderToShip {
  ref: string;
  agreement: string | undefined;
  /** Договор заказа — договор реализации, если contractRef не задан. */
  contract: string | undefined;
  /** Порядок расчётов и сделка: 1С переносит их в реализацию (копия рабочей УТ — все 13 реализаций по заказам). */
  settlement: string | undefined;
  deal: string | undefined;
  /** «Заказ как счёт»: 1С не требует, чтобы строки были «к отгрузке». */
  asInvoice: boolean;
  /** Заказ с доставкой: в реализацию её переносит пользователь, расхождение называем. */
  delivery?: Row | undefined;
  rows: Row[];
}

/** Чьей реализацией должен быть заказ: партнёр, организация, контрагент и (если задан) договор реализации. */
interface ShipmentParty {
  partner: string;
  org: string;
  counterparty: string;
  contract?: string | undefined;
}

/** Заказ клиента по ссылке; не найден — undefined. */
async function readOrder(conn: Connection, orderRef: string): Promise<Row | undefined> {
  try {
    return await conn.client.getEntity<ODataEntity>(
      `${SALES_DOCS.customerOrder}(${odataGuid(refGuid(orderRef))})?$format=json`,
    );
  } catch (e) {
    if (e instanceof ODataError && e.kind === "not_found") return undefined;
    throw e;
  }
}

const orderOf = (orderRef: string, doc: Row): OrderToShip => {
  const agreement = refOrEmpty(doc["Соглашение_Key"]);
  return {
    ref: refGuid(orderRef),
    agreement: agreement || undefined,
    contract: refOrEmpty(doc["Договор_Key"]) || undefined,
    settlement: String(doc["ПорядокРасчетов"] ?? "") || undefined,
    deal: refOrEmpty(doc["Сделка_Key"]) || undefined,
    asInvoice: doc["ЭтоЗаказКакСчет"] === true,
    delivery: doc["ТребуетсяДоставка"] === true ? doc : undefined,
    rows: rowsOf(doc, "Товары").filter((r) => r["Отменено"] !== true),
  };
};

/**
 * Заказ для реализации по заказу (orderRef при создании): проведён, не помечен, того же партнёра, организации и
 * контрагента, договор не расходится с заданным — иначе 1С отгрузила бы чужой заказ или не провела документ.
 * Соглашение и договор реализации по умолчанию — из заказа. Закрытый заказ — отказ.
 */
async function orderToShip(conn: Connection, orderRef: string, party: ShipmentParty): Promise<OrderToShip> {
  const doc = await readOrder(conn, orderRef);
  if (!doc) return refuse(`Заказ клиента ${orderRef} не найден.`);
  if (doc["DeletionMark"] === true) refuse(`Заказ клиента ${orderRef} помечен на удаление.`);
  if (doc["Posted"] !== true)
    refuse(`Заказ клиента ${orderRef} не проведён: сначала проведите его (post_document).`);
  if (low(doc["Партнер_Key"]) !== low(party.partner))
    refuse(`Заказ клиента ${orderRef} — другого партнёра, чем контрагент реализации.`);
  if (low(doc["Организация_Key"]) !== low(party.org))
    refuse(`Заказ клиента ${orderRef} — другой организации: укажите её в organization.`);
  if (doc["Статус"] === "Закрыт")
    refuse(`Заказ клиента ${orderRef} закрыт: по закрытому заказу не отгружают.`);
  const orderCp = refOrEmpty(doc["Контрагент_Key"]);
  if (low(orderCp) !== low(party.counterparty))
    refuse(
      `Заказ клиента ${orderRef} оформлен на другого контрагента того же партнёра: проверьте counterpartyRef.`,
    );
  const orderContract = refOrEmpty(doc["Договор_Key"]);
  if (party.contract && orderContract && low(orderContract) !== low(party.contract))
    refuse(
      `Договор заказа клиента ${orderRef} не совпадает с contractRef: укажите в contractRef договор заказа.`,
    );
  return orderOf(orderRef, doc);
}

/**
 * Строки реализации по заказу (orderRef при создании): каждой — строка заказа с той же номенклатурой и
 * характеристикой, по порядку; по коду строки 1С списывает заказ. Позиции нет в заказе — отказ: реализация по заказу
 * отгружает только его строки. Правка строк уже созданной реализации заказ не читает и строки к нему не привязывает.
 */
export function linkOrderRows(rows: Row[], order: OrderToShip): Row[] {
  const free = [...order.rows];
  // Пустая характеристика — и отсутствующее поле, и пустой GUID строки заказа.
  const key = (r: Row) => `${low(r["Номенклатура_Key"])}|${characteristicOf(r)}`;
  return rows.map((r) => {
    const i = free.findIndex((o) => key(o) === key(r));
    const other = order.rows.filter((o) => low(o["Номенклатура_Key"]) === low(r["Номенклатура_Key"]));
    if (i < 0 && other.length && !other.some((o) => key(o) === key(r)))
      refuse(
        `Позиция ${String(r["Номенклатура_Key"])} ${characteristicOf(r) ? `с характеристикой ${characteristicOf(r)}` : "без характеристики"} в заказе клиента не найдена, там она — ` +
          `${[...new Set(other.map((o) => characteristicOf(o) || "без характеристики"))].join(", ")}: укажите characteristicRef строки как в заказе.`,
      );
    if (i < 0)
      refuse(
        `Позиции ${String(r["Номенклатура_Key"])} нет в заказе клиента (или она уже сопоставлена другой строке): реализация по заказу отгружает только его строки.`,
      );
    const [o] = free.splice(i, 1);
    if (Number(r["Количество"]) > Number(o!["Количество"]))
      refuse(
        `Позиция ${String(r["Номенклатура_Key"])}: в реализации ${String(r["Количество"])}, а в строке заказа ${String(o!["Количество"])} — сверх заказа не отгружают. Уменьшите количество или отгрузите остаток отдельной реализацией без orderRef.`,
      );
    return {
      ...r,
      ЗаказКлиента: order.ref,
      ЗаказКлиента_Type: `StandardODATA.${SALES_DOCS.customerOrder}`,
      КодСтроки: o!["КодСтроки"],
    };
  });
}

/**
 * Характеристики из заказа для строк реализации, где они не указаны: у товара в заказе ровно одна строка — выбирать не
 * из чего. Строк несколько — не угадываем (linkOrderRows откажет или сопоставит строку без характеристики).
 * taken — какие строки получили характеристику из заказа.
 */
export function withOrderCharacteristics<T extends SalesLine>(
  lines: readonly T[],
  order: Pick<OrderToShip, "rows">,
): { lines: T[]; taken: Set<SalesLine> } {
  const taken = new Set<SalesLine>();
  const out = lines.map((l) => {
    if (l.characteristicRef) return l;
    const own = order.rows.filter((r) => low(r["Номенклатура_Key"]) === low(refGuid(l.nomenclatureRef)));
    const characteristicRef = own.length === 1 ? characteristicOf(own[0]!) : "";
    if (!characteristicRef) return l;
    const filled = { ...l, characteristicRef };
    taken.add(filled);
    return filled;
  });
  return { lines: out, taken };
}

/**
 * Один этап оплаты на названную дату — самый частый вид графика у приобретений и заказов на живой УТ 11.5.
 * Дата не названа — этапов не пишем, 1С заполняет их сама.
 */
const PAYMENT_TERMS: Partial<Record<SalesKind, Row>> = {
  purchase: { ВариантОплаты: "КредитПослеПоступления", ВариантОтсчета: "ОтДатыОтгрузки" },
  supplierOrder: { ВариантОплаты: "КредитПослеПоступления", ВариантОтсчета: "ОтДатыЗаказа" },
  customerOrder: { ВариантОплаты: "КредитПослеОтгрузки", ВариантОтсчета: "ОтДатыЗаказа" },
};

const DAY = (d: string) => `${d.slice(0, 10)}T00:00:00`;

const orderedName = (names: Map<string, string>, ref: string) => {
  const name = [...names].find(([k]) => low(k) === low(ref))?.[1];
  return name ? `«${name}» (${ref})` : ref;
};

/** Характеристики строк: проверка и заметки. У услуг без них карточки не читаем — напоминать не о чем. */
const lineNotes = async (
  conn: Connection,
  set: string,
  lines: readonly SalesLine[],
  services: boolean,
): Promise<string[]> =>
  !lines.length || (services && !namesCharacteristic(lines)) ? [] : characteristicNotes(conn, set, lines);

/** Создание документа продаж или закупок УТ. */
export async function createTradeSales(
  conn: Connection,
  kind: SalesKind,
  input: SalesInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const set = SALES_DOCS[kind];
  const ops = SALES_OPS[kind];
  const op = input.operationKind ?? ops?.[0];
  if (ops && (!op || !ops.includes(op))) {
    const why = op && Object.hasOwn(SALES_EXCLUDED, op) ? SALES_EXCLUDED[op] : undefined;
    refuse(
      `Хозяйственная операция «${op}» ${why ? `не поддерживается: ${why}.` : "здесь не поддержана."} Поддержаны: ${ops.join(", ")}.`,
    );
  }
  const date = await docDate(conn, input.date);
  const notes: string[] = [];
  const rub = (await resolveCatalogItem(conn, ["Catalog_Валюты"], "Справочник «Валюты»", "643")).ref;

  // Счета-фактуры — на основании: организация и контрагент из документа-основания.
  if (kind === "issuedInvoice" || kind === "receivedInvoice") {
    if (!input.basisRef)
      refuse(
        `Счёт-фактура ${kind === "issuedInvoice" ? "выданный" : "полученный"} создаётся на основании документа: укажите basisRef.`,
      );
    const baseSet = input.basisSet ?? (kind === "issuedInvoice" ? SALES_DOCS.shipment : SALES_DOCS.purchase);
    // Имя основания задаёт пользователь: неизвестное — отказ до запроса, а не 404 от 1С.
    if (input.basisSet) await requirePublished(conn, input.basisSet, "Документ-основание");
    const base = await conn.client.getEntity<ODataEntity>(
      `${baseSet}(${odataGuid(refGuid(input.basisRef!))})?$format=json`,
    );
    if (base["Posted"] !== true) refuse("Документ-основание не проведён: сначала проведите его.");
    const head: Record<string, unknown> = {
      Date: date,
      Posted: false,
      Организация_Key: base["Организация_Key"],
      Контрагент: base["Контрагент_Key"],
      Контрагент_Type: "StandardODATA.Catalog_Контрагенты",
      Партнер_Key: base["Партнер_Key"],
      Валюта_Key: base["Валюта_Key"] ?? rub,
      КодВидаОперации: input.operationCode ?? "01",
      ДокументыОснования: [
        {
          LineNumber: 1,
          ДокументОснование: refGuid(input.basisRef!),
          ДокументОснование_Type: `StandardODATA.${baseSet}`,
        },
      ],
    };
    if (base["Договор_Key"] && !/^0{8}-/.test(String(base["Договор_Key"]))) {
      head["Договор"] = base["Договор_Key"];
      head["Договор_Type"] = "StandardODATA.Catalog_ДоговорыКонтрагентов";
    }
    if (kind === "issuedInvoice") {
      head["ДокументОснование"] = refGuid(input.basisRef!);
      head["ДокументОснование_Type"] = `StandardODATA.${baseSet}`;
      head["ДатаВыставления"] = date;
      if (input.comment) head["Комментарий"] = input.comment;
    } else {
      if (!input.incomingNumber || !input.incomingDate)
        refuse(
          "Счёт-фактура полученный: укажите incomingNumber и incomingDate — номер и дату счёта-фактуры поставщика.",
        );
      // Номер входящего счёта-фактуры в УТ — номер самого документа (отдельного поля нет).
      head["Number"] = input.incomingNumber;
      head["ДатаСоставления"] = DAY(input.incomingDate!);
    }
    const dup = await invoicesOnBasisNote(conn, set, baseSet, refGuid(input.basisRef!));
    if (dup) notes.push(dup);
    return createCore(conn, set, head, confirm, notes, () => undefined);
  }

  if (!input.counterpartyRef) refuse("Укажите counterpartyRef — контрагента.");
  const cp = refGuid(input.counterpartyRef!);
  const partner = await partnerOf(conn, cp);
  if (!partner) refuse("У контрагента нет партнёра: в Управлении торговлей документы ведутся по партнёру.");
  const org = await resolveOrgRef(conn, input.organization);
  if (input.orderRef && kind !== "shipment")
    refuse("orderRef — только у реализации: она отгружает заказ клиента.");
  const order = input.orderRef
    ? await orderToShip(conn, input.orderRef, {
        partner: partner!,
        org,
        counterparty: cp,
        contract: input.contractRef ? refGuid(input.contractRef) : undefined,
      })
    : undefined;
  const head: Record<string, unknown> = {
    Date: date,
    Posted: false,
    Организация_Key: org,
    Партнер_Key: partner,
    Контрагент_Key: cp,
    Валюта_Key: rub,
    ...(op ? { ХозяйственнаяОперация: op } : {}),
    ...(input.contractRef
      ? { Договор_Key: refGuid(input.contractRef) }
      : order?.contract
        ? { Договор_Key: order.contract }
        : {}),
    ...(input.comment ? { Комментарий: input.comment } : {}),
  };

  // Договор заказа проверен вместе с заказом; названный вызывающим сверяем с контрагентом и организацией.
  if (input.contractRef && !order)
    notes.push(
      ...(await checkContract(conn, {
        contract: input.contractRef,
        counterparty: cp,
        partner,
        organization: org,
      })),
    );

  // Банковский счёт организации: в счёте и заказах поле называется иначе, чем в накладных, у возврата клиента его нет.
  const docFields = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
  const bankField = ["БанковскийСчетОрганизации_Key", "БанковскийСчет_Key"].find((f) => docFields.has(f));
  if (bankField && input.orgBankAccount)
    Object.assign(head, await orgAccount(conn, org, input.orgBankAccount, bankField, notes));

  // Счёт клиенту в УТ — сумма и график оплаты, без строк товаров.
  if (kind === "invoice") {
    const lines = input.lines ?? [];
    if (namesCharacteristic(lines))
      refuse(
        "characteristicRef: счёт клиенту в Управлении торговлей хранит только сумму, без строк товаров — характеристику записать некуда. Уберите её.",
      );
    // Цена без НДС — налог сверху, как у остальных документов: счёт хранит только эту сумму.
    const withVat = (l: SalesLine): number => {
      const sum = l.quantity * l.price;
      return input.priceIncludesVat === false
        ? round2(sum) + vatAmount(round2(sum), RATE[l.vatRate]!.percent, false)
        : sum;
    };
    const total = round2(lines.reduce((a, l) => a + withVat(l), 0));
    if (!(total > 0)) refuse("Счёт клиенту: сумма по строкам должна быть больше нуля.");
    Object.assign(head, {
      СуммаДокумента: total,
      ЭтапыГрафикаОплаты: [
        {
          LineNumber: 1,
          ДатаПлатежа: DAY(input.paymentDueDate ?? date),
          ПроцентПлатежа: 100,
          СуммаПлатежа: total,
        },
      ],
    });
    if (input.basisSet && !input.basisRef)
      refuse("Счёт клиенту: baseDocumentEntity указан без basisRef — укажите и сам документ-основание.");
    if (input.basisRef) {
      const basisSet = input.basisSet ?? SALES_DOCS.shipment;
      await requirePublished(conn, basisSet, "Документ-основание");
      // Тип основания пишется по basisSet, а 1С ссылку не проверяет: чужой GUID дал бы битую ссылку (ревью #77).
      try {
        notes.push(...(await checkBasis(conn, basisSet, refGuid(input.basisRef), head, "basisRef")));
      } catch (e) {
        if (!(e instanceof NotFoundHere)) throw e;
        refuse(
          `Счёт клиенту: документ-основание ${input.basisRef} не найден среди ${basisSet === SALES_DOCS.customerOrder ? "заказов клиента" : "реализаций"}.` +
            (input.basisSet
              ? ""
              : ' Если это заказ клиента — укажите baseDocumentEntity: "Document_ЗаказКлиента".'),
        );
      }
      head["ДокументОснование"] = refGuid(input.basisRef);
      head["ДокументОснование_Type"] = `StandardODATA.${basisSet}`;
    }
    notes.push(
      "Счёт на оплату клиенту в Управлении торговлей хранит сумму и график оплаты, без строк товаров.",
    );
    if (input.lines?.some((l) => l.unit !== undefined))
      notes.push("unit не записан: строк в счёте нет, сумма — количество × цена, как они заданы.");
    return createCore(conn, set, head, confirm, notes, () => undefined);
  }

  if (input.services && input.lines?.some((l) => l.unit !== undefined))
    refuse("unit: у услуг и работ единица одна — уберите unit.");
  const converted = await convertUnits(conn, set, input.lines ?? []);
  notes.push(...converted.notes);
  const { lines, taken } = order
    ? withOrderCharacteristics(converted.lines, order)
    : { lines: converted.lines, taken: new Set<SalesLine>() };
  if (!lines.length) refuse("Укажите строки документа (lines).");
  const goods = !input.services;
  if (goods && !input.warehouse) refuse("Укажите склад (warehouse).");
  if (input.services && lines.some((l) => l.seriesRef)) refuse("У услуг серий нет.");
  const priceIncludesVat = input.priceIncludesVat ?? true;
  head["ЦенаВключаетНДС"] = priceIncludesVat;
  if (goods) head["Склад_Key"] = input.warehouse;

  const side: "client" | "supplier" =
    kind === "shipment" || kind === "returnFromCustomer" || kind === "customerOrder" ? "client" : "supplier";
  if (side === "client" || input.agreementRef) {
    // Соглашение проведённого заказа уже принято 1С: сверять его незачем.
    const a =
      !input.agreementRef && order?.agreement
        ? { ref: order.agreement }
        : await agreementOf(conn, side, partner!, org, input.agreementRef);
    head["Соглашение_Key"] = a.ref;
    if (a.note) notes.push(a.note);
  }
  // Налогообложение: у продаж 1С через OData его не заполняет; у закупок заполняет сама.
  if (side === "client") {
    const v = await vatTaxation(conn, set, org, input.vatTaxation);
    head["НалогообложениеНДС"] = v.value;
    if (v.note) notes.push(v.note);
  } else if (input.vatTaxation) head["НалогообложениеНДС"] = input.vatTaxation;

  // У взятых из заказа проверять нечего: заказ проведён с ними.
  notes.push(
    ...(await lineNotes(
      conn,
      set,
      lines.filter((l) => !taken.has(l)),
      input.services ?? false,
    )),
  );
  if (taken.size) {
    const names = await resolveNames(
      conn,
      CHARACTERISTICS_SET,
      [...taken].map((l) => l.characteristicRef!),
    );
    notes.push(
      `Характеристика не была указана — взята из заказа клиента: ${[...taken]
        .slice(0, 10)
        .map((l) => `${l.nomenclatureRef} — ${orderedName(names, l.characteristicRef!)}`)
        .join(", ")}${taken.size > 10 ? ` и ещё ${taken.size - 10}` : ""}.`,
    );
  }
  const rates = await rateRefs(conn, lines);
  if (head["НалогообложениеНДС"] === "ПродажаОблагаетсяНДС" && lines.some((l) => l.vatRate === "БезНДС"))
    notes.push("Организация продаёт с НДС, а у строк ставка «Без НДС» — проверьте vatRate.");
  const built = rows(lines, rates, {
    priceIncludesVat,
    warehouse: input.warehouse,
    services: input.services ?? false,
  });
  head["СуммаДокумента"] = built.total;
  head["Товары"] = order ? linkOrderRows(built.Товары, order) : built.Товары;
  if (order) {
    head["ЗаказКлиента"] = order.ref;
    head["ЗаказКлиента_Type"] = `StandardODATA.${SALES_DOCS.customerOrder}`;
    // Без признака «по заказам» 1С пишет продажу саму на себя, и заказ остаётся неотгруженным. С ним она проводит
    // реализацию, только если строки заказа в состоянии «Отгрузить» (живая УТ 11.5, 24.12.2026; у всех 42 отгруженных
    // строк рабочей базы так) — кроме заказов «как счёт» (живая КА 2.6).
    const codes = new Set((head["Товары"] as Row[]).map((r) => String(r["КодСтроки"])));
    const ready =
      order.asInvoice ||
      order.rows
        .filter((r) => codes.has(String(r["КодСтроки"])))
        .every((r) => String(r["ВариантОбеспечения"] ?? "").startsWith(TO_SHIP));
    const fields = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name) ?? []);
    if (ready) {
      if (fields.has("РеализацияПоЗаказам")) head["РеализацияПоЗаказам"] = true;
      if (order.settlement && fields.has("ПорядокРасчетов")) head["ПорядокРасчетов"] = order.settlement;
    } else
      notes.push(
        "Строки заказа не в состоянии «Отгрузить», и реализацию по заказу 1С не провела бы: продажа ссылается на заказ, но " +
          "не закрывает его — он останется в незакрытых. Чтобы закрывала, сначала переведите строки заказа в «Отгрузить» в 1С.",
      );
  }
  if (kind === "shipment" && (order?.deal || input.dealRef)) {
    if (order?.deal && input.dealRef && low(refGuid(input.dealRef)) !== low(order.deal))
      refuse("dealRef расходится со сделкой заказа: уберите dealRef — сделка берётся из заказа.");
    head["Сделка_Key"] = order?.deal ?? (await dealForDocument(conn, input.dealRef!, partner!));
  }
  if (built.Серии) head["Серии"] = built.Серии;

  if (kind === "shipment") {
    head["Статус"] = input.status ?? "Отгружено";
    // График оплаты 1С через OData не заполняет: одна строка, как у всех реализаций базы.
    head["ЭтапыГрафикаОплаты"] = [
      {
        LineNumber: 1,
        ВариантОплаты: "КредитПослеОтгрузки",
        ДатаПлатежа: DAY(input.paymentDueDate ?? date),
        СуммаПлатежа: built.total,
        ПроцентПлатежа: 100,
        СуммаВзаиморасчетов: built.total,
        Сдвиг: 0,
        ВариантОтсчета: "ОтДатыОтгрузки",
      },
    ];
    if (input.services)
      notes.push(
        "Услуги в Управлении торговлей продаются реализацией: акт выполненных работ эта конфигурация через OData не проводит.",
      );
  }
  if (kind === "customerOrder") {
    head["Статус"] = input.status ?? ORDER_STATUS;
    if (input.dealRef) head["Сделка_Key"] = await dealForDocument(conn, input.dealRef, partner!);
    if (input.shipDate) {
      const ship = DAY(input.shipDate);
      head["ДатаОтгрузки"] = ship;
      head["Товары"] = built.Товары.map((r) => ({ ...r, ВариантОбеспечения: TO_SHIP, ДатаОтгрузки: ship }));
    } else
      notes.push(
        "Дата отгрузки (shipDate) не указана: строки заказа не «к отгрузке», и реализация по нему заказ не закроет.",
      );
  }
  if (Object.hasOwn(PAYMENT_TERMS, kind) && input.paymentDueDate)
    head["ЭтапыГрафикаОплаты"] = [
      {
        LineNumber: 1,
        ...PAYMENT_TERMS[kind],
        ДатаПлатежа: DAY(input.paymentDueDate),
        ПроцентПлатежа: 100,
        СуммаПлатежа: built.total,
        ...(kind === "purchase" ? { СуммаВзаиморасчетов: built.total } : {}),
        Сдвиг: 0,
      },
    ];
  if ((kind === "customerOrder" || kind === "shipment") && input.delivery) {
    if (!goods) refuse("delivery — только для товаров: услуги не доставляют.");
    const delivery = await deliveryHead(conn, set, input.delivery, {
      partner: partner!,
      agreement: head["Соглашение_Key"] ? String(head["Соглашение_Key"]) : undefined,
      warehouse: input.warehouse!,
    });
    Object.assign(head, delivery.head);
    notes.push(...delivery.notes);
    const differs = order?.delivery && orderDeliveryNote(order.delivery, delivery.head);
    if (differs) notes.push(differs);
  } else if (order?.delivery)
    notes.push(
      "В заказе клиента указана доставка, в реализацию она сама не переносится: передайте delivery.",
    );
  if (kind === "supplierOrder") {
    head["Статус"] = input.status ?? "НеСогласован";
    if (input.arrivalDate) {
      const arrival = DAY(input.arrivalDate);
      Object.assign(head, { ПоступлениеОднойДатой: true, ДатаПоступления: arrival });
      head["Товары"] = built.Товары.map((r) => ({ ...r, ДатаПоступления: arrival }));
    } else if (head["Статус"] === "Подтвержден")
      notes.push(
        "Подтверждённому заказу поставщику нужна дата поступления (arrivalDate): без неё живая КА 2.6 его не провела.",
      );
  }
  if (kind === "returnToSupplier" || kind === "returnFromCustomer") {
    if (!input.basisRef)
      refuse(
        `Возврат ${kind === "returnToSupplier" ? "поставщику — укажите basisRef: приобретение" : "от клиента — укажите basisRef: реализацию"}, по которому возвращается товар.`,
      );
    const basis = refGuid(input.basisRef!);
    const basisSet = kind === "returnToSupplier" ? SALES_DOCS.purchase : SALES_DOCS.shipment;
    notes.push(...(await checkBasis(conn, basisSet, basis, head, "basisRef")));
    if (kind === "returnToSupplier") {
      head["ДокументПоступления_Key"] = basis;
      head["Товары"] = built.Товары.map((r) => ({ ...r, ДокументПоступления_Key: basis }));
    } else
      head["Товары"] = built.Товары.map((r) => ({
        ...r,
        ДокументРеализации: basis,
        ДокументРеализации_Type: `StandardODATA.${SALES_DOCS.shipment}`,
      }));
  }
  const sent = built.Серии?.length ?? 0;
  let asInvoice = false;
  const result = await createCore(conn, set, head, confirm, notes, (created) => {
    // Повтор выполненного создания: в журнале только ссылка, код и номер — сверять с ними нечего.
    if (created["_operation_replayed"] === true) return undefined;
    asInvoice =
      kind === "customerOrder" && created["ЭтоЗаказКакСчет"] === true && head["Статус"] !== "НеСогласован";
    return rowsSavedNote(sent, built.Товары, created);
  });
  return asInvoice ? orderAsInvoice(conn, set, result, input.status) : result;
}

const ORDER_STATUS = "КОбеспечению";

/** Повтор подтверждения заказа: ответ на создание мог потеряться до смены статуса, поэтому заказ читается заново. */
export async function finishOrderAsInvoice(
  conn: Connection,
  result: CallToolResult,
  args: Record<string, unknown>,
): Promise<CallToolResult> {
  const { ref, entitySet } = (result.structuredContent ?? {}) as { ref?: string; entitySet?: string };
  const status = typeof args.status === "string" ? args.status : undefined;
  if (!ref || entitySet !== SALES_DOCS.customerOrder) return result;
  return (await stillAsInvoice(conn, entitySet, ref, status ?? ORDER_STATUS))
    ? orderAsInvoice(conn, entitySet, result, status)
    : result;
}

/** Заказ остался с тем статусом, с которым создан, а база проводит его только «Не согласован». */
async function stillAsInvoice(conn: Connection, set: string, ref: string, sent: unknown): Promise<boolean> {
  if (sent === "НеСогласован") return false;
  const fields = (await conn.getMetadata()).entities.get(set)?.properties ?? [];
  if (!fields.some((p) => p.name === "ЭтоЗаказКакСчет")) return false;
  try {
    const order = await conn.client.getEntity(
      `${set}(${odataGuid(ref)})?$format=json&$select=ЭтоЗаказКакСчет,Статус,Posted`,
    );
    return order["ЭтоЗаказКакСчет"] === true && order["Posted"] !== true && order["Статус"] === sent;
  } catch {
    // Заказ создан; не прочитали статус — причину отказа назовёт проведение (orderPostingReason).
    return false;
  }
}

const AS_INVOICE =
  "В этой базе заказы ведутся в режиме «заказ как счёт»: 1С проводит их только со статусом «Не согласован»";

/**
 * Вероятная причина, по которой 1С не провела заказ клиента: «заказ как счёт» с другим статусом. Спрашивается только
 * после отказа 1С и сама ничего не запрещает: правило проверено на КА 2.6, в других базах оно может быть иным. Нужна и
 * тогда, когда ответ на создание потерялся, статус задал пользователь или заказ создан в 1С.
 */
export async function orderPostingReason(
  conn: Connection,
  entitySet: string,
  ref: string,
): Promise<string | undefined> {
  try {
    if (entitySet !== SALES_DOCS.customerOrder || !(await tradeSalesSet(conn, "customerOrder")))
      return undefined;
    const fields = (await conn.getMetadata()).entities.get(entitySet)?.properties ?? [];
    if (!fields.some((p) => p.name === "ЭтоЗаказКакСчет")) return undefined;
    const order = await conn.client.getEntity(
      `${entitySet}(${odataGuid(ref)})?$format=json&$select=ЭтоЗаказКакСчет,Статус,Posted`,
    );
    return order["Posted"] !== true && order["ЭтоЗаказКакСчет"] === true && order["Статус"] !== "НеСогласован"
      ? `Вероятная причина: ${AS_INVOICE}, а у этого заказа статус «${String(order["Статус"])}». Поменяйте его ` +
          '(write.entity.update_entity, fields: {"Статус": "НеСогласован"}) или режим в настройках продаж 1С.'
      : undefined;
  } catch {
    return undefined;
  }
}

/**
 * Проведение с пояснением отказа: вид ошибки остаётся прежним, к тексту добавляется известная причина. Таймаут и
 * обрыв связи — не отказ: 1С могла провести документ, поэтому причину не предполагаем (в том числе когда их
 * обернул журнал записи — исходная ошибка тогда в cause).
 */
export async function explainOrderRefusal<T>(
  conn: Connection,
  entitySet: string,
  ref: string,
  run: () => Promise<T>,
): Promise<T> {
  try {
    return await run();
  } catch (e) {
    const answered = (x: unknown) =>
      x instanceof ODataError && ["server", "bad_request", "unknown"].includes(x.kind);
    if (!(e instanceof ODataError) || !answered(e) || (e.cause instanceof ODataError && !answered(e.cause)))
      throw e;
    const why = await orderPostingReason(conn, entitySet, ref);
    if (!why) throw e;
    throw new ODataError({
      kind: e.kind,
      message: `${e.message} ${why}`,
      status: e.status,
      retryable: e.retryable,
      url: e.url,
      cause: e,
    });
  }
}

/**
 * База в режиме «заказ как счёт» (1С сама ставит признак новому заказу): такой заказ проводится только «Не
 * согласован», с другим статусом 1С отвечает «не удалось провести» без причины (живая КА 2.6.3.50). Статус по
 * умолчанию меняем, заданный пользователем — только предупреждаем.
 */
async function orderAsInvoice(
  conn: Connection,
  set: string,
  result: CallToolResult,
  asked: string | undefined,
): Promise<CallToolResult> {
  const sc = result.structuredContent as { ref?: string; notes?: string[] };
  const why = AS_INVOICE;
  let note = `${why}, поэтому заказ со статусом «${asked}» не проведётся. Режим меняют в настройках продаж 1С.`;
  if (!asked)
    try {
      await conn.client.patch(`${set}(${odataGuid(String(sc.ref))})?$format=json`, {
        Статус: "НеСогласован",
      });
      note = `${why} — такой и установлен.`;
    } catch (e) {
      note = outcomeUnknown(e)
        ? `${why}. Ответ 1С на смену статуса не получен: статус мог измениться. Перечитайте заказ перед проведением.`
        : `${why}, но установить его не удалось: поменяйте статус перед проведением (update_entity).`;
    }
  return ok({ ...sc, notes: [...(sc.notes ?? []), note] });
}

// ─── Проверка проведения ───

type Dir = "Receipt" | "Expense";
/** Что двигает документ: склад (направление) и расчёты с партнёром (регистр, направление). */
const MOVES: Partial<
  Record<SalesKind, { stock: Dir; party?: { register: string; dir: Dir; ops?: readonly string[] } }>
> = {
  shipment: {
    stock: "Expense",
    party: { register: "AccumulationRegister_РасчетыСКлиентами", dir: "Receipt" },
  },
  purchase: {
    stock: "Receipt",
    party: {
      register: "AccumulationRegister_РасчетыСПоставщиками",
      dir: "Expense",
      ops: ["ЗакупкаУПоставщика"],
    },
  },
  returnToSupplier: {
    stock: "Expense",
    party: {
      register: "AccumulationRegister_РасчетыСПоставщиками",
      dir: "Receipt",
      ops: ["ВозвратТоваровПоставщику"],
    },
  },
  returnFromCustomer: {
    stock: "Receipt",
    party: { register: "AccumulationRegister_РасчетыСКлиентами", dir: "Expense" },
  },
};
const STOCK = "AccumulationRegister_ТоварыНаСкладах";
const SERIES_REG = "AccumulationRegister_ДвиженияСерийТоваров";

async function recordsOf(
  conn: Connection,
  register: string,
  set: string,
  guid: string,
): Promise<ODataEntity[]> {
  try {
    const s = await conn.client.getEntity<ODataEntity>(
      `${register}(Recorder='${guid}', Recorder_Type='StandardODATA.${set}')?$format=json`,
    );
    return ((s["RecordSet"] as ODataEntity[] | undefined) ?? []).filter((r) => r["Active"] !== false);
  } catch (e) {
    if (e instanceof ODataError && e.kind === "not_found") return [];
    throw e;
  }
}
const qty = (n: number) => Math.round(n * 1000);
const cents = (n: number) => Math.round(n * 100);
const low = (v: unknown) => String(v ?? "").toLowerCase();
/** Непустая ссылка или "" (пустой GUID — тоже ""). */
const refOrEmpty = (v: unknown) => (v && !/^0{8}-/.test(String(v)) ? String(v) : "");
/** Ключ сверки склада: склад, товар и характеристика, если она есть. */
const stockKey = (r: ODataEntity) =>
  [low(r["Склад_Key"]), low(r["Номенклатура_Key"]), characteristicOf(r)].filter(Boolean).join(" ");
const empty = (v: unknown) => !v || /^0{8}-/.test(String(v));

/**
 * Проверка проведения документа продаж или закупок УТ: по складу — расход или приход по каждой позиции со складом в
 * строке, по расчётам — сумма документа, по сериям — количество каждой серии таблицы «Серии»; после отмены — пусто.
 * Счета, заказы и счета-фактуры — только состояние документа. undefined — не документ продаж и закупок УТ.
 */
export async function verifySalesMovements(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  const kind = (Object.keys(SALES_DOCS) as SalesKind[]).find((k) => SALES_DOCS[k] === entitySet);
  if (!kind || !(await tradeSalesSet(conn, kind))) return undefined;
  const spec = MOVES[kind];
  if (!spec)
    return {
      movementsNote:
        "Счёт, заказ и счёт-фактура движений по складу и расчётам не делают: проверено состояние документа.",
    };
  const guid = refGuid(ref);
  try {
    const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(${odataGuid(guid)})?$format=json`);
    const op = String(doc["ХозяйственнаяОперация"] ?? "");
    const party = spec.party && (!spec.party.ops || spec.party.ops.includes(op)) ? spec.party : undefined;
    const regs = [STOCK, ...(party ? [party.register] : []), SERIES_REG];
    const found: Record<string, ODataEntity[]> = {};
    for (const r of regs) found[r] = await recordsOf(conn, r, entitySet, guid);
    const mismatches: string[] = [];
    const notes: string[] = [];
    // Сколько сверок действительно выполнено: без единой признака «сверено» нет (ревью выпуска 5).
    let compared = 0;
    // Реализация не «Отгружено» (после смены статуса): какие движения ждать, коннектор не знает.
    const status = kind === "shipment" ? String(doc["Статус"] ?? "") : "";
    const unknownStatus = post && !!status && status !== "Отгружено";
    if (unknownStatus)
      notes.push(
        `Статус реализации «${status}»: какие движения ждать, коннектор не знает — склад и расчёты не сверялись.`,
      );
    // Ордерная схема: «в наличии» и серии меняют складские ордера, а не этот документ (как у складских документов).
    const goods = ((doc["Товары"] as ODataEntity[] | undefined) ?? []).map((r) =>
      String(r["Склад_Key"] ?? ""),
    );
    const ordered = post
      ? await orderedWarehouses(
          conn,
          goods,
          spec.stock === "Expense" ? "ПриОтгрузке" : "ПриПоступлении",
          String(doc["Date"] ?? ""),
        )
      : [];
    if (!post) {
      for (const [r, rows] of Object.entries(found))
        if (rows.length) mismatches.push(`после отмены проведения в ${r} осталось записей: ${rows.length}`);
    } else if (!ordered.length && !unknownStatus) {
      // Склад: позиции со складом в строке — у товаров он всегда в строке (без него 1С не проводит). Услуга со
      // складом в строке движения по складу не делает — её не ждём (ревью выпуска 5).
      const services = await serviceItems(conn, (doc["Товары"] as ODataEntity[] | undefined) ?? []);
      const want = new Map<string, number>();
      for (const r of (doc["Товары"] as ODataEntity[] | undefined) ?? []) {
        if (empty(r["Склад_Key"]) || services.has(low(r["Номенклатура_Key"]))) continue;
        const k = stockKey(r);
        want.set(k, (want.get(k) ?? 0) + qty(Number(r["Количество"] ?? 0)));
      }
      const got = new Map<string, number>();
      for (const r of found[STOCK]!) {
        const k = stockKey(r);
        const sign = r["RecordType"] === spec.stock ? 1 : -1;
        got.set(k, (got.get(k) ?? 0) + sign * qty(Number(r["ВНаличии"] ?? 0)));
      }
      for (const [k, n] of want) {
        const g = got.get(k) ?? 0;
        if (g !== n) mismatches.push(`склад ${k}: в регистре ${g / 1000}, в документе ${n / 1000}`);
        got.delete(k);
      }
      for (const [k, n] of got) if (n) mismatches.push(`склад ${k}: лишнее движение ${n / 1000}`);
      if (want.size || found[STOCK]!.length) compared++;
    }
    if (post && !unknownStatus) {
      if (party && !settlementInDocCurrency(found[party.register]!, doc)) notes.push(FOREIGN_NOTE);
      else if (party) {
        compared++;
        const sum = found[party.register]!.filter((r) => r["RecordType"] === party.dir).reduce(
          (a, r) => a + cents(Number(r["Сумма"] ?? 0)),
          0,
        );
        const amount = cents(Number(doc["СуммаДокумента"] ?? 0));
        if (sum !== amount) mismatches.push(`${party.register}: ${sum / 100}, в документе ${amount / 100}`);
      }
      if (!ordered.length) {
        const records = found[SERIES_REG]!;
        // Одна серия у двух характеристик — две строки документа. Есть ли характеристика в регистре, видно по записям:
        // в снимках схем этого регистра нет.
        const byCharacteristic = records.some((r) => "Характеристика_Key" in r);
        const key = (r: ODataEntity) =>
          [low(r["Серия_Key"]), byCharacteristic ? characteristicOf(r) : ""].filter(Boolean).join(" ");
        const sum = (list: readonly ODataEntity[]) => {
          const m = new Map<string, number>();
          for (const r of list) m.set(key(r), (m.get(key(r)) ?? 0) + qty(Number(r["Количество"] ?? 0)));
          return m;
        };
        const got = sum(records);
        for (const [k, n] of sum((doc["Серии"] as ODataEntity[] | undefined) ?? [])) {
          compared++;
          const g = got.get(k) ?? 0;
          if (g !== n) mismatches.push(`серия ${k}: в регистре серий ${g / 1000}, в документе ${n / 1000}`);
        }
      }
    }
    const matched = !mismatches.length;
    if (ordered.length)
      notes.unshift(
        `Склад с ордерной схемой (${ordered.join(", ")}): товар и серии меняют складские ордера, а не этот ` +
          "документ — движения по складу не сверялись.",
      );
    if (post && !compared) notes.push("Сверять было нечего: проверено состояние документа.");
    return {
      ...(notes.length ? { movementsNote: notes.join(" ") } : {}),
      // Ни одной выполненной сверки (ордерный склад без расчётов, неизвестный статус, пустые строки) — признака нет.
      ...(post && !compared ? {} : { movementsVerified: matched }),
      movements: {
        register: regs.join(", "),
        found: Object.values(found).reduce((a, r) => a + r.length, 0),
        ...(matched ? {} : { mismatches: mismatches.slice(0, 20) }),
      },
      ...(matched
        ? {}
        : {
            verified: false,
            note: post
              ? "Документ проведён, но движения по складу, расчётам или сериям не совпали со строками. Проверьте документ в 1С; отменить проведение — write.document.post_document с post=false."
              : "Проведение отменено, но движения документа остались. Проверьте его в 1С.",
          }),
    };
  } catch (e) {
    return {
      movementsVerified: false,
      verified: false,
      note: `Действие выполнено, но движения прочитать не удалось (${e instanceof Error ? e.message : String(e)}). Проверьте документ в 1С, прежде чем повторять.`,
    };
  }
}

/** Позиции-услуги среди строк: ТипНоменклатуры «Услуга» или «Работа». Поле не опубликовано — услуг нет. */
async function serviceItems(conn: Connection, rows: readonly ODataEntity[]): Promise<Set<string>> {
  const props = new Set(
    (await conn.getMetadata()).entities.get("Catalog_Номенклатура")?.properties.map((p) => p.name) ?? [],
  );
  const out = new Set<string>();
  if (!props.has("ТипНоменклатуры")) return out;
  for (const ref of new Set(
    rows.map((r) => low(r["Номенклатура_Key"])).filter((r) => r && !/^0{8}-/.test(r)),
  )) {
    const item = await conn.client.getEntity<ODataEntity>(
      `Catalog_Номенклатура(${odataGuid(ref)})${buildQuery({ select: ["ТипНоменклатуры"] })}`,
    );
    if (["Услуга", "Работа"].includes(String(item["ТипНоменклатуры"] ?? ""))) out.add(ref);
  }
  return out;
}

// ─── Правка строк, копия и поля ───

/** Документы со строками товаров, которые коннектор умеет править. */
const LINE_KINDS: readonly SalesKind[] = [
  "shipment",
  "purchase",
  "returnToSupplier",
  "returnFromCustomer",
  "customerOrder",
  "supplierOrder",
];

/** Кинд документа продаж или закупок УТ, если коннектор умеет его править; undefined — Бухгалтерия, как раньше. */
export async function tradeSalesEditKind(
  conn: Connection,
  entitySet: string,
): Promise<SalesKind | undefined> {
  const kind = (Object.keys(SALES_DOCS) as SalesKind[]).find((k) => SALES_DOCS[k] === entitySet);
  return kind && (await tradeSalesSet(conn, kind)) ? kind : undefined;
}

type Row = Record<string, unknown>;
const rowsOf = (doc: ODataEntity, t: string) => (doc[t] as Row[] | undefined) ?? [];
const renumber = (r: Row[]) => r.map((x, i) => ({ ...x, LineNumber: i + 1 }));
const POSTED =
  "Документ проведён. Сначала отмените проведение (write.document.post_document с post=false), затем меняйте его. Ничего не записано.";
const readDoc = (conn: Connection, set: string, ref: string) =>
  conn.client.getEntity<ODataEntity>(`${set}(${odataGuid(refGuid(ref))})?$format=json`);

/**
 * Итог документа и единственный этап графика оплаты — по строкам (сумма с НДС). Несколько этапов — разнести сумму
 * нельзя, отказ.
 */
function totals(doc: ODataEntity, rowsAfter: Row[]): Row | string {
  const total = round2(rowsAfter.reduce((a, r) => a + Number(r["СуммаСНДС"] ?? r["Сумма"] ?? 0), 0));
  const out: Row = { СуммаДокумента: total };
  const plan = rowsOf(doc, "ЭтапыГрафикаОплаты");
  if (plan.length > 1)
    return "В графике оплаты несколько этапов: как разнести новую сумму — не определить. Измените документ в 1С.";
  if (plan.length === 1) {
    const p = Object.fromEntries(
      Object.entries(plan[0]!).filter(([k]) => !k.includes("@") && k !== "Ref_Key"),
    );
    out["ЭтапыГрафикаОплаты"] = [
      { ...p, СуммаПлатежа: total, ...("СуммаВзаиморасчетов" in p ? { СуммаВзаиморасчетов: total } : {}) },
    ];
  }
  return out;
}

/** Новые строки по позициям — той же сборкой, что при создании; основание возврата — как у документа. */
async function builtRows(
  conn: Connection,
  kind: SalesKind,
  doc: ODataEntity,
  lines: readonly SalesLine[],
): Promise<ReturnType<typeof rows> & { notes: string[] }> {
  const warehouse = empty(doc["Склад_Key"]) ? undefined : String(doc["Склад_Key"]);
  // Склады в строках разные, в шапке пусто (документ заведён в 1С): склад новой строки не угадать (ревью выпуска 5).
  if (!warehouse && rowsOf(doc, "Товары").some((r) => !empty(r["Склад_Key"])))
    refuse(
      "Склад в шапке документа не указан, а у строк он свой: какой склад у новой строки, коннектор не знает. Измените строки в 1С.",
    );
  // Без склада строки собираются как услуги, а у них единицы нет: «500 м» записалось бы без единицы.
  if (!warehouse && lines.some((l) => l.unit !== undefined))
    refuse(
      "unit: в документе не указан склад, и строки записываются как услуги — у них единица одна. Уберите unit или укажите склад.",
    );
  const converted = await convertUnits(conn, SALES_DOCS[kind], lines);
  const notes = [...converted.notes, ...(await lineNotes(conn, SALES_DOCS[kind], lines, !warehouse))];
  const built = rows(converted.lines, await rateRefs(conn, lines), {
    priceIncludesVat: doc["ЦенаВключаетНДС"] !== false,
    warehouse,
    services: !warehouse,
  });
  const first = rowsOf(doc, "Товары")[0] ?? {};
  if (kind === "returnToSupplier" && !empty(doc["ДокументПоступления_Key"]))
    built.Товары = built.Товары.map((r) => ({
      ...r,
      ДокументПоступления_Key: doc["ДокументПоступления_Key"],
    }));
  if (kind === "returnFromCustomer" && first["ДокументРеализации"])
    built.Товары = built.Товары.map((r) => ({
      ...r,
      ДокументРеализации: first["ДокументРеализации"],
      ДокументРеализации_Type: first["ДокументРеализации_Type"],
    }));
  return { ...built, notes };
}

const ORDER_LINK = ["ЗаказКлиента", "ЗаказКлиента_Type", "КодСтроки"] as const;
const itemKey = (r: Row) => `${low(r["Номенклатура_Key"])}|${characteristicOf(r)}`;
const isToShip = (r: Row) => String(r["ВариантОбеспечения"] ?? "").startsWith(TO_SHIP);
/**
 * Строка реализации закрывает строку заказа: есть ссылка и код строки. Одной ссылки мало: добавленной строке 1С сама
 * подставляет заказ из шапки, а код оставляет нулевым (живая УТ 11.5, 24.12.2026).
 */
const fromOrder = (r: Row) => !!refOrEmpty(r["ЗаказКлиента"]) && Number(r["КодСтроки"]) > 0;
/** Реализация по заказу: признак или заказ в шапке. */
const saleByOrder = (kind: SalesKind, doc: Row) =>
  kind === "shipment" && (doc["РеализацияПоЗаказам"] === true || !!refOrEmpty(doc["ЗаказКлиента"]));

/**
 * Связь с заказом у строк, которыми заменяют прежние: реализация сохраняет ссылку на строку заказа, заказ — состояние
 * «Отгрузить» с датой. Берётся у прежней строки с той же позицией, каждая — один раз; заказ при этом не читается.
 * Добавленная строка связь не получает: прежние уже заняты.
 */
function carryOrderLinks(
  kind: SalesKind,
  doc: Row,
  before: readonly Row[],
  added: readonly Row[],
  replaced: boolean,
): Row[] {
  const free = replaced ? [...before] : [];
  const take = (r: Row, fits: (o: Row) => boolean) => {
    const i = free.findIndex((o) => itemKey(o) === itemKey(r) && fits(o));
    return i < 0 ? undefined : free.splice(i, 1)[0]!;
  };
  if (saleByOrder(kind, doc))
    return added.map((r) => {
      const old = take(r, fromOrder);
      return old ? { ...r, ...Object.fromEntries(ORDER_LINK.map((k) => [k, old[k]])) } : r;
    });
  if (kind !== "customerOrder" || !before.some(isToShip)) return [...added];
  const uniform = before.every(
    (r) =>
      isToShip(r) &&
      r["ВариантОбеспечения"] === before[0]!["ВариантОбеспечения"] &&
      r["ДатаОтгрузки"] === before[0]!["ДатаОтгрузки"],
  );
  return added.map((r) => {
    const old = take(r, () => true);
    const from = old ? (isToShip(old) ? old : undefined) : uniform ? before[0]! : undefined;
    return from
      ? { ...r, ВариантОбеспечения: from["ВариантОбеспечения"], ДатаОтгрузки: from["ДатаОтгрузки"] }
      : r;
  });
}

/**
 * Согласованность с заказом решается один раз, по готовым строкам, — одинаково для замены, добавления и удаления.
 * Ни одной строки из заказа — это обычная продажа: ни признака, ни заказа в шапке (так у всех 1496 таких
 * реализаций копии рабочей УТ). Порядок расчётов не трогаем: «ПоЗаказам» у обычных продаж бывает — он из соглашения.
 */
export function orderState(
  kind: SalesKind,
  doc: Row,
  before: readonly Row[],
  next: Row[],
): { rows: Row[]; fields: Row; note?: string } {
  if (saleByOrder(kind, doc)) {
    const loose = next.filter((r) => !fromOrder(r)).length;
    if (loose < next.length)
      return loose
        ? { rows: next, fields: {}, note: `Строк не из заказа: ${loose}. Заказ клиента они не закрывают.` }
        : { rows: next, fields: {} };
    return {
      rows: next.map((r) =>
        "ЗаказКлиента" in r ? { ...r, ЗаказКлиента: "", ЗаказКлиента_Type: "StandardODATA.Undefined" } : r,
      ),
      fields: {
        ...("РеализацияПоЗаказам" in doc ? { РеализацияПоЗаказам: false } : {}),
        ...("ЗаказКлиента" in doc ? { ЗаказКлиента: "", ЗаказКлиента_Type: "StandardODATA.Undefined" } : {}),
      },
      note: "Позиций заказа в реализации не осталось: это обычная продажа, ссылка на заказ снята, заказ она не закроет.",
    };
  }
  const waiting = next.filter((r) => !isToShip(r)).length;
  return kind === "customerOrder" && before.some(isToShip) && waiting
    ? {
        rows: next,
        fields: {},
        note: `Строк без состояния «Отгрузить»: ${waiting}. Реализация по заказу их не закроет — настройте обеспечение в 1С.`,
      }
    : { rows: next, fields: {} };
}

export type SalesLineOp =
  | { op: "replace"; lines: SalesLine[] }
  | { op: "add"; line: SalesLine }
  | { op: "remove"; lineNumber: number };

/**
 * Строки документа продаж или закупок УТ: замена, добавление, удаление. Прежние строки при добавлении остаются со
 * всеми полями, которые заполнила 1С; серии идут вместе со строкой (неоднозначно — отказ); итог и график оплаты
 * пересчитываются; только непроведённые. Запись делает patch, сверку строк — rowsCheck (trade-edit).
 */
const DISCOUNT_FIELDS = [
  "ПроцентРучнойСкидки",
  "СуммаРучнойСкидки",
  "ПроцентАвтоматическойСкидки",
  "СуммаАвтоматическойСкидки",
];

export async function editTradeSalesLines(
  conn: Connection,
  set: string,
  kind: SalesKind,
  ref: string,
  edit: SalesLineOp,
  patch: (fields: Row, check: { before: number; expected: number }) => Promise<CallToolResult>,
): Promise<CallToolResult> {
  if (!LINE_KINDS.includes(kind))
    refuse(
      "У счёта на оплату и счёта-фактуры строк товаров нет: меняйте документ-основание или создайте новый.",
    );
  const doc = await readDoc(conn, set, ref);
  if (doc["Posted"] === true) refuse(POSTED.replace(" Ничего не записано.", ""));
  const before = rowsOf(doc, "Товары");
  const series = rowsOf(doc, "Серии");
  let next: Row[];
  let nextSeries: Row[] | undefined;
  let notes: string[] = [];
  if (edit.op === "replace") {
    await refuseLostCharacteristics(conn, before, edit.lines);
    const b = await builtRows(conn, kind, doc, edit.lines);
    next = carryOrderLinks(kind, doc, before, b.Товары, true);
    notes = b.notes;
    if (before.some((r) => DISCOUNT_FIELDS.some((f) => Number(r[f] ?? 0))))
      notes = [
        ...notes,
        "В прежних строках были скидки: при замене они не переносятся, сумма — количество × цена. Чтобы сохранить их, меняйте строки по одной (add_document_line, remove_document_line).",
      ];
    nextSeries = b.Серии ?? (series.length ? [] : undefined);
  } else if (edit.op === "add") {
    const b = await builtRows(conn, kind, doc, [edit.line]);
    next = renumber([...before, ...carryOrderLinks(kind, doc, before, b.Товары, false)]);
    notes = b.notes;
    nextSeries = b.Серии ? renumber([...series, ...b.Серии]) : undefined;
  } else {
    if (edit.lineNumber > before.length) refuse(`В документе всего ${before.length} строк(и).`);
    const removed = before[edit.lineNumber - 1]!;
    next = renumber(before.filter((_, i) => i + 1 !== edit.lineNumber));
    if (!next.length)
      refuse("Нельзя удалить последнюю строку — в документе должна остаться хотя бы одна позиция.");
    const left = seriesWithout(series, removed, next);
    if (left === "ambiguous")
      return refuse(
        "У этой позиции есть серии, а сама позиция — ещё в другой строке: какие серии убрать, не определить. Замените строки целиком.",
      );
    if (left) nextSeries = renumber(left);
  }
  const t = totals(doc, next);
  if (typeof t === "string") refuse(t);
  const order = orderState(kind, doc, before, next);
  const fields: Row = {
    Товары: order.rows,
    ...order.fields,
    ...(t as Row),
    ...(nextSeries ? { Серии: nextSeries } : {}),
  };
  return withNotes(await patch(fields, { before: before.length, expected: next.length }), [
    ...notes,
    ...(order.note ? [order.note] : []),
  ]);
}

/** Поля шапки документов продаж и закупок УТ, которые можно менять и задавать копии. */
const SALES_EDITABLE = new Set([
  "Комментарий",
  "Date",
  "Статус",
  "Подразделение_Key",
  "Менеджер_Key",
  "Договор_Key",
  "НазначениеПлатежа",
]);
export function salesWhitelistRefusal(fields: Record<string, unknown>): string | undefined {
  const bad = Object.keys(fields).filter((k) => !SALES_EDITABLE.has(k));
  return bad.length
    ? `Поля ${bad.join(", ")} в документе продаж или закупок Управления торговлей коннектор не меняет: от них зависят ` +
        `расчёты и строки. Можно: ${[...SALES_EDITABLE].join(", ")}; строки — инструментами строк документа. Ничего не записано.`
    : undefined;
}
export async function salesPostedRefusal(
  conn: Connection,
  set: string,
  ref: string,
): Promise<string | undefined> {
  return (await readDoc(conn, set, ref))["Posted"] === true ? POSTED : undefined;
}

/** Не копируются: объекты расчётов, расшифровка и виды запасов (1С заполнит), связи с исходными документами. */
const SALES_NOT_COPIED = new Set([
  "ВидыЗапасов",
  "РасшифровкаПлатежа",
  "ИдентификаторПлатежа",
  "ДокументОснование",
  "ДокументОснование_Type",
  "ЗаказКлиента",
  "ЗаказКлиента_Type",
  "РеализацияПоЗаказам",
  "Автор_Key",
  "Автор",
  "ДополнительныеРеквизиты",
  "ШтрихкодыУпаковок",
  "ОбъектРасчетов_Key",
]);
const SALES_ROW_NOT_COPIED = new Set([
  "ОбъектРасчетов_Key",
  "АналитикаУчетаНоменклатуры_Key",
  "ИдентификаторСтроки",
  "КодСтроки",
  "ЗаказКлиента",
  "ЗаказКлиента_Type",
]);

/** Копия документа продаж или закупок УТ: непроведённая, новая дата, правка количества строк — пропорционально суммам. */
export async function copyTradeSales(
  conn: Connection,
  set: string,
  kind: SalesKind,
  ref: string,
  input: {
    date?: string | undefined;
    fields?: Record<string, unknown> | undefined;
    lines?: Array<{ lineNumber: number; fields: Record<string, unknown> }> | undefined;
  },
  confirm: boolean,
  strip: (e: ODataEntity) => Record<string, unknown>,
): Promise<CallToolResult> {
  if (!LINE_KINDS.includes(kind))
    refuse("Счёт на оплату и счёт-фактуру не копируют: создайте новый на основании документа.");
  const bad = salesWhitelistRefusal(input.fields ?? {});
  if (bad) throw new InputError(bad);
  const badRow = (input.lines ?? []).flatMap((l) => Object.keys(l.fields).filter((k) => k !== "Количество"));
  if (badRow.length)
    refuse(
      `В копии у строки меняется только Количество (суммы — пропорционально); не меняются: ${[...new Set(badRow)].join(", ")}.`,
    );
  const source = await readDoc(conn, set, ref);
  const base = strip(source);
  const payload: Row = {};
  for (const [k, v] of Object.entries(base)) if (!SALES_NOT_COPIED.has(k)) payload[k] = v;
  // Копия реализации по заказу заказ не закрывает — и расчёты по заказу ей не подходят.
  if (source["РеализацияПоЗаказам"] === true && payload["ПорядокРасчетов"] === "ПоЗаказам")
    delete payload["ПорядокРасчетов"];
  const strow = (r: Row) =>
    Object.fromEntries(Object.entries(r).filter(([k]) => !SALES_ROW_NOT_COPIED.has(k)));
  const lines = rowsOf(base as ODataEntity, "Товары").map(strow);
  const packNotes: string[] = [];
  for (const l of input.lines ?? []) {
    const r = lines[l.lineNumber - 1];
    if (!r) refuse(`В документе-образце нет строки ${l.lineNumber}.`);
    const q = Number(l.fields["Количество"]);
    if (!(q > 0)) refuse("Количество должно быть больше нуля.");
    const was = Number(r!["Количество"] || 1);
    const k = q / was;
    // Скидки суммой — пропорционально, иначе цена × количество − скидка разошлась бы с суммой (ревью выпуска 5).
    for (const f of [
      "Сумма",
      "СуммаНДС",
      "СуммаСНДС",
      "СуммаВзаиморасчетов",
      "СуммаРучнойСкидки",
      "СуммаАвтоматическойСкидки",
    ])
      if (f in r!) r![f] = round2(Number(r![f]) * k);
    r!["Количество"] = q;
    // Строка в метрах или упаковках: количество в них меняется вместе с количеством в единице хранения.
    if ("КоличествоУпаковок" in r!) {
      const packs = copiedPacks(r!, was, q, l.lineNumber);
      r!["КоличествоУпаковок"] = packs.quantity;
      if (packs.note) packNotes.push(packs.note);
    }
  }
  payload["Товары"] = lines;
  if (payload["Серии"]) payload["Серии"] = rowsOf(base as ODataEntity, "Серии").map(strow);
  const date = await docDate(conn, input.date);
  payload["Date"] = date;
  payload["Posted"] = false;
  // Дата отгрузки образца в прошлом сделала бы копию заказа сразу просроченной.
  let shipMoved = false;
  if (kind === "customerOrder")
    for (const r of [payload, ...lines]) {
      const ship = String(r["ДатаОтгрузки"] ?? "");
      if (!ship || ship.startsWith("0001") || ship.slice(0, 10) >= date.slice(0, 10)) continue;
      r["ДатаОтгрузки"] = DAY(date);
      shipMoved = true;
    }
  const plan = rowsOf(base as ODataEntity, "ЭтапыГрафикаОплаты")
    .map(strow)
    .map((p) => ({ ...p, ДатаПлатежа: DAY(date) }));
  const t = totals({ ...source, ЭтапыГрафикаОплаты: plan }, lines);
  if (typeof t === "string") refuse(t);
  Object.assign(payload, t, input.fields ?? {});
  const sent = rowsOf(payload as ODataEntity, "Серии").length;
  return createCore(
    conn,
    set,
    payload,
    confirm,
    [
      ...packNotes,
      "Копия — без объектов расчётов, видов запасов и связей образца: 1С заполнит их при записи; дата оплаты — по новой дате.",
      ...(shipMoved ? ["Дата отгрузки образца прошла: в копии — дата нового заказа."] : []),
      ...(sent && input.lines?.length
        ? ["Серии скопированы как в образце: если менялось количество, проверьте серии."]
        : []),
    ],
    (created) => seriesSavedNote(sent, created),
  );
}
