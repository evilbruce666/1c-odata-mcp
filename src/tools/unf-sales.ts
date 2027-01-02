import type { CallToolResult } from "@modelcontextprotocol/server";
import { round2 as money, vatAmount } from "../odata/money.js";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { unfRetail } from "../odata/configuration.js";
import { findCountry, findCustomsDeclaration } from "./receipt-line.js";
import { requireEntity } from "../odata/publication.js";
import { ODataError } from "../odata/errors.js";
import { EMPTY_REF } from "../odata/pricing.js";
import { and, buildQuery, odataGuid } from "../odata/query.js";
import { readByRefs as readRefs } from "../odata/accounting.js";
import { fail } from "./_shared.js";
import { NO_CHARACTERISTICS_RETAIL, namesCharacteristic } from "./characteristic.js";
import { createCore, docDate, findCatalogObject, resolveOrgRef } from "./write-core.js";

/**
 * Накладные 1С:Розница 3.0 и УНФ: поступление и возврат от покупателя — «Приходная накладная», отгрузка и возврат
 * поставщику — «Расходная накладная»; что именно — вид операции. Хозяйственную операцию, подразделение, валюту,
 * налогообложение, «положение» реквизитов, склад строки и сумму документа 1С заполняет сама при записи (живая rtl,
 * 17.12.2026: приходная накладная из шапки, договора, склада и строк провелась — остатки, «Запасы», расчёты с
 * поставщиком, «Закупки», проводка Дт запасы Кт расчёты). Договор 1С не подставляет — его выбирает коннектор.
 */

export type UnfGoodsKind =
  | "purchase"
  | "shipment"
  | "returnFromCustomer"
  | "returnToSupplier"
  | "customerOrder"
  | "invoice"
  | "supplierOrder"
  | "supplierInvoice";

export interface Spec {
  set: string;
  /** Вид операции; у счёта на оплату его нет. */
  operation?: string;
  contract: string;
  label: string;
  /** Документ-основание возврата. */
  basis?: string;
  /** Поле склада в шапке; у счёта склада нет. */
  warehouseField?: string;
  /** Номенклатура строки составная (Номенклатура + Номенклатура_Type) — заказ покупателя. */
  compositeItem?: boolean;
  /** Документ без движений по складу и расчётам: сверки после проведения нет. */
  noMovements?: boolean;
  /** Дата отгрузки или поступления в шапке: без неё заказ не проводится («Период не может быть пустым»). */
  dueField?: string;
}

export const SPEC: Record<UnfGoodsKind, Spec> = {
  purchase: {
    set: "Document_ПриходнаяНакладная",
    operation: "ПоступлениеОтПоставщика",
    contract: "СПоставщиком",
    label: "Приходная накладная",
    warehouseField: "СтруктурнаяЕдиница_Key",
  },
  returnFromCustomer: {
    set: "Document_ПриходнаяНакладная",
    operation: "ВозвратОтПокупателя",
    contract: "СПокупателем",
    label: "Приходная накладная (возврат от покупателя)",
    basis: "Document_РасходнаяНакладная",
    warehouseField: "СтруктурнаяЕдиница_Key",
  },
  shipment: {
    set: "Document_РасходнаяНакладная",
    operation: "ПродажаПокупателю",
    contract: "СПокупателем",
    label: "Расходная накладная",
    warehouseField: "СтруктурнаяЕдиница_Key",
  },
  returnToSupplier: {
    set: "Document_РасходнаяНакладная",
    operation: "ВозвратПоставщику",
    contract: "СПоставщиком",
    label: "Расходная накладная (возврат поставщику)",
    basis: "Document_ПриходнаяНакладная",
    warehouseField: "СтруктурнаяЕдиница_Key",
  },
  // Заказы и счёт (живая rtl, 17.12.2026): хозяйственную операцию, состояние, вид заказа, подразделение 1С ставит
  // сама; номенклатура строки заказа покупателя — составная, без типа 1С строку оставляла пустой.
  customerOrder: {
    set: "Document_ЗаказПокупателя",
    operation: "ЗаказНаПродажу",
    contract: "СПокупателем",
    label: "Заказ покупателя",
    warehouseField: "СтруктурнаяЕдиницаРезерв_Key",
    compositeItem: true,
    noMovements: true,
    dueField: "ДатаОтгрузки",
  },
  invoice: {
    set: "Document_СчетНаОплату",
    contract: "СПокупателем",
    label: "Счёт на оплату",
    noMovements: true,
  },
  supplierInvoice: {
    set: "Document_СчетНаОплатуПоставщика",
    contract: "СПоставщиком",
    label: "Счёт на оплату поставщика",
    noMovements: true,
  },
  supplierOrder: {
    set: "Document_ЗаказПоставщику",
    operation: "ЗаказНаЗакупку",
    contract: "СПоставщиком",
    label: "Заказ поставщику",
    warehouseField: "СтруктурнаяЕдиницаРезерв_Key",
    noMovements: true,
    dueField: "ДатаПоступления",
  },
};

/** Наборы документов Розницы, которые создаёт коннектор, — для допуска записи, проведения и пометки. */
export const UNF_GOODS_SETS = new Set(Object.values(SPEC).map((s) => s.set));
/** Заказы и счёт: проведение без сверки движений (склад и расчёты они не меняют). */
const NO_MOVEMENT_SETS = new Set(
  Object.values(SPEC)
    .filter((s) => s.noMovements)
    .map((s) => s.set),
);

/** Ставка инструментов (НДС20…) → вид ставки и процент справочника «Ставки НДС» Розницы. */
export const RATE: Record<string, { kind: string; pct: number }> = {
  БезНДС: { kind: "БезНДС", pct: 0 },
  НДС0: { kind: "Нулевая", pct: 0 },
  НДС5: { kind: "ПониженнаяУСН", pct: 5 },
  НДС7: { kind: "ОбщаяУСН", pct: 7 },
  НДС10: { kind: "Пониженная", pct: 10 },
  НДС20: { kind: "Общая", pct: 20 },
  НДС22: { kind: "Общая", pct: 22 },
};

export interface UnfGoodsLine {
  nomenclatureRef: string;
  quantity: number;
  price: number;
  vatRate: string;
  content?: string | undefined;
  seriesRef?: string | undefined;
  /** Характеристика номенклатуры строки (Catalog_ХарактеристикиНоменклатуры этой позиции или её категории). */
  characteristicRef?: string | undefined;
  /** Номер ГТД — существующий элемент «Номера ГТД» по коду («рег. номер/№ товара») или регистрационному номеру. */
  customsDeclaration?: string | undefined;
  /** Страна происхождения — код или название «Стран мира». */
  country?: string | undefined;
}

export interface UnfGoodsInput {
  organization?: string | undefined;
  counterpartyRef: string;
  contractRef?: string | undefined;
  warehouse?: string | undefined;
  date?: string | undefined;
  sumIncludesVat: boolean;
  lines: UnfGoodsLine[];
  comment?: string | undefined;
  basisRef?: string | undefined;
  /** Поля шапки, которые инструмент задал явно (входящий номер и дата счёта поставщика…). */
  header?: Record<string, string> | undefined;
}

/** Объекты по Ref_Key, ключи — в нижнем регистре. */
async function readByRefs(
  conn: Connection,
  set: string,
  refs: readonly string[],
  select: string[],
): Promise<Map<string, ODataEntity>> {
  const found = await readRefs(conn, set, refs, select);
  return new Map([...found].map(([k, v]) => [k.toLowerCase(), v]));
}
const guid = (s: string): string => s.trim().replace(/[{}']/g, "").toLowerCase();

/** Ставки НДС Розницы по виду и проценту: одна на пару, иначе отказ. */
export async function vatRefs(conn: Connection, rates: readonly string[]): Promise<Map<string, string>> {
  const { value } = await conn.client.getCollection<ODataEntity>(
    `Catalog_СтавкиНДС${buildQuery({
      filter: "DeletionMark eq false",
      select: ["Ref_Key", "Description", "ВидСтавкиНДС", "Ставка"],
    })}`,
  );
  const out = new Map<string, string>();
  for (const rate of new Set(rates)) {
    const want = RATE[rate];
    if (!want) throw new InputError(`Ставка ${rate} в Рознице не поддержана. Ничего не записано.`);
    const found = value.filter((r) => r["ВидСтавкиНДС"] === want.kind && Number(r["Ставка"]) === want.pct);
    if (found.length !== 1)
      throw new InputError(
        `Ставка ${rate}: в справочнике «Ставки НДС» ${found.length ? "несколько подходящих" : "нет подходящей"} ` +
          `(вид ${want.kind}, ${want.pct} %). Ничего не записано.`,
      );
    out.set(rate, String(found[0]!["Ref_Key"]));
  }
  return out;
}

/** Склад — структурная единица по названию, коду или Ref_Key; подразделение складом не бывает. */
export async function unfWarehouse(conn: Connection, warehouse: string | undefined): Promise<ODataEntity> {
  if (!warehouse?.trim())
    throw new InputError(
      "Укажите warehouse — склад или магазин (read.catalog.list_warehouses): в Рознице их несколько, и 1С без " +
        "него ставит основной склад, которого не видно в предпросмотре. Ничего не записано.",
    );
  const set = "Catalog_СтруктурныеЕдиницы";
  const found = /^[0-9a-f-]{36}$/i.test(guid(warehouse))
    ? (
        await readByRefs(conn, set, [guid(warehouse)], ["Ref_Key", "Description", "ТипСтруктурнойЕдиницы"])
      ).get(guid(warehouse))
    : await findCatalogObject(conn, set, warehouse.trim(), "Склад", false);
  if (!found) throw new InputError(`Склад «${warehouse}» не найден. Ничего не записано.`);
  if (found["ТипСтруктурнойЕдиницы"] === "Подразделение")
    throw new InputError(
      `«${String(found["Description"])}» — подразделение, а не склад. Ничего не записано.`,
    );
  return found;
}

/** Договор: заданный — владельца и вида документа; не задан — единственный подходящий у контрагента. */
async function unfContract(
  conn: Connection,
  counterparty: string,
  org: string,
  kind: string,
  given: string | undefined,
): Promise<string | CallToolResult> {
  const { value } = await conn.client.getCollection<ODataEntity>(
    `Catalog_ДоговорыКонтрагентов${buildQuery({
      filter: and(
        `Owner eq cast(${odataGuid(counterparty)}, 'Catalog_Контрагенты')`,
        "DeletionMark eq false",
      ),
      select: ["Ref_Key", "Description", "ВидДоговора", "Организация_Key", "Недействителен"],
    })}`,
  );
  if (given) {
    const c = value.find((r) => String(r["Ref_Key"]).toLowerCase() === guid(given));
    if (!c)
      return fail(
        `Договор ${given} не найден у этого контрагента или помечен на удаление. Ничего не записано.`,
      );
    if (c["ВидДоговора"] !== kind)
      return fail(
        `Договор «${String(c["Description"])}» — вида ${String(c["ВидДоговора"])}, а документу нужен ${kind}. ` +
          "Ничего не записано.",
      );
    if (![org, EMPTY_REF].includes(String(c["Организация_Key"] ?? EMPTY_REF).toLowerCase()))
      return fail(`Договор «${String(c["Description"])}» — другой организации. Ничего не записано.`);
    return String(c["Ref_Key"]);
  }
  const fit = value.filter(
    (r) =>
      r["ВидДоговора"] === kind &&
      r["Недействителен"] !== true &&
      [org, EMPTY_REF].includes(String(r["Организация_Key"]).toLowerCase()),
  );
  if (fit.length === 1) return String(fit[0]!["Ref_Key"]);
  if (!fit.length)
    return fail(
      `У контрагента нет договора вида ${kind} с этой организацией: создайте его write.catalog.create_contract ` +
        "(у нового контрагента 1С создаёт один договор — по одной из ролей). Ничего не записано.",
    );
  return fail(
    `У контрагента несколько договоров вида ${kind}: ${fit.map((r) => `«${String(r["Description"])}» (${String(r["Ref_Key"])})`).join(", ")}. ` +
      "Укажите contractRef. Ничего не записано.",
  );
}

/** Характеристика строки или записи регистра: пустая ссылка — без характеристики (остатки по позиции). */
const charOf = (r: ODataEntity): string => {
  const c = String(r["Характеристика_Key"] ?? "").toLowerCase();
  return c && c !== EMPTY_REF ? c : "";
};

/**
 * Характеристика, ГТД и страна строки (живая rtl, 17.12.2026: у характеристики владелец составной — номенклатура,
 * у «Номеров ГТД» нет наименования — код «рег. номер/№ товара»). Поля, которых у строки этого документа нет, — отказ.
 * ГТД — только существующий: создание номера — отдельной записью, не внутри документа.
 */
async function lineExtras(
  conn: Connection,
  set: string,
  lines: readonly UnfGoodsLine[],
  items: Map<string, ODataEntity>,
): Promise<Array<Record<string, string>> | string> {
  if (!lines.some((l) => l.characteristicRef || l.customsDeclaration || l.country))
    return lines.map(() => ({}));
  const rowFields = new Set(
    (await conn.getMetadata()).entities.get(`${set}_Запасы`)?.properties.map((p) => p.name) ?? [],
  );
  const need = (field: string, param: string) =>
    rowFields.has(field)
      ? undefined
      : `${param}: у строки этого документа Розницы нет поля ${field}. Ничего не записано.`;
  const out: Array<Record<string, string>> = [];
  for (const [i, l] of lines.entries()) {
    const row: Record<string, string> = {};
    const item = items.get(guid(l.nomenclatureRef))!;
    if (l.characteristicRef) {
      const why = need("Характеристика_Key", "characteristicRef");
      if (why) return why;
      if (item["ИспользоватьХарактеристики"] !== true)
        return `Строка ${i + 1}: у «${String(item["Description"])}» характеристики не используются (флаг в карточке номенклатуры выключен). Ничего не записано.`;
      const ref = guid(l.characteristicRef);
      await requireEntity(
        conn,
        ["Catalog_ХарактеристикиНоменклатуры"],
        "Справочник «Характеристики номенклатуры»",
      );
      const c = (
        await readByRefs(
          conn,
          "Catalog_ХарактеристикиНоменклатуры",
          [ref],
          ["Ref_Key", "Description", "Owner", "Owner_Type", "DeletionMark"],
        )
      ).get(ref);
      if (!c || c["DeletionMark"] === true)
        return `Строка ${i + 1}: характеристика ${l.characteristicRef} не найдена или помечена на удаление. Ничего не записано.`;
      const owner = String(c["Owner"]).toLowerCase();
      const ownItem =
        owner === guid(l.nomenclatureRef) && c["Owner_Type"] === "StandardODATA.Catalog_Номенклатура";
      const ownCategory =
        c["Owner_Type"] === "StandardODATA.Catalog_КатегорииНоменклатуры" &&
        owner === String(item["КатегорияНоменклатуры_Key"] ?? "").toLowerCase();
      if (!ownItem && !ownCategory)
        return `Строка ${i + 1}: характеристика «${String(c["Description"])}» принадлежит другой номенклатуре. Ничего не записано.`;
      row["Характеристика_Key"] = String(c["Ref_Key"]);
    }
    if (l.customsDeclaration) {
      const why = need("НомерГТД_Key", "customsDeclaration");
      if (why) return why;
      const g = await findCustomsDeclaration(conn, l.customsDeclaration);
      if (typeof g !== "string") return `Строка ${i + 1}: ${g.refusal}. Ничего не записано.`;
      row["НомерГТД_Key"] = g;
    }
    if (l.country) {
      const why = need("СтранаПроисхождения_Key", "country");
      if (why) return why;
      const c = await findCountry(conn, l.country);
      if (typeof c !== "string") return `Строка ${i + 1}: ${c.refusal}. Ничего не записано.`;
      row["СтранаПроисхождения_Key"] = c;
    }
    out.push(row);
  }
  return out;
}

/**
 * Строки «Запасы» накладной, заказа или счёта Розницы: номенклатура есть и не группа, единица — в строку (форма её
 * ставит, OData — нет), ставка НДС — элемент справочника, сумма, НДС и «Всего» — по признаку «сумма включает НДС».
 * Общая для создания и правки строк. Отказ — текстом.
 */
export async function unfGoodsRows(
  conn: Connection,
  spec: Pick<Spec, "set" | "compositeItem">,
  lines: readonly UnfGoodsLine[],
  sumIncludesVat: boolean,
): Promise<Array<Record<string, unknown>> | string> {
  const refs = [...new Set(lines.map((l) => guid(l.nomenclatureRef)))];
  const items = await readByRefs(conn, "Catalog_Номенклатура", refs, [
    "Ref_Key",
    "Description",
    "IsFolder",
    "DeletionMark",
    "ЕдиницаИзмерения_Key",
    "ТипНоменклатуры",
    "ИспользоватьХарактеристики",
    "КатегорияНоменклатуры_Key",
  ]);
  const bad = refs.filter((r) => {
    const i = items.get(r);
    return !i || i["IsFolder"] === true || i["DeletionMark"] === true;
  });
  if (bad.length)
    return `Номенклатура не найдена, помечена на удаление или это группа: ${bad.join(", ")}. Ничего не записано.`;
  const vat = await vatRefs(
    conn,
    lines.map((l) => l.vatRate),
  );
  const extras = await lineExtras(conn, spec.set, lines, items);
  if (typeof extras === "string") return extras;
  return lines.map((l, i) => {
    const item = items.get(guid(l.nomenclatureRef))!;
    const pct = RATE[l.vatRate]!.pct;
    const sum = money(l.quantity * l.price);
    const tax = vatAmount(sum, pct, sumIncludesVat);
    const unit = String(item["ЕдиницаИзмерения_Key"] ?? "");
    return Object.fromEntries(
      Object.entries({
        LineNumber: String(i + 1),
        ...(spec.compositeItem
          ? { Номенклатура: String(item["Ref_Key"]), Номенклатура_Type: "StandardODATA.Catalog_Номенклатура" }
          : { Номенклатура_Key: String(item["Ref_Key"]) }),
        Количество: l.quantity,
        Цена: l.price,
        Сумма: sum,
        СтавкаНДС_Key: vat.get(l.vatRate),
        СуммаНДС: tax,
        Всего: sumIncludesVat ? sum : money(sum + tax),
        ...(unit && unit !== EMPTY_REF
          ? {
              ЕдиницаИзмерения: unit,
              ЕдиницаИзмерения_Type: "StandardODATA.Catalog_КлассификаторЕдиницИзмерения",
            }
          : {}),
        Содержание: l.content,
        ...extras[i],
      }).filter(([, v]) => v !== undefined),
    );
  });
}

export async function createUnfGoods(
  conn: Connection,
  kind: UnfGoodsKind,
  input: UnfGoodsInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const spec = SPEC[kind];
  if (kind !== "purchase" && namesCharacteristic(input.lines)) return fail(NO_CHARACTERISTICS_RETAIL);
  if (input.lines.some((l) => l.seriesRef))
    return fail(
      "Серии в накладных Розницы коннектор пока не записывает: уберите seriesRef. Ничего не записано.",
    );
  const org = (await resolveOrgRef(conn, input.organization)).toLowerCase();
  const counterparty = guid(input.counterpartyRef);
  const cp = (
    await readByRefs(conn, "Catalog_Контрагенты", [counterparty], ["Ref_Key", "DeletionMark", "IsFolder"])
  ).get(counterparty);
  if (!cp || cp["DeletionMark"] === true || cp["IsFolder"] === true)
    return fail(
      `Контрагент ${input.counterpartyRef} не найден, помечен на удаление или это группа. Ничего не записано.`,
    );
  const contract = await unfContract(conn, counterparty, org, spec.contract, input.contractRef);
  if (typeof contract !== "string") return contract;
  if (!spec.warehouseField && input.warehouse)
    return fail(`${spec.label} в Рознице без склада: уберите warehouse. Ничего не записано.`);
  const warehouse = spec.warehouseField ? await unfWarehouse(conn, input.warehouse) : undefined;
  // Возврат: основание — накладная продажи (закупки) того же контрагента; с ним 1С уменьшает долг по ней, без него
  // записывает аванс (живая rtl, 17.12.2026: демо-возврат с основанием — «Долг» −175 по расходной накладной).
  const notes: string[] = [];
  let basis: Record<string, string> = {};
  if (input.basisRef && !spec.basis)
    return fail("basisRef в Рознице — только у возвратов. Ничего не записано.");
  if (spec.basis && input.basisRef) {
    const ref = guid(input.basisRef);
    const b = (
      await readByRefs(conn, spec.basis, [ref], ["Ref_Key", "Number", "Контрагент_Key", "Posted"])
    ).get(ref);
    if (!b)
      return fail(`Основание basisRef ${input.basisRef} не найдено среди ${spec.basis}. Ничего не записано.`);
    if (String(b["Контрагент_Key"]).toLowerCase() !== counterparty)
      return fail(`Основание ${String(b["Number"])} — другого контрагента. Ничего не записано.`);
    if (b["Posted"] !== true)
      return fail(`Основание ${String(b["Number"])} не проведено. Ничего не записано.`);
    basis = {
      ДокументОснование: String(b["Ref_Key"]),
      ДокументОснование_Type: `StandardODATA.${spec.basis}`,
    };
  } else if (spec.basis)
    notes.push(
      "Без basisRef (накладной, по которой возврат) 1С запишет возврат авансом, а не уменьшением долга по ней.",
    );

  const rows = await unfGoodsRows(conn, spec, input.lines, input.sumIncludesVat);
  if (typeof rows === "string") return fail(rows);
  const date = await docDate(conn, input.date);
  const payload = {
    Date: date,
    // Дата отгрузки (поступления) — день документа: форма ставит её сама, через OData она пустая.
    ...(spec.dueField ? { [spec.dueField]: `${date.slice(0, 10)}T00:00:00` } : {}),
    ...(spec.operation ? { ВидОперации: spec.operation } : {}),
    Организация_Key: org,
    Контрагент_Key: counterparty,
    Договор_Key: contract,
    ...(spec.warehouseField && warehouse ? { [spec.warehouseField]: String(warehouse["Ref_Key"]) } : {}),
    СуммаВключаетНДС: input.sumIncludesVat,
    ...basis,
    ...(input.header ?? {}),
    ...(input.comment ? { Комментарий: input.comment } : {}),
    Запасы: rows,
  };
  return createCore(conn, spec.set, payload, confirm, [
    ...notes,
    `${spec.label}${warehouse ? `, склад «${String(warehouse["Description"])}»` : ""}. Хозяйственную операцию, подразделение и валюту 1С ` +
      "заполняет при записи; документ создаётся непроведённым — провести: write.document.post_document.",
  ]);
}

const STOCK_REG = "AccumulationRegister_ЗапасыНаСкладах";
/** Вид операции → направление по складу, регистр расчётов и знак итога расчётов к сумме документа. */
const MOVES: Record<string, { stock: "Receipt" | "Expense"; party: string; sign: 1 | -1 }> = {
  ПоступлениеОтПоставщика: { stock: "Receipt", party: "AccumulationRegister_РасчетыСПоставщиками", sign: 1 },
  ВозвратПоставщику: { stock: "Expense", party: "AccumulationRegister_РасчетыСПоставщиками", sign: -1 },
  ПродажаПокупателю: { stock: "Expense", party: "AccumulationRegister_РасчетыСПокупателями", sign: 1 },
  ВозвратОтПокупателя: { stock: "Receipt", party: "AccumulationRegister_РасчетыСПокупателями", sign: -1 },
};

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
 * Сверка движений накладной Розницы после проведения или его отмены: склад — «Запасы на складах» по складу и
 * номенклатуре строк (услуги склад не двигают), расчёты — долг в «Расчётах с поставщиками» или «…с покупателями»
 * против суммы документа. После отмены — ни одной записи.
 */
export async function verifyUnfGoodsMovements(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  if (!UNF_GOODS_SETS.has(entitySet) || !(await unfRetail(conn))) return undefined;
  if (NO_MOVEMENT_SETS.has(entitySet))
    return {
      movementsNote: "Заказ и счёт движений по складу и расчётам не делают: проверено состояние документа.",
    };
  const id = guid(ref);
  const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(${odataGuid(id)})?$format=json`);
  const move = MOVES[String(doc["ВидОперации"] ?? "")];
  if (!move)
    return {
      movementsNote: `Вид операции «${String(doc["ВидОперации"])}» коннектор не создаёт — движения не сверялись.`,
    };
  const found: Record<string, ODataEntity[]> = {
    [STOCK_REG]: await recordsOf(conn, STOCK_REG, entitySet, id),
    [move.party]: await recordsOf(conn, move.party, entitySet, id),
  };
  const mismatches: string[] = [];
  const qty = (n: unknown) => Math.round(Number(n ?? 0) * 1000);
  if (!post) {
    for (const [r, rows] of Object.entries(found))
      if (rows.length) mismatches.push(`после отмены проведения в ${r} осталось записей: ${rows.length}`);
  } else {
    const lines = (doc["Запасы"] as ODataEntity[] | undefined) ?? [];
    const items = await readByRefs(
      conn,
      "Catalog_Номенклатура",
      lines.map((l) => String(l["Номенклатура_Key"]).toLowerCase()),
      ["Ref_Key", "ТипНоменклатуры"],
    );
    const head = String(doc["СтруктурнаяЕдиница_Key"] ?? "").toLowerCase();
    const want = new Map<string, number>();
    for (const l of lines) {
      const item = String(l["Номенклатура_Key"]).toLowerCase();
      if (items.get(item)?.["ТипНоменклатуры"] !== "Запас") continue;
      const unit = String(l["СтруктурнаяЕдиница_Key"] ?? "").toLowerCase();
      const k = `${unit && unit !== EMPTY_REF ? unit : head} ${item} ${charOf(l)}`;
      want.set(k, (want.get(k) ?? 0) + qty(l["Количество"]));
    }
    const got = new Map<string, number>();
    for (const r of found[STOCK_REG]!) {
      const k = `${String(r["СтруктурнаяЕдиница_Key"]).toLowerCase()} ${String(r["Номенклатура_Key"]).toLowerCase()} ${charOf(r)}`;
      got.set(k, (got.get(k) ?? 0) + (r["RecordType"] === move.stock ? 1 : -1) * qty(r["Количество"]));
    }
    for (const [k, n] of want) {
      if ((got.get(k) ?? 0) !== n)
        mismatches.push(`склад ${k}: в регистре ${(got.get(k) ?? 0) / 1000}, в документе ${n / 1000}`);
      got.delete(k);
    }
    for (const [k, n] of got) if (n) mismatches.push(`склад ${k}: лишнее движение ${n / 1000}`);
    const cents = (n: unknown) => Math.round(Number(n ?? 0) * 100);
    // Итог расчётов со знаком (приход минус расход): у поступления и продажи — плюс сумма документа (долг), у
    // возврата — минус (сторно долга по основанию или аванс без него; живая rtl, 17.12.2026). Тип не важен — итог.
    const net = found[move.party]!.reduce(
      (a, r) => a + (r["RecordType"] === "Receipt" ? 1 : -1) * cents(r["Сумма"]),
      0,
    );
    const amount = move.sign * cents(doc["СуммаДокумента"]);
    if (net !== amount) mismatches.push(`${move.party}: итог ${net / 100}, ожидалось ${amount / 100}`);
  }
  const matched = !mismatches.length;
  return {
    movementsVerified: matched,
    movements: {
      register: Object.keys(found).join(", "),
      found: Object.values(found).reduce((a, r) => a + r.length, 0),
      ...(matched ? {} : { mismatches: mismatches.slice(0, 20) }),
    },
    ...(matched
      ? {}
      : {
          verified: false,
          note: post
            ? "Документ проведён, но движения по складу или расчётам не совпали со строками. Проверьте документ в 1С; отменить проведение — write.document.post_document с post=false."
            : "Проведение отменено, но движения документа остались. Проверьте его в 1С.",
        }),
  };
}

/**
 * Складские документы Розницы и УНФ: оприходование, списание, перемещение (вид «Перемещение»), инвентаризация —
 * без контрагента и договора. Хозяйственную операцию, корреспонденцию (статью прочих доходов и расходов) и вид цен 1С
 * заполняет сама (живая rtl, 17.12.2026: все четыре провелись; инвентаризация движений по складу не делает).
 */
export type UnfStockKind = "surplus" | "writeoff" | "transfer" | "inventory";

export const STOCK_SPEC: Record<UnfStockKind, { set: string; label: string; operation?: string }> = {
  surplus: { set: "Document_ОприходованиеЗапасов", label: "Оприходование запасов" },
  writeoff: { set: "Document_СписаниеЗапасов", label: "Списание запасов" },
  transfer: { set: "Document_ПеремещениеЗапасов", label: "Перемещение запасов", operation: "Перемещение" },
  inventory: { set: "Document_ИнвентаризацияЗапасов", label: "Инвентаризация запасов" },
};
export const UNF_STOCK_SETS = new Set(Object.values(STOCK_SPEC).map((s) => s.set));

export interface UnfStockLine {
  nomenclatureRef: string;
  quantity: number;
  price?: number | undefined;
  /** Инвентаризация: количество по учёту (quantity — фактическое). */
  accountingQuantity?: number | undefined;
}

export interface UnfStockInput {
  organization?: string | undefined;
  warehouse?: string | undefined;
  toWarehouse?: string | undefined;
  date?: string | undefined;
  inventoryRef?: string | undefined;
  comment?: string | undefined;
  lines: UnfStockLine[];
}

/** Строки «Запасы» складского документа Розницы: только запасы; общая для создания и правки строк. */
export async function unfStockRows(
  conn: Connection,
  kind: UnfStockKind,
  lines: readonly UnfStockLine[],
): Promise<Array<Record<string, unknown>> | string> {
  const refs = [...new Set(lines.map((l) => guid(l.nomenclatureRef)))];
  const items = await readByRefs(conn, "Catalog_Номенклатура", refs, [
    "Ref_Key",
    "IsFolder",
    "DeletionMark",
    "ЕдиницаИзмерения_Key",
    "ТипНоменклатуры",
  ]);
  const bad = refs.filter((r) => {
    const i = items.get(r);
    return !i || i["IsFolder"] === true || i["DeletionMark"] === true || i["ТипНоменклатуры"] !== "Запас";
  });
  if (bad.length)
    return `Не запас (услуга, группа), не найдена или помечена на удаление: ${bad.join(", ")} — складской документ двигает только запасы. Ничего не записано.`;
  return lines.map((l, i) => {
    const item = items.get(guid(l.nomenclatureRef))!;
    const unit = String(item["ЕдиницаИзмерения_Key"] ?? "");
    const price = l.price ?? 0;
    return {
      LineNumber: String(i + 1),
      Номенклатура_Key: String(item["Ref_Key"]),
      Количество: l.quantity,
      ...(unit && unit !== EMPTY_REF
        ? {
            ЕдиницаИзмерения: unit,
            ЕдиницаИзмерения_Type: "StandardODATA.Catalog_КлассификаторЕдиницИзмерения",
          }
        : {}),
      ...(kind === "transfer" ? {} : { Цена: price, Сумма: money(l.quantity * price) }),
      ...(kind === "inventory"
        ? { КоличествоУчет: l.accountingQuantity ?? 0, СуммаУчет: money((l.accountingQuantity ?? 0) * price) }
        : {}),
    };
  });
}

export async function createUnfStock(
  conn: Connection,
  kind: UnfStockKind,
  input: UnfStockInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const spec = STOCK_SPEC[kind];
  const org = (await resolveOrgRef(conn, input.organization)).toLowerCase();
  const from = await unfWarehouse(conn, input.warehouse);
  const to = kind === "transfer" ? await unfWarehouse(conn, input.toWarehouse) : undefined;
  if (to && String(to["Ref_Key"]).toLowerCase() === String(from["Ref_Key"]).toLowerCase())
    return fail("Склад-отправитель и склад-получатель совпадают. Ничего не записано.");
  let basis: Record<string, string> = {};
  if (input.inventoryRef) {
    const ref = guid(input.inventoryRef);
    const inv = (
      await readByRefs(
        conn,
        "Document_ИнвентаризацияЗапасов",
        [ref],
        ["Ref_Key", "Number", "СтруктурнаяЕдиница_Key"],
      )
    ).get(ref);
    if (!inv) return fail(`Инвентаризация ${input.inventoryRef} не найдена. Ничего не записано.`);
    if (String(inv["СтруктурнаяЕдиница_Key"]).toLowerCase() !== String(from["Ref_Key"]).toLowerCase())
      return fail(`Инвентаризация ${String(inv["Number"])} — по другому складу. Ничего не записано.`);
    basis = {
      ДокументОснование: String(inv["Ref_Key"]),
      ДокументОснование_Type: "StandardODATA.Document_ИнвентаризацияЗапасов",
    };
  }
  const rows = await unfStockRows(conn, kind, input.lines);
  if (typeof rows === "string") return fail(rows);
  const payload = {
    Date: await docDate(conn, input.date),
    ...(spec.operation ? { ВидОперации: spec.operation } : {}),
    Организация_Key: org,
    СтруктурнаяЕдиница_Key: String(from["Ref_Key"]),
    ...(to ? { СтруктурнаяЕдиницаПолучатель_Key: String(to["Ref_Key"]) } : {}),
    ...basis,
    ...(input.comment ? { Комментарий: input.comment } : {}),
    Запасы: rows,
  };
  return createCore(conn, spec.set, payload, confirm, [
    `${spec.label}, склад «${String(from["Description"])}»${to ? ` → «${String(to["Description"])}»` : ""}. ` +
      "Хозяйственную операцию и статью прочих доходов (расходов) 1С заполняет при записи; документ создаётся " +
      "непроведённым — провести: write.document.post_document.",
  ]);
}

/** Сверка складского документа Розницы: «Запасы на складах» по складу и номенклатуре строк. */
export async function verifyUnfStockMovements(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  if (!UNF_STOCK_SETS.has(entitySet) || !(await unfRetail(conn))) return undefined;
  if (entitySet === STOCK_SPEC.inventory.set)
    return { movementsNote: "Инвентаризация движений по складу не делает: проверено состояние документа." };
  const id = guid(ref);
  const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(${odataGuid(id)})?$format=json`);
  const rows = await recordsOf(conn, STOCK_REG, entitySet, id);
  const mismatches: string[] = [];
  const qty = (n: unknown) => Math.round(Number(n ?? 0) * 1000);
  if (!post) {
    if (rows.length)
      mismatches.push(`после отмены проведения в ${STOCK_REG} осталось записей: ${rows.length}`);
  } else {
    const from = String(doc["СтруктурнаяЕдиница_Key"]).toLowerCase();
    const to = String(doc["СтруктурнаяЕдиницаПолучатель_Key"] ?? "").toLowerCase();
    const sign = entitySet === STOCK_SPEC.surplus.set ? 1 : -1;
    const want = new Map<string, number>();
    const add = (k: string, n: number) => want.set(k, (want.get(k) ?? 0) + n);
    for (const l of (doc["Запасы"] as ODataEntity[] | undefined) ?? []) {
      const item = String(l["Номенклатура_Key"]).toLowerCase();
      add(`${from} ${item} ${charOf(l)}`, sign * qty(l["Количество"]));
      if (entitySet === STOCK_SPEC.transfer.set) add(`${to} ${item} ${charOf(l)}`, qty(l["Количество"]));
    }
    const got = new Map<string, number>();
    for (const r of rows) {
      const k = `${String(r["СтруктурнаяЕдиница_Key"]).toLowerCase()} ${String(r["Номенклатура_Key"]).toLowerCase()} ${charOf(r)}`;
      got.set(k, (got.get(k) ?? 0) + (r["RecordType"] === "Receipt" ? 1 : -1) * qty(r["Количество"]));
    }
    for (const [k, n] of want) {
      if ((got.get(k) ?? 0) !== n)
        mismatches.push(`склад ${k}: в регистре ${(got.get(k) ?? 0) / 1000}, в документе ${n / 1000}`);
      got.delete(k);
    }
    for (const [k, n] of got) if (n) mismatches.push(`склад ${k}: лишнее движение ${n / 1000}`);
  }
  const matched = !mismatches.length;
  return {
    movementsVerified: matched,
    movements: { register: STOCK_REG, found: rows.length, ...(matched ? {} : { mismatches }) },
    ...(matched
      ? {}
      : {
          verified: false,
          note: post
            ? "Документ проведён, но движения по складу не совпали со строками. Проверьте его в 1С; отменить проведение — write.document.post_document с post=false."
            : "Проведение отменено, но движения документа остались. Проверьте его в 1С.",
        }),
  };
}
