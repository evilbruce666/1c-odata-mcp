import { traits } from "./traits.js";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { readByRefs } from "../odata/accounting.js";
import { readBriefByRefs } from "../odata/catalog-whole.js";
import { tradeAccounting, unfRetail } from "../odata/configuration.js";
import { round2 } from "../odata/money.js";
import { requireEntity } from "../odata/publication.js";
import { buildQuery, odataGuid } from "../odata/query.js";
import { createResultSchema } from "../schemas/output.js";
import { databaseField, guard, organizationField } from "./_shared.js";
import { characteristicField, NO_CHARACTERISTICS_RETAIL, namesCharacteristic } from "./characteristic.js";
import { convertUnits, packFields, packsSavedNote, pricedQuantity } from "./line-units.js";
import {
  day,
  filled,
  findRepeats,
  guid,
  refuse,
  repeatNote,
  TRADE_OPENING,
  UNF_OPENING,
} from "./opening-settlements.js";
import { ownedBy } from "./trade-money.js";
import { rateRefs, vatTaxation } from "./trade-sales.js";
import { stockLineNotes } from "./trade-warehouse.js";
import { unfWarehouse } from "./unf-sales.js";
import {
  confirmField,
  createCore,
  GUID_RE,
  resolveCatalogItem,
  resolveDefaultCurrency,
  resolveOrgRef,
  resolveWarehouse,
} from "./write-core.js";

/**
 * Начальные остатки товаров и денег. Проверено проведением и движениями 29.12.2026: КА 2.6, УТ 11.5, Розница 3.0.
 * Товары: УТ, КА, ERP — «Ввод остатков», операция «собственные товары»; Розница — раздел «Запасы». Деньги: УТ, КА, ERP —
 * «Ввод остатков денежных средств», в старых версиях — «Ввод остатков»; Розница — раздел «Денежные средства».
 * 1С через OData проводит остаток и по кассе чужой организации, поэтому владельца сверяет коннектор.
 */
export const TRADE_OPENING_CASH = "Document_ВводОстатковДенежныхСредств";
const TRADE_OPENING_STOCK_NEW = "Document_ВводОстатковТоваров";
const OWN_GOODS = "ВводОстатковСобственныхТоваров";
const ITEMS = "Catalog_Номенклатура";
const CASHES = "Catalog_Кассы";
const ORG_BANKS = "Catalog_БанковскиеСчетаОрганизаций";
const VAT_KINDS = ["ПродажаОблагаетсяНДС", "ПродажаНеОблагаетсяНДС"] as const;
const POST_NOTE =
  "Документ создаётся непроведённым; провести — write.document.post_document (сверяет движения).";
const LEDGER_NOTE =
  "Бухгалтерских проводок при проведении в КА и ERP нет: их делает отражение документов в регламентированном учёте.";

const NOT_IN_BP =
  "Ввод остатков поддержан в УТ 11, КА 2, ERP 2, Рознице и УНФ. В Бухгалтерии остатки вводит «Помощник ввода остатков»: он заводит к каждой строке документ расчётов, без которого долг остаётся неполным.";

/** Семейство базы или отказ. */
async function family(conn: Connection): Promise<"trade" | "unf"> {
  if (await unfRetail(conn)) return "unf";
  if (await tradeAccounting(conn)) return "trade";
  return refuse(NOT_IN_BP);
}

/** Признаки учёта: пишем те, что есть в схеме этой версии. */
async function flags(conn: Connection, set: string, names: readonly string[]) {
  const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name) ?? []);
  return Object.fromEntries(names.filter((f) => props.has(f)).map((f) => [f, true]));
}
const ACCOUNTING_FLAGS = ["ОтражатьВОперативномУчете", "ОтражатьВБУиНУ", "ОтражатьВУУ"];

// ─── Товары ───

export interface OpeningStockInput {
  organization?: string | undefined;
  warehouse?: string | undefined;
  date: string;
  vatTaxation?: (typeof VAT_KINDS)[number] | undefined;
  lines: Array<{
    nomenclatureRef: string;
    quantity: number;
    amount: number;
    unit?: string | undefined;
    characteristicRef?: string | undefined;
  }>;
  allowRepeat?: boolean | undefined;
  comment?: string | undefined;
}

const stockKey = (item: unknown, characteristic: unknown): string =>
  `${guid(item)}|${filled(characteristic) ? guid(characteristic) : ""}`;

async function checkItems(
  conn: Connection,
  a: OpeningStockInput,
  unf: boolean,
): Promise<Map<string, ODataEntity>> {
  const refs = [...new Set(a.lines.map((l) => guid(l.nomenclatureRef)))];
  const fields = [
    "Ref_Key",
    "Description",
    "IsFolder",
    "DeletionMark",
    "ТипНоменклатуры",
    "ЕдиницаИзмерения_Key",
    ...(unf ? ["ИспользоватьХарактеристики"] : []),
  ];
  const items = new Map(
    [...(await readBriefByRefs(conn, ITEMS, refs, fields))].map(([k, v]) => [k.toLowerCase(), v]),
  );
  const seen = new Set<string>();
  for (const [i, l] of a.lines.entries()) {
    const at = `lines[${i + 1}]`;
    const item =
      items.get(guid(l.nomenclatureRef)) ?? refuse(`${at}: номенклатура ${l.nomenclatureRef} не найдена.`);
    const name = `«${String(item["Description"])}»`;
    if (item["IsFolder"] === true || item["DeletionMark"] === true)
      refuse(`${at}: ${name} — группа или помечена на удаление.`);
    const kind = String(item["ТипНоменклатуры"] ?? "");
    if (unf ? kind !== "Запас" : ["Услуга", "Работа", "Набор"].includes(kind))
      refuse(`${at}: ${name} — «${kind}», складского остатка у неё не бывает.`);
    if (unf && item["ИспользоватьХарактеристики"] === true)
      refuse(`${at}: ${name} ведётся по характеристикам — такой остаток в Рознице введите в 1С.`);
    const key = stockKey(l.nomenclatureRef, l.characteristicRef);
    if (seen.has(key)) refuse(`${at}: ${name} уже есть в другой строке — сложите количество и стоимость.`);
    seen.add(key);
  }
  return items;
}

export async function createOpeningStock(
  conn: Connection,
  a: OpeningStockInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const unf = (await family(conn)) === "unf";
  const set = unf ? UNF_OPENING : TRADE_OPENING;
  await requireEntity(conn, [set], unf ? "Документ «Ввод начальных остатков»" : "Документ «Ввод остатков»");
  if (unf && namesCharacteristic(a.lines))
    refuse(NO_CHARACTERISTICS_RETAIL.replace(" Ничего не записано.", ""));
  if (unf && a.vatTaxation) refuse("vatTaxation — только для Управления торговлей, КА и ERP: уберите его.");
  const org = await resolveOrgRef(conn, a.organization);
  const warehouse = unf
    ? String((await unfWarehouse(conn, a.warehouse))["Ref_Key"])
    : ((await resolveWarehouse(conn, a.warehouse)) ??
      refuse("Укажите склад (warehouse): в базе их несколько."));
  const items = await checkItems(conn, a, unf);
  const table = unf ? "Запасы" : "Товары";
  const available = await conn.available();
  const row = (r: ODataEntity) => stockKey(r["Номенклатура_Key"], r["Характеристика_Key"]);
  const own = `Склад_Key eq ${odataGuid(warehouse)} and ХозяйственнаяОперация eq '${OWN_GOODS}'`;
  const repeats = await findRepeats(
    conn,
    unf
      ? [
          {
            set,
            filter: "РазделУчета eq 'Запасы'",
            table,
            // Склад в Рознице — в строке.
            row: (r) => (guid(r["СтруктурнаяЕдиница_Key"]) === guid(warehouse) ? row(r) : ""),
          },
        ]
      : [TRADE_OPENING, TRADE_OPENING_STOCK_NEW]
          .filter((s) => available.has(s))
          .map((s) => ({ set: s, filter: own, table, row })),
    org,
    new Set(a.lines.map((l) => stockKey(l.nomenclatureRef, l.characteristicRef))),
  );
  const notes = repeatNote("Остаток товара из строк на этом складе", a.allowRepeat, repeats);
  const zero = a.lines.flatMap((l, i) => (l.amount ? [] : [i + 1]));
  if (zero.length)
    notes.push(`Стоимость не задана в строках ${zero.join(", ")}: товар спишется с нулевой себестоимостью.`);
  const head: Record<string, unknown> = {
    Date: `${a.date}T12:00:00`,
    Организация_Key: org,
    ...(a.comment ? { Комментарий: a.comment } : {}),
  };
  if (unf) {
    const payload = {
      ...head,
      РазделУчета: "Запасы",
      Запасы: a.lines.map((l, i) => {
        const unit = items.get(guid(l.nomenclatureRef))!["ЕдиницаИзмерения_Key"];
        return {
          LineNumber: String(i + 1),
          СтруктурнаяЕдиница_Key: warehouse,
          Номенклатура_Key: guid(l.nomenclatureRef),
          ...(filled(unit)
            ? {
                ЕдиницаИзмерения: unit,
                ЕдиницаИзмерения_Type: "StandardODATA.Catalog_КлассификаторЕдиницИзмерения",
              }
            : {}),
          Количество: l.quantity,
          Цена: round2(l.amount / l.quantity),
          Сумма: l.amount,
        };
      }),
    };
    return createCore(conn, set, payload, confirm, [...notes, POST_NOTE], () => undefined);
  }
  const rub = await resolveDefaultCurrency(conn);
  if (!rub) refuse("Рубль в справочнике «Валюты» не найден: валюта документа обязательна.");
  const vat = await vatTaxation(conn, "Document_РеализацияТоваровУслуг", org, a.vatTaxation);
  if (!(VAT_KINDS as readonly string[]).includes(vat.value))
    refuse(
      `Налогообложение НДС «${vat.value}» из последней продажи для остатков не подходит: укажите vatTaxation — ${VAT_KINDS.join(" или ")}.`,
    );
  if (vat.note) notes.push(vat.note);
  const converted = await convertUnits(conn, set, a.lines);
  notes.push(...converted.notes);
  notes.push(
    ...(await stockLineNotes(
      conn,
      "surplus",
      a.lines,
      "серии в остатках коннектор не пишет; если склад их учитывает, введите остаток в 1С.",
    )),
  );
  const rate = (
    await rateRefs(conn, [{ nomenclatureRef: "", quantity: 0, price: 0, vatRate: "БезНДС" }])
  ).get("БезНДС");
  const rows = converted.lines.map((l, i) => ({
    LineNumber: String(i + 1),
    Номенклатура_Key: guid(l.nomenclatureRef),
    ...characteristicField(l.characteristicRef),
    Количество: l.quantity,
    ...packFields(l),
    Цена: round2(l.amount / pricedQuantity(l)),
    Сумма: l.amount,
    СуммаБезНДС: l.amount,
    СуммаСНДС: l.amount,
    // Без «СуммаРегл» 1С проводит остаток, а стоимость регламентированного учёта остаётся нулевой.
    СуммаРегл: l.amount,
    СтавкаНДС_Key: rate,
  }));
  const payload = {
    ...head,
    ХозяйственнаяОперация: OWN_GOODS,
    Склад_Key: warehouse,
    Валюта_Key: rub,
    ...(await flags(conn, set, [...ACCOUNTING_FLAGS, "ОтражатьСебестоимость"])),
    ЦенаВключаетНДС: false,
    НалогообложениеНДС: vat.value,
    ВидДеятельностиНДС: vat.value,
    Товары: rows,
  };
  return createCore(conn, set, payload, confirm, [...notes, POST_NOTE, LEDGER_NOTE], (created) =>
    packsSavedNote(rows, created),
  );
}

// ─── Деньги ───

export interface OpeningCashInput {
  organization?: string | undefined;
  place: "cash" | "bank";
  date: string;
  lines: Array<{ account?: string | undefined; amount: number }>;
  allowRepeat?: boolean | undefined;
  comment?: string | undefined;
}

/** Валюта касс и счетов по ссылке. Не рубль — отказ: курс коннектор не подбирает. Рубль неизвестен — валюта одна на всех. */
async function currencies(
  conn: Connection,
  set: string,
  refs: string[],
  field: string,
  rub: string | undefined,
): Promise<Map<string, string>> {
  const found = await readByRefs(conn, set, refs, ["Ref_Key", "Description", field]);
  const out = new Map<string, string>();
  for (const [ref, r] of found) {
    const own = filled(r[field]) ? guid(r[field]) : rub ? guid(rub) : "";
    const name = `«${String(r["Description"])}»`;
    if (!own) refuse(`У ${name} не указана валюта: заполните её в 1С.`);
    if (rub && own !== guid(rub))
      refuse(`${name} — в валюте: курс коннектор не подбирает, введите остаток в 1С.`);
    out.set(ref.toLowerCase(), own);
  }
  if (new Set(out.values()).size > 1)
    refuse("У касс или счетов из строк разные валюты: курс коннектор не подбирает, введите остаток в 1С.");
  return out;
}

export async function createOpeningCash(
  conn: Connection,
  a: OpeningCashInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const unf = (await family(conn)) === "unf";
  const cash = a.place === "cash";
  const label = cash ? "Касса" : "Банковский счёт";
  const available = await conn.available();
  // В версиях УТ 11 без отдельного документа деньги вводит «Ввод остатков».
  const set = unf ? UNF_OPENING : available.has(TRADE_OPENING_CASH) ? TRADE_OPENING_CASH : TRADE_OPENING;
  await requireEntity(conn, [set], "Документ ввода остатков денежных средств");
  const catalog = cash ? CASHES : unf ? "Catalog_БанковскиеСчета" : ORG_BANKS;
  await requireEntity(conn, [catalog], cash ? "Справочник «Кассы»" : "Справочник банковских счетов");
  const org = await resolveOrgRef(conn, a.organization);
  const rub =
    (await resolveDefaultCurrency(conn)) ?? (unf ? "" : refuse("Рубль в справочнике «Валюты» не найден."));
  const refs: string[] = [];
  for (const [i, l] of a.lines.entries()) {
    const ref = unf
      ? await unfPlace(conn, catalog, org, l.account, label)
      : await ownedBy(conn, catalog, org, l.account, label);
    if (refs.includes(guid(ref)))
      refuse(`lines[${i + 1}]: ${label} уже есть в другой строке — сложите суммы.`);
    refs.push(guid(ref));
  }
  const currency = unf && cash ? "ВалютаПоУмолчанию_Key" : "ВалютаДенежныхСредств_Key";
  const own = await currencies(conn, catalog, refs, currency, rub || undefined);
  const operation = cash ? "ВводОстатковВКассах" : "ВводОстатковНаБанковскихСчетах";
  const table = unf ? "ДенежныеСредства" : cash ? "Кассы" : "БанковскиеСчета";
  const field = unf ? "БанковскийСчетКасса" : cash ? "Касса_Key" : "БанковскийСчет_Key";
  const filter = unf ? "РазделУчета eq 'ДенежныеСредства'" : `ХозяйственнаяОперация eq '${operation}'`;
  const repeats = await findRepeats(
    conn,
    [...new Set(unf ? [set] : [set, TRADE_OPENING])]
      .filter((s) => available.has(s))
      .map((s) => ({ set: s, filter, table, row: (r: ODataEntity) => r[field] })),
    org,
    new Set(refs),
  );
  const notes = repeatNote(`Остаток (${label.toLowerCase()} из строк)`, a.allowRepeat, repeats);
  if (!rub)
    notes.push(
      "Валюта взята из карточки кассы или счёта: справочник «Валюты» не опубликован, и рубль ли это, коннектор не проверил.",
    );
  const head = {
    Date: `${a.date}T12:00:00`,
    Организация_Key: org,
    ...(a.comment ? { Комментарий: a.comment } : {}),
  };
  const payload = unf
    ? {
        ...head,
        РазделУчета: "ДенежныеСредства",
        ДенежныеСредства: a.lines.map((l, i) => ({
          LineNumber: String(i + 1),
          БанковскийСчетКасса: refs[i],
          БанковскийСчетКасса_Type: `StandardODATA.${catalog}`,
          ВалютаДенежныхСредств_Key: own.get(refs[i]!),
          СуммаВал: l.amount,
          Сумма: l.amount,
        })),
      }
    : {
        ...head,
        ХозяйственнаяОперация: operation,
        Валюта_Key: rub,
        ...(await flags(conn, set, ACCOUNTING_FLAGS)),
        [table]: a.lines.map((l, i) => ({
          LineNumber: String(i + 1),
          [field]: refs[i],
          Сумма: l.amount,
          СуммаРегл: l.amount,
          СуммаУпр: l.amount,
        })),
      };
  return createCore(
    conn,
    set,
    payload,
    confirm,
    [...notes, POST_NOTE, ...(unf ? [] : [LEDGER_NOTE])],
    () => undefined,
  );
}

/** Розница и УНФ: касса общая для организаций, у счёта владелец — организация. */
async function unfPlace(
  conn: Connection,
  set: string,
  org: string,
  query: string | undefined,
  label: string,
): Promise<string> {
  if (!query) return refuse(`${label}: укажите account — название или Ref_Key.`);
  const { ref } = GUID_RE.test(query)
    ? { ref: guid(query) }
    : await resolveCatalogItem(conn, [set], label, query);
  const card = (
    await readByRefs(
      conn,
      set,
      [guid(ref)],
      ["Ref_Key", "DeletionMark", ...(set === CASHES ? [] : ["Owner"])],
    )
  ).get(guid(ref));
  if (!card || card["DeletionMark"] === true)
    refuse(`${label} «${query}» не найден или помечен на удаление.`);
  if (set !== CASHES && guid(card!["Owner"]) !== guid(org))
    refuse(`${label} «${query}» — не этой организации.`);
  return guid(ref);
}

// ─── Сверка после проведения ───

interface Check {
  table: string;
  /** Поле строки документа → регистр и его поле. */
  field: string;
  register: string;
  registerField: string;
}
const REG = "AccumulationRegister_";
const CASH_CHECKS: Check[] = [
  { table: "Кассы", field: "Сумма", register: `${REG}ДенежныеСредстваНаличные`, registerField: "Сумма" },
  {
    table: "БанковскиеСчета",
    field: "Сумма",
    register: `${REG}ДенежныеСредстваБезналичные`,
    registerField: "Сумма",
  },
];
const settlement = (table: string, register: string): Check => ({
  table,
  field: "Сумма",
  register: `${REG}${register}`,
  registerField: "Сумма",
});

function checksOf(entitySet: string, operation: string): Check[] {
  if (entitySet === TRADE_OPENING_CASH) return CASH_CHECKS;
  if (entitySet === UNF_OPENING)
    return [
      settlement("РасчетыСПокупателями", "РасчетыСПокупателями"),
      settlement("РасчетыСПоставщиками", "РасчетыСПоставщиками"),
      {
        table: "Запасы",
        field: "Количество",
        register: `${REG}ЗапасыНаСкладах`,
        registerField: "Количество",
      },
      { table: "Запасы", field: "Сумма", register: `${REG}Запасы`, registerField: "Сумма" },
      settlement("ДенежныеСредства", "ДенежныеСредства"),
    ];
  return [
    settlement(
      "РасчетыСПартнерами",
      operation.endsWith("Поставщикам") ? "РасчетыСПоставщиками" : "РасчетыСКлиентами",
    ),
    ...(operation === OWN_GOODS
      ? [
          {
            table: "Товары",
            field: "Количество",
            register: `${REG}ТоварыНаСкладах`,
            registerField: "ВНаличии",
          },
          {
            table: "Товары",
            field: "СуммаБезНДС",
            register: `${REG}СебестоимостьТоваров`,
            registerField: "СтоимостьБезНДС",
          },
        ]
      : []),
    ...CASH_CHECKS,
  ];
}

const milli = (n: unknown): number => Math.round(Number(n ?? 0) * 1000);

/** Движения регистров равны строкам документа. Признака «проведён» мало: см. opening-settlements.ts. */
export async function verifyOpening(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  if (![TRADE_OPENING, TRADE_OPENING_CASH, UNF_OPENING].includes(entitySet)) return undefined;
  if (!((await unfRetail(conn)) || (await tradeAccounting(conn)))) return undefined;
  const id = guid(ref);
  const state = post ? "Проведено" : "Проведение отменено";
  const entities = (await conn.getMetadata()).entities;
  const tables = [
    ...new Set([...checksOf(entitySet, OWN_GOODS), ...checksOf(entitySet, "")].map((c) => c.table)),
  ].filter((t) => entities.get(entitySet)?.properties.some((p) => p.name === t));
  const doc = await conn.client.getEntity<ODataEntity>(
    `${entitySet}(${odataGuid(id)})${buildQuery({ select: [...tables, ...(entitySet === UNF_OPENING ? [] : ["ХозяйственнаяОперация"])] })}`,
  );
  const rowsOf = (t: string) => (doc[t] as ODataEntity[] | undefined) ?? [];
  const checks = checksOf(entitySet, String(doc["ХозяйственнаяОперация"] ?? "")).filter(
    (c) => rowsOf(c.table).length,
  );
  if (!checks.length)
    return {
      movementsNote: `${state}; остатков, движения которых коннектор сверяет, в документе нет — проверьте его в 1С.`,
    };
  const mismatches: string[] = [];
  const unread: string[] = [];
  const registers: string[] = [];
  let found = 0;
  const available = await conn.available();
  for (const c of checks) {
    if (!available.has(c.register)) {
      unread.push(c.register);
      continue;
    }
    try {
      const { value } = await conn.client.getCollection<ODataEntity>(
        `${c.register}_RecordType${buildQuery({
          filter: `Recorder eq cast(${odataGuid(id)}, '${entitySet}')`,
          select: [c.registerField, "Active"],
        })}`,
      );
      const moves = value.filter((r) => r["Active"] !== false);
      registers.push(c.register);
      found += moves.length;
      const want = rowsOf(c.table).reduce((s, r) => s + milli(r[c.field]), 0);
      const got = moves.reduce((s, r) => s + Math.abs(milli(r[c.registerField])), 0);
      if (post && want !== got)
        mismatches.push(`${c.register}: движения ${got / 1000}, в строках ${want / 1000}`);
      if (!post && moves.length)
        mismatches.push(`${c.register}: после отмены осталось записей: ${moves.length}`);
    } catch (e) {
      unread.push(`${c.register} (${e instanceof Error ? e.message : String(e)})`);
    }
  }
  const note = unread.length
    ? `${state}; движения прочитать не удалось: ${unread.join(", ")} — опубликуйте или проверьте в 1С.`
    : undefined;
  if (!registers.length) return { movementsNote: note };
  const matched = !mismatches.length;
  return {
    // Часть регистров закрыта — полной сверки не было.
    ...(matched && note ? {} : { movementsVerified: matched }),
    ...(note ? { movementsNote: note } : {}),
    movements: { register: registers.join(", "), found, ...(matched ? {} : { mismatches }) },
    ...(matched
      ? {}
      : {
          verified: false,
          note: post
            ? "Документ проведён, но движения не совпали со строками — проверьте документ в 1С."
            : "Проведение отменено, но движения остались — проверьте документ в 1С.",
        }),
  };
}

// ─── Инструменты ───

const allowRepeatField = z
  .boolean()
  .optional()
  .describe("true — ввести ещё один остаток там, где он уже введён (суммы сложатся)");
const commentField = z.string().trim().max(500).optional().describe("Комментарий");
const dateField = day("Дата остатка YYYY-MM-DD, обычно последний день перед началом учёта");

export function registerOpeningBalancesTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.warehouse.create_opening_stock",
    {
      title: "Ввести начальные остатки товаров",
      _meta: traits({ write: "create" }),
      description:
        "Начальные остатки собственных товаров и материалов на складе на дату, с себестоимостью, — при старте новой " +
        "базы. УТ, КА 2, ERP 2 — «Ввод остатков», Розница и УНФ — «Ввод начальных остатков». Один склад — один документ. " +
        "Повторный ввод того же товара на тот же склад, услуга, помеченная позиция — отказ. Серии, ГТД, комиссионный и " +
        "чужой товар не поддержаны; Бухгалтерия — отказ. Излишки в работающей базе — create_surplus. Документ " +
        "НЕПРОВЕДЁННЫЙ; провести — post_document (сверка количества и стоимости). dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        warehouse: z.string().optional().describe("Склад — название, код или Ref_Key (если их несколько)"),
        date: dateField,
        vatTaxation: z
          .enum(VAT_KINDS)
          .optional()
          .describe(
            "УТ, КА, ERP: для какой деятельности товар — облагаемой НДС или нет; по умолчанию как в последней продаже организации",
          ),
        lines: z
          .array(
            z.object({
              nomenclatureRef: z
                .string()
                .trim()
                .regex(GUID_RE, "Ref_Key (GUID)")
                .describe("Ref_Key номенклатуры"),
              quantity: z.number().positive().describe("Количество"),
              amount: z
                .number()
                .nonnegative()
                .describe("Себестоимость всего количества, руб., без НДС, принятого к вычету"),
              unit: z
                .string()
                .trim()
                .min(1)
                .optional()
                .describe("УТ, КА, ERP: единица количества — мера из карточки (м, м2, кг, т)"),
              characteristicRef: z
                .string()
                .trim()
                .regex(GUID_RE, "Ref_Key (GUID)")
                .optional()
                .describe("УТ, КА, ERP: Ref_Key характеристики этой номенклатуры"),
            }),
          )
          .min(1)
          .max(200)
          .describe("Остатки"),
        allowRepeat: allowRepeatField,
        comment: commentField,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.warehouse.create_opening_stock", async () =>
        createOpeningStock(ctx.db(a.database), a, a.confirm),
      ),
  );

  server.registerTool(
    "write.money.create_opening_cash",
    {
      title: "Ввести начальные остатки денег",
      _meta: traits({ write: "create" }),
      description:
        "Начальные остатки денег организации на дату — в кассах (place=cash) или на банковских счетах (place=bank), при " +
        "старте новой базы. УТ, КА 2, ERP 2 — «Ввод остатков денежных средств», Розница и УНФ — «Ввод начальных " +
        "остатков». Касса или счёт чужой организации, валютные и повторный ввод — отказ; Бухгалтерия и кассы ККМ не " +
        "поддержаны. Обычные поступления — create_cash_receipt и create_payment. Документ НЕПРОВЕДЁННЫЙ; провести — " +
        "post_document (сверка движений). dry-run/confirm.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        place: z.enum(["cash", "bank"]).describe("cash — кассы, bank — банковские счета организации"),
        date: dateField,
        lines: z
          .array(
            z.object({
              account: z
                .string()
                .trim()
                .min(1)
                .optional()
                .describe(
                  "Касса или счёт — название или Ref_Key; в УТ, КА, ERP можно не указывать, если он один",
                ),
              amount: z.number().positive().describe("Остаток, руб."),
            }),
          )
          .min(1)
          .max(50)
          .describe("Остатки"),
        allowRepeat: allowRepeatField,
        comment: commentField,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.money.create_opening_cash", async () =>
        createOpeningCash(ctx.db(a.database), a, a.confirm),
      ),
  );
}
