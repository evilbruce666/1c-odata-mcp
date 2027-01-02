import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { ODataError } from "../odata/errors.js";
import { buildQuery, odataGuid } from "../odata/query.js";
import { InputError } from "../errors.js";
import { EMPTY_REF } from "../odata/pricing.js";
import { fail } from "./_shared.js";
import { createCore, docDate, resolveCatalogItem, resolveOrgRef } from "./write-core.js";
import type { LegalType, Relation } from "./trade-counterparty.js";
import { resolveUnit } from "./trade-nomenclature.js";

/**
 * Справочники 1С:Розница 3.0 и УНФ. Контрагент — сам себе партнёр: роли покупателя, поставщика и прочих отношений —
 * флаги карточки, партнёров и соглашений нет. При записи контрагента 1С сама (модуль объекта, не форма) заполняет
 * умолчания — валюту, счета учёта, «вести расчёты по договорам, документам, заказам» — и создаёт договор по роли
 * (живая rtl, 17.12.2026: POST с наименованием, видом и «Покупатель» дал договор «(руб.)» вида «СПокупателем»).
 */

/** Вид контрагента в Рознице — перечисление «Виды контрагентов» (ИП — отдельное значение, не физлицо). */
const KIND: Record<LegalType, string> = {
  ЮридическоеЛицо: "ЮридическоеЛицо",
  ИндивидуальныйПредприниматель: "ИндивидуальныйПредприниматель",
  ФизическоеЛицо: "ФизическоеЛицо",
};

/** Роль → флаг карточки контрагента. */
const ROLE: Record<Relation, string> = {
  client: "Покупатель",
  supplier: "Поставщик",
  other: "ПрочиеОтношения",
};

export interface UnfCounterpartyInput {
  name: string;
  inn?: string | undefined;
  kpp?: string | undefined;
  fullName?: string | undefined;
  legalType?: LegalType | undefined;
  relations?: Relation[] | undefined;
}

export async function createUnfCounterparty(
  conn: Connection,
  set: string,
  input: UnfCounterpartyInput,
  extraFields: Record<string, unknown>,
  confirm: boolean,
  notes: string[],
): Promise<CallToolResult> {
  // Роль решает вид договора, который 1С создаст сама; выбрать её за пользователя нельзя (как отношения партнёра в УТ).
  if (!input.relations?.length)
    return fail(
      "В Рознице и УНФ у контрагента роли: укажите relations — client (покупатель), supplier (поставщик), other " +
        "(прочие отношения); уточните у пользователя. По роли 1С сама создаст договор. Ничего не создано.",
    );
  const inn = input.inn?.trim();
  const legalType = input.legalType ?? (inn && /^\d{10}$/.test(inn) ? "ЮридическоеЛицо" : undefined);
  if (!legalType)
    return fail(
      "Укажите legalType: ЮридическоеЛицо, ИндивидуальныйПредприниматель или ФизическоеЛицо. По ИНН из 10 цифр это " +
        "юрлицо, а ИНН из 12 цифр бывает и у ИП, и у частного лица. Ничего не создано.",
    );
  const payload = Object.fromEntries(
    Object.entries({
      Description: input.name,
      НаименованиеПолное: input.fullName ?? input.name,
      ИНН: inn,
      КПП: input.kpp?.trim(),
      ВидКонтрагента: KIND[legalType],
      ...Object.fromEntries([...new Set(input.relations)].map((r) => [ROLE[r], true])),
      ...extraFields,
    }).filter(([, v]) => v !== undefined && v !== ""),
  );
  notes.push(
    "Договор 1С создаёт сама при записи контрагента — один, по одной из ролей (живая rtl: при ролях покупателя и " +
      "поставщика — только «с покупателем»); посмотреть — read.counterparty.list_contracts, недостающий — " +
      "write.catalog.create_contract.",
  );
  return createCore(conn, set, payload, confirm, notes);
}

/** В Рознице и УНФ партнёров нет: отказ с заменой. */
export const UNF_NO_PARTNER =
  "В Рознице и УНФ партнёров нет: контрагент сам несёт роли покупателя и поставщика. Создайте его " +
  "write.counterparty.create_counterparty с relations. Ничего не создано.";

/** В Рознице и УНФ соглашений нет: условия продаж — в договоре. */
export const UNF_NO_AGREEMENT =
  "В Рознице и УНФ соглашений нет: вид цен, валюта и сроки оплаты — в договоре контрагента " +
  "(write.catalog.create_contract). Ничего не создано.";

/** Контрагент для подчинённого объекта: есть и не помечен на удаление; иначе — undefined. */
async function liveCounterparty(conn: Connection, ref: string): Promise<ODataEntity | undefined> {
  try {
    const c = await conn.client.getEntity<ODataEntity>(
      `Catalog_Контрагенты(guid'${ref}')${buildQuery({ select: ["Ref_Key", "Description", "DeletionMark", "IsFolder"] })}`,
    );
    return c["DeletionMark"] === true || c["IsFolder"] === true ? undefined : c;
  } catch (e) {
    if (e instanceof ODataError && e.kind === "not_found") return undefined;
    throw e;
  }
}

export interface UnfContractInput {
  organization?: string | undefined;
  counterpartyRef: string;
  kind: string;
  number?: string | undefined;
  date?: string | undefined;
  name?: string | undefined;
  currency?: string | undefined;
  priceType?: string | undefined;
  ignored: string[];
}

/**
 * Договор Розницы и УНФ: владелец составной (Owner + Owner_Type), номер и дата — НомерДоговора и ДатаДоговора, вид —
 * то же перечисление, что в Бухгалтерии. Валюту (справочник «Валюты» в Рознице обычно не опубликован) и вид цен по
 * умолчанию 1С ставит сама (живая rtl, 17.12.2026).
 */
export async function createUnfContract(
  conn: Connection,
  set: string,
  input: UnfContractInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const ref = input.counterpartyRef.replace(/[{}']/g, "");
  if (!(await liveCounterparty(conn, ref)))
    return fail(`Контрагент ${ref} не найден, помечен на удаление или это группа. Ничего не создано.`);
  const org = await resolveOrgRef(conn, input.organization);
  const cur = input.currency
    ? await resolveCatalogItem(conn, ["Catalog_Валюты"], "Справочник «Валюты»", input.currency)
    : undefined;
  const pt = input.priceType
    ? await resolveCatalogItem(conn, ["Catalog_ВидыЦен"], "Справочник «Виды цен»", input.priceType)
    : undefined;
  const num = input.number ?? "б/н";
  const payload = Object.fromEntries(
    Object.entries({
      Description: input.name ?? `Договор ${num}`,
      НомерДоговора: num,
      ДатаДоговора: await docDate(conn, input.date),
      Owner: ref,
      Owner_Type: "StandardODATA.Catalog_Контрагенты",
      ВидДоговора: input.kind,
      Организация_Key: org,
      ВалютаРасчетов_Key: cur?.ref,
      ВидЦен_Key: pt?.ref,
    }).filter(([, v]) => v !== undefined),
  );
  const notes = input.ignored.length
    ? [`Не записано — в договоре Розницы и УНФ таких полей нет: ${input.ignored.join(", ")}.`]
    : [];
  if (!cur) notes.push("Валюта не указана — 1С ставит валюту учёта.");
  return createCore(conn, set, payload, confirm, notes);
}

/**
 * Валюта счёта в Рознице и УНФ без явной валюты — валюта расчётов по умолчанию из карточки контрагента (её 1С
 * заполняет сама при записи контрагента). Справочник «Валюты» там обычно не опубликован.
 */
export async function unfOwnerCurrency(
  conn: Connection,
  counterparties: string,
  ownerRef: string,
): Promise<{ ref: string }> {
  const ref = ownerRef.replace(/[{}']/g, "");
  let owner: ODataEntity;
  try {
    owner = await conn.client.getEntity<ODataEntity>(
      `${counterparties}(guid'${ref}')${buildQuery({ select: ["Ref_Key", "ВалютаРасчетовПоУмолчанию_Key"] })}`,
    );
  } catch (e) {
    if (e instanceof ODataError && e.kind === "not_found")
      throw new InputError(`Контрагент ${ref} не найден. Ничего не создано.`);
    throw e;
  }
  const cur = String(owner["ВалютаРасчетовПоУмолчанию_Key"] ?? "");
  if (!cur || cur === EMPTY_REF)
    throw new InputError(
      "У контрагента не заполнена валюта расчётов по умолчанию: укажите currency (нужен опубликованный справочник " +
        "«Валюты») или заполните валюту в карточке контрагента. Ничего не создано.",
    );
  return { ref: cur };
}

/** Ставка НДС номенклатуры Розницы — перечисление «Виды ставок НДС»: ходовые названия и сами значения. */
export const VAT_KIND: ReadonlyMap<string, string> = new Map([
  ["общая", "Общая"],
  ["20%", "Общая"],
  ["22%", "Общая"],
  ["пониженная", "Пониженная"],
  ["10%", "Пониженная"],
  ["нулевая", "Нулевая"],
  ["0%", "Нулевая"],
  ["безндс", "БезНДС"],
  ["без ндс", "БезНДС"],
]);

export interface UnfNomenclatureInput {
  name: string;
  fullName?: string | undefined;
  article?: string | undefined;
  parentRef?: string | undefined;
  isService: boolean;
  kind?: string | undefined;
  unit?: string | undefined;
  vatRate?: string | undefined;
  accountsFromRef?: string | undefined;
}

/** Счета учёта номенклатуры Розницы: у товара — запасов и затрат, у услуги — затрат. */
const ACCOUNT_FIELDS = (service: boolean) =>
  service ? ["СчетУчетаЗатрат_Key"] : ["СчетУчетаЗапасов_Key", "СчетУчетаЗатрат_Key"];

/**
 * Счета учёта новой номенклатуры Розницы. План счетов управленческого учёта в OData не публикуется, форма ставит счета
 * сама, а при записи через OData они пустые — и документ не проводится («Не заполнен счет дебета», живая rtl,
 * 17.12.2026). Решение владельца: образец (accountsFromRef) — его счета; иначе папка, если у всех позиций того же типа в
 * ней одни и те же счета; иначе отказ. Угадывания при расхождении нет.
 */
async function unfItemAccounts(
  conn: Connection,
  set: string,
  service: boolean,
  parentRef: string | undefined,
  accountsFromRef: string | undefined,
): Promise<{ fields: Record<string, string>; note: string } | string> {
  const fields = ACCOUNT_FIELDS(service);
  const filled = (r: ODataEntity) => fields.every((f) => r[f] && String(r[f]) !== EMPTY_REF);
  const pick = (r: ODataEntity) => Object.fromEntries(fields.map((f) => [f, String(r[f])]));
  const ask =
    "Укажите accountsFromRef — Ref_Key товара или услуги, с которой взять счета учёта (план счетов Розницы в OData не " +
    "публикуется, а без счетов документ не проведётся). Ничего не создано.";
  if (accountsFromRef) {
    const ref = accountsFromRef.replace(/[{}']/g, "");
    let row: ODataEntity;
    try {
      row = await conn.client.getEntity<ODataEntity>(
        `${set}(guid'${ref}')${buildQuery({ select: ["Ref_Key", "Description", "IsFolder", ...fields] })}`,
      );
    } catch (e) {
      if (e instanceof ODataError && e.kind === "not_found")
        return `Образец accountsFromRef ${ref} не найден. Ничего не создано.`;
      throw e;
    }
    if (row["IsFolder"] === true || !filled(row))
      return `У образца «${String(row["Description"])}» нет счетов учёта ${service ? "услуги" : "товара"} (или это папка). ${ask}`;
    return { fields: pick(row), note: `Счета учёта — как у «${String(row["Description"])}».` };
  }
  if (!parentRef) return `Папка не указана. ${ask}`;
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${set}${buildQuery({
      filter: `Parent_Key eq ${odataGuid(parentRef)} and IsFolder eq false and DeletionMark eq false and ТипНоменклатуры eq '${service ? "Услуга" : "Запас"}'`,
      select: ["Ref_Key", ...fields],
      top: 500,
    })}`,
  );
  const pairs = new Map(value.filter(filled).map((r) => [fields.map((f) => String(r[f])).join("|"), r]));
  if (pairs.size === 1)
    return {
      fields: pick([...pairs.values()][0]!),
      note: "Счета учёта — как у позиций этой папки (у всех одинаковые).",
    };
  return pairs.size
    ? `В папке у позиций разные счета учёта (вариантов: ${pairs.size}). ${ask}`
    : `В папке нет ${service ? "услуг" : "товаров"} со счетами учёта. ${ask}`;
}

/**
 * Номенклатура Розницы и УНФ: тип — перечисление (Запас или Услуга), признак предмета расчёта для чека — Товар или
 * Услуга, ставка — вид ставки НДС. Единицу («шт»), категорию, счета доходов и НДС 1С заполняет сама (живая rtl,
 * 17.12.2026); kind — категория номенклатуры по названию.
 */
export async function createUnfNomenclature(
  conn: Connection,
  set: string,
  input: UnfNomenclatureInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const notes: string[] = [];
  const vat = VAT_KIND.get((input.vatRate ?? "Общая").trim().toLowerCase());
  if (!vat)
    return fail(
      `Ставка НДС «${input.vatRate}» в Рознице не распознана: укажите «Общая» (20 или 22 %), «Пониженная» (10 %), ` +
        "«Нулевая» или «Без НДС». Ничего не создано.",
    );
  let unitRef: string | undefined;
  if (input.unit) {
    const unit = await resolveUnit(conn, set, input.unit, notes, "Catalog_КлассификаторЕдиницИзмерения");
    if (typeof unit === "string") return fail(unit);
    unitRef = String(unit["Ref_Key"]);
  }
  const accounts = await unfItemAccounts(conn, set, input.isService, input.parentRef, input.accountsFromRef);
  if (typeof accounts === "string") return fail(accounts);
  notes.push(accounts.note);
  const category = input.kind
    ? await resolveCatalogItem(
        conn,
        ["Catalog_КатегорииНоменклатуры"],
        "Справочник «Категории номенклатуры»",
        input.kind,
      )
    : undefined;
  const payload = Object.fromEntries(
    Object.entries({
      Description: input.name,
      НаименованиеПолное: input.fullName ?? input.name,
      Артикул: input.article,
      Parent_Key: input.parentRef,
      ТипНоменклатуры: input.isService ? "Услуга" : "Запас",
      ПризнакПредметаРасчета: input.isService ? "Услуга" : "Товар",
      ВидСтавкиНДС: vat,
      ЕдиницаИзмерения_Key: unitRef,
      КатегорияНоменклатуры_Key: category?.ref,
      ...accounts.fields,
    }).filter(([, v]) => v !== undefined && v !== ""),
  );
  if (!input.unit) notes.push("Единица не указана — 1С ставит «шт».");
  if (!input.vatRate) notes.push("Ставка НДС не указана — «Общая».");
  return createCore(conn, set, payload, confirm, notes);
}
