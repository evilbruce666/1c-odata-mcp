import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { ODataError } from "../odata/errors.js";
import { buildQuery } from "../odata/query.js";
import { InputError } from "../errors.js";
import { EMPTY_REF } from "../odata/pricing.js";
import { fail } from "./_shared.js";
import { createCore, docDate, resolveCatalogItem, resolveOrgRef } from "./write.js";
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
    "Договор по роли 1С создаёт сама при записи контрагента; посмотреть его — read.counterparty.list_contracts.",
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
const VAT_KIND: Record<string, string> = {
  общая: "Общая",
  "20%": "Общая",
  "22%": "Общая",
  пониженная: "Пониженная",
  "10%": "Пониженная",
  нулевая: "Нулевая",
  "0%": "Нулевая",
  безндс: "БезНДС",
  "без ндс": "БезНДС",
};

export interface UnfNomenclatureInput {
  name: string;
  fullName?: string | undefined;
  article?: string | undefined;
  parentRef?: string | undefined;
  isService: boolean;
  kind?: string | undefined;
  unit?: string | undefined;
  vatRate?: string | undefined;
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
  const vat = VAT_KIND[(input.vatRate ?? "Общая").trim().toLowerCase()] ?? undefined;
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
    }).filter(([, v]) => v !== undefined && v !== ""),
  );
  if (!input.unit) notes.push("Единица не указана — 1С ставит «шт».");
  if (!input.vatRate) notes.push("Ставка НДС не указана — «Общая».");
  return createCore(conn, set, payload, confirm, notes);
}
