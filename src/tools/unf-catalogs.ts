import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import { fail } from "./_shared.js";
import { createCore } from "./write.js";
import type { LegalType, Relation } from "./trade-counterparty.js";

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
