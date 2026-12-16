import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { fetchAll } from "./pagination.js";
import { and, cmp, odataGuid } from "./query.js";

/**
 * Подотчётные виды денежных документов Бухгалтерии. Получатель или плательщик в них — физическое лицо, а не
 * контрагент: так заполнены документы рабочей БП 3.0 (ooo, 16.12.2026: РКО «Выдача подотчётному лицу» и 7 списаний
 * «Перечисление подотчётному лицу» — Контрагент_Type = Catalog_ФизическиеЛица, без договора и расшифровки по
 * договору; проводка Дт 71.01 на физическое лицо). Раньше коннектор писал сюда ссылку с типом «Контрагенты».
 */
export const ACCOUNTABLE_KINDS: ReadonlySet<string> = new Set([
  "ВыдачаПодотчетномуЛицу",
  "ВозвратОтПодотчетногоЛица",
  "ПеречислениеПодотчетномуЛицу",
]);

export const PERSONS = "Catalog_ФизическиеЛица";
const PERSON_TYPE = `StandardODATA.${PERSONS}`;
const BANK_ACCOUNTS = "Catalog_БанковскиеСчета";
const GUID = /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/;

/** Поиск элемента справочника по названию, коду или ссылке (write.ts: resolveCatalogItem). */
export type CatalogResolver = (
  sets: readonly string[],
  label: string,
  query: string,
) => Promise<{ ref: string; name?: string | undefined }>;

export interface AccountableArgs {
  operationKind: string;
  person?: string | undefined;
  counterpartyRef?: string | undefined;
  contractRef?: string | undefined;
  corrAccount?: string | undefined;
  otherItemRef?: string | undefined;
}

/** Подотчётные виды по документам: вид другого документа 1С отклонит, лучше отказать до записи. */
export const ACCOUNTABLE_BY_DOC = {
  cashOut: ["ВыдачаПодотчетномуЛицу"],
  cashIn: ["ВозвратОтПодотчетногоЛица"],
  bankOut: ["ПеречислениеПодотчетномуЛицу"],
  bankIn: ["ВозвратОтПодотчетногоЛица"],
  paymentOrder: ["ПеречислениеПодотчетномуЛицу"],
} as const;
export type AccountableDoc = keyof typeof ACCOUNTABLE_BY_DOC;

/**
 * Поля шапки «Контрагент» для подотчётного вида: физическое лицо по person. undefined — вид не подотчётный (и person не
 * задан). Отказ до записи: подотчётный вид без person; counterpartyRef или contractRef у подотчётного вида (расчёты
 * идут на 71.01 по физическому лицу, договора нет); person у неподотчётного вида.
 */
export async function accountableFields(
  a: AccountableArgs,
  resolve: CatalogResolver,
  doc: AccountableDoc,
): Promise<
  { fields: Record<string, unknown>; personRef: string; personName?: string | undefined } | undefined
> {
  const accountable = ACCOUNTABLE_KINDS.has(a.operationKind);
  if (!accountable) {
    if (a.person)
      throw new InputError(
        `person в Бухгалтерии — только для подотчётных операций (${[...ACCOUNTABLE_KINDS].join(", ")}). Ничего не записано.`,
      );
    return undefined;
  }
  const own: readonly string[] = ACCOUNTABLE_BY_DOC[doc];
  if (!own.includes(a.operationKind))
    throw new InputError(
      `«${a.operationKind}» — вид операции другого документа; у этого — ${own.join(", ")}. Ничего не записано.`,
    );
  if (a.corrAccount || a.otherItemRef)
    throw new InputError(
      `«${a.operationKind}»: corrAccount и otherItemRef не применяются — счёт 71.01 и физическое лицо 1С ставит по виду операции. Ничего не записано.`,
    );
  if (!a.person?.trim())
    throw new InputError(
      `«${a.operationKind}»: укажите person — подотчётное физическое лицо (ФИО или Ref_Key из справочника «Физические лица»). Ничего не записано.`,
    );
  if (a.counterpartyRef || a.contractRef)
    throw new InputError(
      `«${a.operationKind}»: получатель — физическое лицо (person), а не контрагент; counterpartyRef и contractRef уберите — расчёты идут на 71.01 без договора. Ничего не записано.`,
    );
  const p = await resolve([PERSONS], "Физическое лицо", a.person);
  return {
    fields: { Контрагент: p.ref, Контрагент_Type: PERSON_TYPE },
    personRef: p.ref,
    personName: p.name,
  };
}

/**
 * Банковский счёт физического лица (СчетКонтрагента_Key): явный Ref_Key, номер счёта (целиком или последние цифры) или
 * единственный непомеченный счёт лица. Несколько без уточнения или ни одного — undefined с причиной.
 */
export async function personBankAccount(
  conn: Connection,
  personRef: string,
  query: string | undefined,
): Promise<{ ref?: string; reason?: string }> {
  const q = query?.trim();
  if (q && GUID.test(q)) return { ref: q.replace(/[{}]/g, "") };
  if (!(await conn.available()).has(BANK_ACCOUNTS))
    return { reason: "справочник банковских счетов не опубликован в OData" };
  const { rows } = await fetchAll<ODataEntity>(
    conn.client,
    BANK_ACCOUNTS,
    {
      filter: and(
        cmp("Owner", "eq", `cast(${odataGuid(personRef)}, '${PERSONS}')`),
        cmp("DeletionMark", "eq", "false"),
      ),
      select: ["Ref_Key", "НомерСчета"],
    },
    20,
    20,
  );
  const digits = (s: unknown) => String(s ?? "").replace(/\D/g, "");
  const matched = q ? rows.filter((r) => digits(r["НомерСчета"]).endsWith(digits(q))) : rows;
  const tail = (r: ODataEntity) => `••${digits(r["НомерСчета"]).slice(-4)}`;
  if (matched.length === 1) return { ref: String(matched[0]!["Ref_Key"]) };
  if (matched.length === 0)
    return {
      reason: q
        ? `у физического лица нет счёта, оканчивающегося на ${digits(q)}`
        : "у физического лица нет банковского счёта в справочнике «Банковские счета»",
    };
  return {
    reason: `у физического лица несколько счетов (${matched.map(tail).join(", ")}) — укажите personBankAccount`,
  };
}
