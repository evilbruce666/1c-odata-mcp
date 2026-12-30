import type { Connection } from "../context.js";
import { CATALOGS } from "../config/mapping.js";
import { readByRefs } from "./accounting.js";
import { reportGap } from "./gaps.js";
import { refGuid } from "./query.js";

/**
 * Пустой ответ на ссылку, которой в этой базе нет, читается как «продаж не было», хотя Ref_Key просто из другой базы.
 * Поэтому пустой результат — и только он — проверяется: есть ли такой объект. Непустой ответ уже доказал, что ссылка
 * верна, и лишних запросов нет.
 *
 * Не нашёлся — всегда пометка, а не отказ: полного списка справочников, где может лежать ссылка, у коннектора нет
 * (ответственный Розницы — сотрудник), а закрытый в OData справочник не отличить от отсутствующего. Ложный отказ скрыл бы
 * верный пустой ответ (ревью 30.12.2026).
 */
interface RefKind {
  label: string;
  sets: readonly string[];
  /** Инструмент, который отдаёт такие ссылки. */
  from?: string;
}
const COUNTERPARTY: RefKind = {
  label: "Контрагент",
  sets: CATALOGS.counterparties,
  from: "read.counterparty.find_counterparty",
};
export const REF_KINDS = {
  counterparty: COUNTERPARTY,
  /** «Контрагент» банковских и кассовых документов бывает и физлицом, сотрудником, организацией, партнёром. */
  payer: {
    ...COUNTERPARTY,
    sets: [
      ...CATALOGS.counterparties,
      ...CATALOGS.physicalPersons,
      "Catalog_Сотрудники",
      ...CATALOGS.organizations,
      "Catalog_Партнеры",
    ],
  },
  contract: {
    label: "Договор",
    sets: [...CATALOGS.contracts, "Catalog_ДоговорыКредитовИДепозитов"],
    from: "read.counterparty.list_contracts",
  },
  /** Субконто счёта: видов много, перечислены частые. */
  dimension: {
    label: "Объект",
    sets: [
      ...CATALOGS.contracts,
      ...CATALOGS.nomenclature,
      ...CATALOGS.bankAccounts,
      "Catalog_БанковскиеСчетаОрганизаций",
      ...CATALOGS.cashflowItems,
      ...CATALOGS.nomenclatureGroups,
      ...CATALOGS.warehouses,
    ],
  },
  /** Ответственный и менеджер: в Рознице и УНФ это сотрудник. */
  user: {
    label: "Пользователь",
    sets: ["Catalog_Пользователи", "Catalog_Сотрудники"],
    from: "read.catalog.list_users",
  },
} as const satisfies Record<string, RefKind>;

const EMPTY_REF = /^0{8}-/;

/** Вызывать при пустом результате: объект не нашёлся или справочник не прочитан — пометка, сам ответ остаётся. */
export async function noteUnknownRef(
  conn: Connection,
  kind: keyof typeof REF_KINDS,
  ref: string | undefined,
): Promise<void> {
  if (!ref) return;
  const key = refGuid(ref);
  // Пустая ссылка — законный отбор «без договора».
  if (EMPTY_REF.test(key)) return;
  const { label, sets, from }: RefKind = REF_KINDS[kind];
  const available = await conn.available();
  const readable = sets.filter((s) => available.has(s));
  let failure: unknown;
  for (const set of readable) {
    try {
      if ((await readByRefs(conn, set, [key], ["Ref_Key"])).size) return;
    } catch (e) {
      failure ??= e;
    }
  }
  const checked = readable.length > 0 && failure === undefined;
  const state = checked
    ? `${label.toLowerCase()} ${key} не нашёлся в базе ${conn.cfg.name}`
    : `не проверено, есть ли в базе ${conn.cfg.name} ${label.toLowerCase()} ${key}`;
  const why =
    failure instanceof Error ? failure.message : checked ? "не найден" : "справочник не опубликован";
  // Новая ошибка, а не исходная: «не найдено» от справочника reportGap счёл бы ответом и промолчал.
  reportGap(
    `${state} — пустой ответ может значить ссылку из другой базы, а не отсутствие данных` +
      (from ? `; проверьте её через ${from}` : ""),
    new Error(why),
  );
}
