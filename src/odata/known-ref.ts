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
  warehouse: {
    label: "Склад",
    sets: [...CATALOGS.warehouses, "Catalog_СтруктурныеЕдиницы"],
    from: "read.catalog.list_warehouses",
  },
  partner: { label: "Партнёр", sets: ["Catalog_Партнеры", ...CATALOGS.counterparties] },
  department: {
    label: "Объект-подразделение",
    sets: [
      "Catalog_СтруктураПредприятия",
      "Catalog_ПодразделенияОрганизаций",
      "Catalog_СтруктурныеЕдиницы",
      ...CATALOGS.warehouses,
    ],
  },
  item: { label: "Товар", sets: CATALOGS.nomenclature, from: "read.catalog.list_items" },
  /** Ответственный и менеджер: в Рознице и УНФ это сотрудник. */
  user: {
    label: "Пользователь",
    sets: ["Catalog_Пользователи", "Catalog_Сотрудники"],
    from: "read.catalog.list_users",
  },
} as const satisfies Record<string, RefKind>;

const EMPTY_REF = /^0{8}-/;

/** Вызывать при пустом результате: объект не нашёлся или справочник не прочитан — пометка, сам ответ остаётся. */
export const noteUnknownRef = (
  conn: Connection,
  kind: keyof typeof REF_KINDS,
  ref: string | undefined,
): Promise<void> => noteUnknownRefs(conn, kind, ref ? [ref] : []);

export async function noteUnknownRefs(
  conn: Connection,
  kind: keyof typeof REF_KINDS,
  refs: readonly string[],
): Promise<void> {
  // Пустая ссылка — законный отбор «без договора»; названия инструмент уже превратил бы в ссылку или отказал.
  let left = [...new Set(refs.map((r) => refGuid(r).toLowerCase()))].filter((r) => !EMPTY_REF.test(r));
  if (!left.length) return;
  const { label, sets, from }: RefKind = REF_KINDS[kind];
  const available = await conn.available();
  const readable = sets.filter((s) => available.has(s));
  let failure: unknown;
  for (const set of readable) {
    if (!left.length) return;
    try {
      const found = new Set(
        [...(await readByRefs(conn, set, left, ["Ref_Key"])).keys()].map((k) => k.toLowerCase()),
      );
      left = left.filter((r) => !found.has(r));
    } catch (e) {
      failure ??= e;
    }
  }
  if (!left.length) return;
  const checked = readable.length > 0 && failure === undefined;
  const keys = `${left.slice(0, 3).join(", ")}${left.length > 3 ? ` и ещё ${left.length - 3}` : ""}`;
  const state = checked
    ? `${label.toLowerCase()} ${keys} не нашёлся в базе ${conn.cfg.name}${conn.cfg.allowedOnly ? " или закрыт пользователю 1С" : ""}`
    : `не проверено, есть ли в базе ${conn.cfg.name} ${label.toLowerCase()} ${keys}`;
  const why =
    failure instanceof Error ? failure.message : checked ? "не найден" : "справочник не опубликован";
  // Новая ошибка, а не исходная: «не найдено» от справочника reportGap счёл бы ответом и промолчал.
  reportGap(
    `${state} — пустой ответ может значить ссылку из другой базы, а не отсутствие данных` +
      (from ? `; проверьте её через ${from}` : ""),
    new Error(why),
  );
}

/** Отборы отчётов, в которых бывают ссылки. Договор и контрагента большинство инструментов проверяют сами. */
const FILTERS: Readonly<Record<string, keyof typeof REF_KINDS>> = {
  warehouses: "warehouse",
  partners: "partner",
  partner: "partner",
  managers: "user",
  departments: "department",
  items: "item",
  contractRef: "contract",
};
const GUID = /^\{?[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}\}?$/i;

/**
 * Отчёт пуст, а в отборе была ссылка: есть ли такой объект. Одно место на все инструменты чтения — иначе «продаж не
 * было» и «такого склада нет» в новом отчёте снова не различались бы.
 */
export async function noteEmptyAnswer(
  connOf: () => Connection,
  args: Readonly<Record<string, unknown>>,
  answer: Readonly<Record<string, unknown>> | undefined,
): Promise<void> {
  // notFound и missing — инструмент назвал ненайденное сам.
  if (answer?.["count"] !== 0 || answer["notFound"] || answer["missing"]) return;
  for (const [name, kind] of Object.entries(FILTERS)) {
    const refs = [args[name]].flat().filter((v): v is string => typeof v === "string" && GUID.test(v.trim()));
    if (refs.length) await noteUnknownRefs(connOf(), kind, refs);
  }
}
