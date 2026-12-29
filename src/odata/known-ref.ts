import type { Connection } from "../context.js";
import { InputError } from "../errors.js";
import { CATALOGS } from "../config/mapping.js";
import { readByRefs } from "./accounting.js";
import { reportGap } from "./gaps.js";
import { refGuid } from "./query.js";

/**
 * Пустой ответ на ссылку, которой в этой базе нет, читается как «продаж не было», хотя Ref_Key просто из другой базы.
 * Поэтому пустой результат — и только он — проверяется: есть ли такой объект. Непустой ответ уже доказал, что ссылка
 * верна, и лишних запросов нет.
 */
interface RefKind {
  label: string;
  sets: readonly string[];
  from: string;
  /** Объект бывает и в других справочниках: не нашёлся — пометка, а не отказ. */
  open?: true;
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
    from: "",
    open: true,
  },
  user: { label: "Пользователь", sets: ["Catalog_Пользователи"], from: "read.catalog.list_users" },
} as const satisfies Record<string, RefKind>;

const EMPTY_REF = /^0{8}-/;

/**
 * Вызывать при пустом результате. Объекта нет — отказ; проверить нельзя (справочник закрыт, нет прав, нет связи) —
 * пометка о неполноте, сам ответ остаётся.
 */
export async function requireKnownRef(
  conn: Connection,
  kind: keyof typeof REF_KINDS,
  ref: string | undefined,
): Promise<void> {
  if (!ref) return;
  const key = refGuid(ref);
  // Пустая ссылка — законный отбор «без договора».
  if (EMPTY_REF.test(key)) return;
  const { label, sets, from, open }: RefKind = REF_KINDS[kind];
  const unverified = (why: unknown) =>
    reportGap(
      `не проверено, есть ли в этой базе ${label.toLowerCase()} ${key} — пустой ответ может значить чужую ссылку`,
      why,
    );
  const available = await conn.available();
  const readable = sets.filter((s) => available.has(s));
  if (!readable.length) return unverified(new Error("справочник не опубликован в OData"));
  let failure: unknown;
  for (const set of readable) {
    try {
      if ((await readByRefs(conn, set, [key], ["Ref_Key"])).size) return;
    } catch (e) {
      failure ??= e;
    }
  }
  if (failure) return unverified(failure);
  if (open) return unverified(new Error("не найден в частых справочниках"));
  throw new InputError(
    `${label} ${key} не найден в базе ${conn.cfg.name}: Ref_Key действует только в своей базе. Это не значит, что данных ` +
      `нет, — возьмите ссылку из ${from} по этой же базе.`,
  );
}
