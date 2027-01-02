import { CATALOGS, resolveEntity } from "../config/mapping.js";
import type { Connection } from "../context.js";
import { InputError } from "../errors.js";
import { ODataError } from "../odata/errors.js";
import { EMPTY_REF } from "../odata/pricing.js";
import { buildQuery, odataGuid } from "../odata/query.js";
import type { ODataEntity } from "../types/odata.js";

/**
 * Связи документа: договор, соглашение и основание — того же контрагента и организации. Форма 1С чужих не предлагает, а
 * через OData 1С их принимает, и долг ложится не туда. Сверка одна на все конфигурации и документы: раньше каждая ветка
 * решала сама, и УТ с КА остались без неё.
 *
 * Что сверяется и насколько строго, решено замером на копии рабочей УТ 11.5. Проведённые документы изредка ссылаются на договор
 * другого контрагента того же партнёра и на соглашение другого клиента — предупреждение. Основания не расходились, а остальные
 * чужие договоры похожи на ошибки ввода (карточка-дубль, не та организация) — отказ.
 */

/** Ссылка для сравнения: без скобок, пробелов и регистра; пустая — undefined. */
export const plainRef = (v: unknown): string | undefined => {
  const ref = typeof v === "string" ? v.trim().replace(/[{}]/g, "").toLowerCase() : "";
  return ref && ref !== EMPTY_REF ? ref : undefined;
};

/** Обе ссылки заданы и разные: незаполненное поле карточки — не расхождение. */
const differs = (a: unknown, b: unknown): boolean => {
  const [x, y] = [plainRef(a), plainRef(b)];
  return x !== undefined && y !== undefined && x !== y;
};

/** Чей договор сверять. */
export interface ContractParties {
  contract?: unknown;
  counterparty?: unknown;
  /** Партнёр документа УТ, КА и ERP: у него бывает несколько контрагентов. */
  partner?: unknown;
  organization?: unknown;
}

const CONTRACTS_HIDDEN = "Договор: владелец не проверен — объект не опубликован в OData.";
/** Флаг договора УТ, КА и ERP: по нему работают и дочерние партнёры, у каждого — свой контрагент. */
const FOR_CHILDREN = "РазрешенаРаботаСДочернимиПартнерами";
const stop = (text: string): never => {
  throw new InputError(`${text} Ничего не записано.`);
};

/**
 * Карточка связанного объекта — единственный способ прочитать её для сверки. Прочитать не дают (не опубликована, нет прав)
 * — строка-заметка, документ создаётся; объекта нет — отказ с именем параметра. what — «Договор contractRef».
 * Поля берутся те, что в этой конфигурации есть: в УТ владелец договора — «Контрагент», в Бухгалтерии — Owner.
 */
async function cardOf(
  conn: Connection,
  set: string | undefined,
  ref: string,
  fields: readonly string[],
  what: string,
): Promise<ODataEntity | string> {
  if (!set || !(await conn.available()).has(set))
    return `${what}: владелец не проверен — объект не опубликован в OData.`;
  const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
  const select = ["Ref_Key", ...fields.filter((f) => props.has(f))];
  try {
    return await conn.client.getEntity<ODataEntity>(`${set}(${odataGuid(ref)})${buildQuery({ select })}`);
  } catch (e) {
    if (e instanceof ODataError && e.kind === "auth")
      return `${what}: владелец не проверен — нет прав на чтение.`;
    if (e instanceof ODataError && e.kind === "not_found")
      throw new NotFoundHere(`${what}: в базе нет такого объекта (${ref}). Ничего не записано.`);
    throw e;
  }
}

/** Связанного объекта в базе нет: вызывающий может дополнить подсказкой. */
export class NotFoundHere extends InputError {}

/**
 * Договор другого контрагента или другой организации: отказ до записи. contract — прочитанная карточка; undefined —
 * справочник договоров не опубликован.
 */
export async function refuseForeignContract(
  conn: Connection,
  parties: ContractParties,
  contract: ODataEntity | undefined,
): Promise<string[]> {
  if (!contract) return [CONTRACTS_HIDDEN];
  const notes: string[] = [];
  if (differs(contract["Owner_Key"] ?? contract["Контрагент_Key"], parties.counterparty)) {
    const partner = plainRef(parties.partner);
    const samePartner = partner !== undefined && partner === plainRef(contract["Партнер_Key"]);
    if (samePartner || contract[FOR_CHILDREN] === true)
      notes.push(
        `ВНИМАНИЕ: договор — другого контрагента ${samePartner ? "того же партнёра" : "(по нему разрешена работа с дочерними партнёрами)"}. Проверьте, что выбран верный.`,
      );
    else
      stop(
        "Договор принадлежит другому контрагенту: возьмите договор этого контрагента из read.counterparty.list_contracts.",
      );
  }
  if (!differs(contract["Организация_Key"], parties.organization)) return notes;
  // Филиал на отдельном балансе работает по договорам головной организации: это не чужой договор.
  if (
    (await headOrganization(conn, plainRef(parties.organization)!)) === plainRef(contract["Организация_Key"])
  )
    return [...notes, "Договор заключён с головной организацией, документ — на её подразделение."];
  return stop(
    "Договор — другой организации: возьмите договор организации документа или смените организацию документа.",
  );
}

/** Головная организация филиала; undefined — её нет или прочитать не удалось. */
export async function headOrganization(conn: Connection, orgRef: string): Promise<string | undefined> {
  const FIELD = "ГоловнаяОрганизация_Key";
  const set = resolveEntity(CATALOGS.organizations, await conn.available());
  if (!set || !(await conn.getMetadata()).entities.get(set)?.properties.some((p) => p.name === FIELD))
    return undefined;
  const card = await cardOf(conn, set, orgRef, [FIELD], "Организация").catch((e: unknown) => {
    if (e instanceof NotFoundHere) return "";
    throw e;
  });
  return typeof card === "string" ? undefined : plainRef(card[FIELD]);
}

/**
 * Сверка договора документа, которому карточка договора больше ни для чего не нужна. Прочитать её нельзя (нет прав,
 * справочник не опубликован) — документ создаётся, заметка это называет.
 */
export async function checkContract(conn: Connection, parties: ContractParties): Promise<string[]> {
  const ref = plainRef(parties.contract);
  if (!ref) return [];
  const set = resolveEntity(CATALOGS.contracts, await conn.available());
  const contract = await cardOf(
    conn,
    set,
    ref,
    ["Owner_Key", "Контрагент_Key", "Партнер_Key", "Организация_Key", FOR_CHILDREN],
    "Договор",
  );
  return typeof contract === "string" ? [contract] : refuseForeignContract(conn, parties, contract);
}

/**
 * Соглашение УТ, КА и ERP другого партнёра — предупреждение, а не отказ: форма 1С такое допускает, и на копии рабочей УТ 11.5
 * такие реализации проведены. Долг от соглашения не зависит — только цены и условия. Типовое подходит любому клиенту.
 */
export async function checkAgreement(
  conn: Connection,
  set: string,
  agreement: string,
  partner: string,
): Promise<string[]> {
  const card = await cardOf(conn, set, agreement, ["Партнер_Key", "Типовое"], "Соглашение agreementRef");
  if (typeof card === "string") return [card];
  return card["Типовое"] === true || !differs(card["Партнер_Key"], partner)
    ? []
    : [
        "ВНИМАНИЕ: соглашение agreementRef — другого партнёра. Проверьте, что цены и условия взяты из верного.",
      ];
}

const BASIS_TEXT = [
  ["Организация_Key", "другой организации"],
  ["Партнер_Key", "другого партнёра"],
  ["Контрагент_Key", "другого контрагента"],
  // У пересчёта УТ организации нет — только склад; на копии рабочей УТ 11.5 он не расходился ни в одном документе.
  ["Склад_Key", "другого склада"],
] as const;
type BasisField = (typeof BASIS_TEXT)[number][0];

/**
 * Документ-основание — той же организации и того же контрагента (пересчёт — того же склада). Сверяются поля из match,
 * которые есть и у основания, и в head; param — как параметр называется у инструмента.
 */
export async function checkBasis(
  conn: Connection,
  set: string,
  basis: string,
  head: Record<string, unknown>,
  param: string,
  match: readonly BasisField[] = ["Организация_Key", "Партнер_Key", "Контрагент_Key"],
): Promise<string[]> {
  const doc = await cardOf(conn, set, basis, match, `Документ-основание ${param}`);
  if (typeof doc === "string") return [doc];
  const foreign = BASIS_TEXT.find(([f]) => match.includes(f) && differs(doc[f], head[f]));
  if (foreign) stop(`Документ-основание ${param} — ${foreign[1]}: укажите основание этого документа.`);
  return [];
}
