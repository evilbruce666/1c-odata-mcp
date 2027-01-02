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
 * Что сверяется, решено замером на копии рабочей УТ 11.5 (02.01.2027): договор, основание счёта и возврата, партнёр
 * соглашения не расходились ни в одном документе; организация соглашения с поставщиком расходилась во всех — её не
 * сверяем.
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
  organization?: unknown;
}

const CONTRACTS_HIDDEN = "Владелец договора не проверен: справочник договоров не опубликован в OData.";
const stop = (text: string): never => {
  throw new InputError(`${text} Ничего не записано.`);
};

/** Поля карточки, которые в этой конфигурации есть: в УТ владелец договора — «Контрагент», в Бухгалтерии — Owner. */
async function readCard(
  conn: Connection,
  set: string,
  ref: string,
  fields: readonly string[],
): Promise<ODataEntity> {
  const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
  const select = ["Ref_Key", ...fields.filter((f) => props.has(f))];
  return conn.client.getEntity<ODataEntity>(`${set}(${odataGuid(ref)})${buildQuery({ select })}`);
}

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
  if (differs(contract["Owner_Key"] ?? contract["Контрагент_Key"], parties.counterparty))
    stop(
      "Договор принадлежит другому контрагенту: возьмите договор этого контрагента из read.counterparty.list_contracts.",
    );
  if (!differs(contract["Организация_Key"], parties.organization)) return [];
  // Филиал на отдельном балансе работает по договорам головной организации: это не чужой договор.
  if (
    (await headOrganization(conn, plainRef(parties.organization)!)) === plainRef(contract["Организация_Key"])
  )
    return ["Договор заключён с головной организацией, документ — на её подразделение."];
  return stop(
    "Договор — другой организации: возьмите договор организации документа или смените организацию документа.",
  );
}

/** Головная организация филиала; undefined — её нет или прочитать не удалось. */
export const headOrganization = (conn: Connection, orgRef: string): Promise<string | undefined> =>
  parentOf(conn, resolveOrganizations, orgRef, "ГоловнаяОрганизация_Key");

const resolveOrganizations = (available: ReadonlySet<string>) =>
  resolveEntity(CATALOGS.organizations, available);

/** Ссылка на вышестоящий объект из карточки; undefined — поля нет, оно пустое или карточку не прочитать. */
async function parentOf(
  conn: Connection,
  setOf: (available: ReadonlySet<string>) => string | undefined,
  ref: string,
  field: string,
): Promise<string | undefined> {
  const set = setOf(await conn.available());
  if (!set || !(await conn.getMetadata()).entities.get(set)?.properties.some((p) => p.name === field))
    return undefined;
  const card = await readCard(conn, set, ref, [field]).catch((e: unknown) => {
    if (e instanceof ODataError && (e.kind === "auth" || e.kind === "not_found")) return undefined;
    throw e;
  });
  return plainRef(card?.[field]);
}

/**
 * Сверка договора документа, которому карточка договора больше ни для чего не нужна. Прочитать её нельзя (нет прав,
 * справочник не опубликован) — документ создаётся, заметка это называет.
 */
export async function checkContract(conn: Connection, parties: ContractParties): Promise<string[]> {
  const ref = plainRef(parties.contract);
  if (!ref) return [];
  const set = resolveEntity(CATALOGS.contracts, await conn.available());
  if (!set) return [CONTRACTS_HIDDEN];
  let contract: ODataEntity;
  try {
    contract = await readCard(conn, set, ref, ["Owner_Key", "Контрагент_Key", "Организация_Key"]);
  } catch (e) {
    if (!(e instanceof ODataError && e.kind === "auth")) throw e;
    return ["Владелец договора не проверен: нет доступа к справочнику договоров."];
  }
  return refuseForeignContract(conn, parties, contract);
}

/**
 * Соглашение УТ, КА и ERP — этого партнёра. Типовое подходит любому клиенту, а подразделение партнёра работает по
 * соглашению вышестоящего партнёра.
 */
export async function checkAgreement(
  conn: Connection,
  set: string,
  agreement: string,
  partner: string,
): Promise<string[]> {
  if (!(await conn.available()).has(set))
    return ["Партнёр соглашения не проверен: справочник соглашений не опубликован в OData."];
  let card: ODataEntity;
  try {
    card = await readCard(conn, set, agreement, ["Партнер_Key", "Типовое"]);
  } catch (e) {
    if (!(e instanceof ODataError && e.kind === "auth")) throw e;
    return ["Партнёр соглашения не проверен: нет доступа к справочнику соглашений."];
  }
  if (card["Типовое"] === true || !differs(card["Партнер_Key"], partner)) return [];
  const partners = (available: ReadonlySet<string>) =>
    available.has("Catalog_Партнеры") ? "Catalog_Партнеры" : undefined;
  if ((await parentOf(conn, partners, partner, "Parent_Key")) === plainRef(card["Партнер_Key"]))
    return ["Соглашение — вышестоящего партнёра."];
  return stop(
    "Соглашение agreementRef — другого партнёра: возьмите соглашение этого клиента или поставщика либо типовое.",
  );
}

const BASIS_TEXT = [
  ["Организация_Key", "другой организации"],
  ["Партнер_Key", "другого партнёра"],
  ["Контрагент_Key", "другого контрагента"],
] as const;

/**
 * Документ-основание — той же организации и того же контрагента. Сверяются поля, которые есть и у основания, и в head;
 * param — как параметр называется у инструмента.
 */
export async function checkBasis(
  conn: Connection,
  set: string,
  basis: string,
  head: Record<string, unknown>,
  param: string,
): Promise<string[]> {
  let doc: ODataEntity;
  try {
    doc = await readCard(
      conn,
      set,
      basis,
      BASIS_TEXT.map(([f]) => f),
    );
  } catch (e) {
    if (!(e instanceof ODataError && e.kind === "auth")) throw e;
    return [`Основание ${param} не проверено: нет доступа к документу.`];
  }
  const foreign = BASIS_TEXT.find(([f]) => differs(doc[f], head[f]));
  if (foreign) stop(`Документ-основание ${param} — ${foreign[1]}: укажите основание этого документа.`);
  return [];
}

/**
 * Пересчёт-основание оприходования и списания УТ — того же склада: организации у пересчёта нет. На копии рабочей УТ 11.5
 * (02.01.2027) склад совпадал у всех 1170 таких документов.
 */
export async function checkRecount(
  conn: Connection,
  set: string,
  basis: string,
  warehouse: string,
  param: string,
): Promise<string[]> {
  if (!(await conn.available()).has(set))
    return [`Основание ${param} не проверено: документ не опубликован в OData.`];
  let doc: ODataEntity;
  try {
    doc = await readCard(conn, set, basis, ["Склад_Key"]);
  } catch (e) {
    if (!(e instanceof ODataError && e.kind === "auth")) throw e;
    return [`Основание ${param} не проверено: нет доступа к документу.`];
  }
  if (differs(doc["Склад_Key"], warehouse))
    stop(`Документ-основание ${param} — другого склада: укажите пересчёт этого склада.`);
  return [];
}
