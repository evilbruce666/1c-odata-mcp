import { traits } from "./traits.js";
import { createHash } from "node:crypto";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { CATALOGS } from "../config/mapping.js";
import { InputError } from "../errors.js";
import { invalidateOrganizations, resolveOrganization } from "../odata/orgs.js";
import { ODataError } from "../odata/errors.js";
import { fetchAll } from "../odata/pagination.js";
import { requireEntity } from "../odata/publication.js";
import { and, buildQuery, cmp, odataGuid, odataString, refGuid } from "../odata/query.js";
import { currentWriteOperationId } from "../odata/write-operation-context.js";
import {
  ORGANIZATION_CONTACTS,
  contactRows,
  mergeContacts,
  withContactsCheck,
} from "../odata/contact-info.js";
import {
  accountError,
  bikError,
  corrAccountError,
  formatError,
  innError,
  keyChecked,
  ogrnError,
} from "../odata/requisites.js";
import { createResultSchema, patchResultSchema } from "../schemas/output.js";
import { type StoredCheck, withStoredCheck } from "./stored-check.js";
import { databaseField, guard, withContent } from "./_shared.js";
import { findCountry } from "./receipt-line.js";
import {
  confirmField,
  createCore,
  patchOrPreview,
  resolveCatalogItem,
  resolveDefaultCurrency,
} from "./write-core.js";

/**
 * Карточка своей организации в Управлении торговлей, КА 2 и ERP 2: создание, правка, банковские счета и ответственные
 * лица. В Бухгалтерии и Рознице организацию заводит помощник 1С вместе с учётной политикой — там отказ.
 *
 * Регистрация в налоговой — отдельный справочник, и организация на неё ссылается: записей три. Журнал операции хранит
 * одну ссылку, поэтому ссылка регистрации вычисляется из ссылки организации: повтор находит уже записанное чтением и
 * доделывает остальное, второй регистрации не появится. Этим же путём правка достраивает регистрацию у организации,
 * заведённой без неё.
 */

const ORGS = "Catalog_Организации";
const REGISTRATIONS = "Catalog_РегистрацииВНалоговомОргане";
const ACCOUNTS = "Catalog_БанковскиеСчетаОрганизаций";
const BANKS = "Catalog_КлассификаторБанков";
const OFFICERS = "Catalog_ОтветственныеЛицаОрганизаций";
const PERSONS = "Catalog_ФизическиеЛица";
const EMPTY = "00000000-0000-0000-0000-000000000000";
const MAIN_ACCOUNT = "ОсновнойБанковскийСчет_Key";

type Row = Record<string, unknown>;
const low = (v: unknown): string => String(v ?? "").toLowerCase();
const real = (v: unknown): string | undefined => (v && v !== EMPTY ? String(v) : undefined);
const text = (v: string | undefined): string | undefined => v?.trim() || undefined;
const errorText = (e: unknown): string => (e instanceof Error ? e.message : String(e));
const day = (d: string): string => `${d}T00:00:00`;
const dayOf = (v: unknown): string | undefined => {
  const s = String(v ?? "").slice(0, 10);
  return s && s !== "0001-01-01" ? s : undefined;
};

function refuse(message: string): never {
  throw new InputError(`${message.replace(/\.$/, "")}. Ничего не записано.`);
}
function refuseIf(problems: Array<string | undefined>): void {
  const found = problems.filter((p): p is string => !!p);
  if (found.length) refuse(found.join("; "));
}

const propsOf = async (conn: Connection, set: string): Promise<Set<string>> =>
  new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));

/** Ссылка, назначенная этой операции при предпросмотре: при повторе объект с ней — не дубль, а она сама. */
export async function ownRef(conn: Connection, confirm: boolean): Promise<string | undefined> {
  const id = currentWriteOperationId();
  return confirm && id ? low((await conn.client.operationEntry(id))?.refKey) || undefined : undefined;
}

async function requireTradeOrganizations(conn: Connection): Promise<Set<string>> {
  await requireEntity(conn, CATALOGS.organizations, "Справочник «Организации»");
  const props = await propsOf(conn, ORGS);
  if (!props.has("ЮрФизЛицо") || !props.has("ИндивидуальныйПредприниматель_Key"))
    refuse(
      "Карточку организации этот инструмент ведёт в Управлении торговлей 11, КА 2 и ERP 2. В Бухгалтерии и Рознице " +
        "организацию заводит помощник 1С вместе с учётной политикой: создайте её в 1С, а отдельные реквизиты меняет " +
        "write.entity.update_entity",
    );
  return props;
}

const readEntity = (conn: Connection, set: string, ref: string, select?: string[]): Promise<ODataEntity> =>
  conn.client.getEntity<ODataEntity>(
    `${set}(${odataGuid(refGuid(ref))})${select ? buildQuery({ select }) : "?$format=json"}`,
  );

/**
 * Дополнительная запись операции. Отправленное сразу попадает в список сверки: забыть его там нельзя, и «verified»
 * говорит обо всём, что операция записала, включая ссылки между объектами.
 */
async function patchEntity(
  conn: Connection,
  sent: StoredCheck[],
  what: string,
  set: string,
  ref: string,
  fields: Row,
): Promise<void> {
  await conn.client.patch(`${set}(${odataGuid(refGuid(ref))})?$format=json`, fields);
  sent.push({ what, set, ref, sent: fields });
}

/** Вторая запись не удалась, первая есть: без этого текста агент сделал бы новый предпросмотр и второй объект. */
function unfinished(done: string, left: string, cause: unknown): never {
  throw new ODataError({
    kind: cause instanceof ODataError ? cause.kind : "unknown",
    message:
      `Записано: ${done}. Не записано: ${left} — ${errorText(cause)}. Повторите подтверждение с тем же operationId и ` +
      "аргументами: записанное не задвоится, остальное допишется. Новый предпросмотр не делайте.",
  });
}

// ─── Реквизиты ───

/** Необязательные реквизиты — одни и те же у создания и правки. */
const requisiteShape = {
  fullName: z.string().optional().describe("Полное наименование"),
  shortName: z.string().optional().describe("Сокращённое наименование"),
  kpp: z.string().optional().describe("КПП (только юрлицо)"),
  ogrn: z.string().optional().describe("ОГРН (13 цифр) или ОГРНИП (15)"),
  registrationDate: z.string().optional().describe("Дата государственной регистрации, YYYY-MM-DD"),
  prefix: z.string().max(2).optional().describe("Префикс номеров документов, до 2 знаков"),
  taxAuthority: z.string().optional().describe("Код налоговой инспекции, 4 цифры"),
  taxAuthorityName: z.string().optional().describe("Наименование инспекции"),
  taxRegistrationDate: z.string().optional().describe("Дата постановки на налоговый учёт, YYYY-MM-DD"),
  oktmo: z.string().optional().describe("ОКТМО"),
  okato: z.string().optional().describe("ОКАТО"),
  okpo: z.string().optional().describe("ОКПО"),
  okopf: z.string().optional().describe("ОКОПФ, 5 цифр"),
  okfs: z.string().optional().describe("ОКФС, 2 цифры"),
  okved: z.string().optional().describe("Основной ОКВЭД 2, напр. 62.01"),
  sfrNumber: z.string().optional().describe("Регистрационный номер СФР"),
  pfrNumber: z.string().optional().describe("Прежний регистрационный номер ПФР"),
  fssNumber: z.string().optional().describe("Прежний регистрационный номер ФСС"),
  phone: z.string().optional().describe("Телефон"),
  email: z.string().optional().describe("Электронная почта"),
  legalAddress: z.string().optional().describe("Юридический адрес одной строкой"),
  actualAddress: z.string().optional().describe("Фактический адрес одной строкой"),
  postalAddress: z.string().optional().describe("Почтовый адрес одной строкой"),
};
type Requisites = {
  [K in keyof typeof requisiteShape]?: string | undefined;
} & { name?: string | undefined; inn?: string | undefined };

/** Реквизит → поле карточки организации. */
const ORG_FIELDS: ReadonlyArray<readonly [keyof Requisites, string]> = [
  ["name", "Description"],
  ["fullName", "НаименованиеПолное"],
  ["shortName", "НаименованиеСокращенное"],
  ["inn", "ИНН"],
  ["kpp", "КПП"],
  ["ogrn", "ОГРН"],
  ["registrationDate", "ДатаРегистрации"],
  ["prefix", "Префикс"],
  ["taxAuthority", "КодНалоговогоОргана"],
  ["taxAuthorityName", "НаименованиеНалоговогоОргана"],
  ["okato", "КодПоОКАТО"],
  ["okpo", "КодПоОКПО"],
  ["okopf", "КодОКОПФ"],
  ["okfs", "КодОКФС"],
  ["okved", "КодОКВЭД2"],
  ["sfrNumber", "РегистрационныйНомерСФР"],
  ["pfrNumber", "РегистрационныйНомерПФР"],
  ["fssNumber", "РегистрационныйНомерФСС"],
];
/** Реквизит → поле регистрации в налоговой. */
const REGISTRATION_FIELDS: ReadonlyArray<readonly [keyof Requisites, string]> = [
  ["taxAuthority", "Code"],
  ["taxAuthorityName", "НаименованиеИФНС"],
  ["kpp", "КПП"],
  ["oktmo", "КодПоОКТМО"],
  ["okato", "КодПоОКАТО"],
  ["taxRegistrationDate", "ДатаПостановкиНаУчет"],
];
const DATES: ReadonlySet<string> = new Set(["registrationDate", "taxRegistrationDate"]);

/** Поля по таблице; реквизита нет в схеме базы — отказ с названием, а не молчаливый пропуск. */
function fieldsBy(
  table: ReadonlyArray<readonly [keyof Requisites, string]>,
  r: Requisites,
  props: ReadonlySet<string>,
  where: string,
): Row {
  const out: Row = {};
  const absent: string[] = [];
  for (const [arg, field] of table) {
    const value = text(r[arg]);
    if (!value) continue;
    if (!props.has(field)) absent.push(`${arg} (${field})`);
    else out[field] = DATES.has(arg) ? day(value) : value;
  }
  if (absent.length) refuse(`${where} этой базы не хранит: ${absent.join(", ")}. Уберите эти аргументы`);
  return out;
}

function checkRequisites(r: Requisites, entrepreneur: boolean): void {
  const v = (k: keyof Requisites) => text(r[k]);
  const when = <T>(value: string | undefined, f: (s: string) => T) => (value ? f(value) : undefined);
  refuseIf([
    when(v("inn"), (s) => innError(s, entrepreneur ? 12 : 10)),
    when(v("ogrn"), (s) => ogrnError(s, entrepreneur ? 15 : 13)),
    v("kpp") && entrepreneur ? "КПП: у индивидуального предпринимателя его нет" : undefined,
    when(v("kpp"), (s) => formatError("kpp", s)),
    when(v("taxAuthority"), (s) => formatError("taxAuthority", s)),
    ...(["oktmo", "okato", "okpo", "okopf", "okfs", "okved"] as const).map((k) =>
      when(v(k), (s) => formatError(k, s)),
    ),
  ]);
}

/** Другая организация с тем же ИНН. Предопределённая «Управленческая организация» ИНН не имеет и дублем не бывает. */
async function innTwin(conn: Connection, inn: string, except: string | undefined): Promise<void> {
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${ORGS}${buildQuery({
      filter: cmp("ИНН", "eq", odataString(inn)),
      select: ["Ref_Key", "Description", "DeletionMark"],
      top: 10,
    })}`,
  );
  const twin = value.find((r) => r["DeletionMark"] !== true && low(r["Ref_Key"]) !== except);
  if (twin)
    refuse(
      `Организация с ИНН ${inn} уже есть: «${String(twin["Description"])}» (${String(twin["Ref_Key"])}). Изменить её — ` +
        "write.organization.update_organization",
    );
}

/** Ссылка регистрации по ссылке организации: одна и та же при любом повторе. */
export function registrationRef(orgRef: string): string {
  const h = createHash("sha256")
    .update(`1c-odata-mcp/tax-registration/${low(orgRef)}`)
    .digest("hex");
  const variant = ((parseInt(h[16]!, 16) & 0x3) | 0x8).toString(16);
  return `${h.slice(0, 8)}-${h.slice(8, 12)}-5${h.slice(13, 16)}-${variant}${h.slice(17, 20)}-${h.slice(20, 32)}`;
}

async function entityOrUndefined(
  conn: Connection,
  set: string,
  ref: string,
): Promise<ODataEntity | undefined> {
  try {
    return await readEntity(conn, set, ref);
  } catch (e) {
    if (e instanceof ODataError && e.kind === "not_found") return undefined;
    throw e;
  }
}

/**
 * Регистрация организации в налоговой: есть — правка, нет — создание и ссылка из организации. Каждый шаг начинается с
 * чтения, поэтому повторять безопасно с любого места.
 */
async function writeRegistration(
  conn: Connection,
  sent: StoredCheck[],
  orgRef: string,
  fields: Row,
): Promise<string> {
  const what = "регистрация в налоговой";
  const org = await readEntity(conn, ORGS, orgRef, ["Ref_Key", "РегистрацияВНалоговомОргане_Key"]);
  const linked = real(org["РегистрацияВНалоговомОргане_Key"]);
  const ref = linked ?? registrationRef(orgRef);
  const existing = await entityOrUndefined(conn, REGISTRATIONS, ref);
  const owner = { Owner_Key: refGuid(orgRef) };
  if (existing) await patchEntity(conn, sent, what, REGISTRATIONS, ref, fields);
  else {
    // Мимо журнала: под этим operationId в нём уже записана организация.
    await conn.client.request(`${REGISTRATIONS}?$format=json`, "POST", {
      Ref_Key: ref,
      ...owner,
      ...fields,
    });
    sent.push({ what, set: REGISTRATIONS, ref, sent: fields });
  }
  if (!linked) {
    // Владелец — и у найденной при повторе: её создала эта же операция.
    sent.push({ what, set: REGISTRATIONS, ref, sent: owner });
    await patchEntity(conn, sent, "организация", ORGS, orgRef, { РегистрацияВНалоговомОргане_Key: ref });
  }
  return ref;
}

/** card — карточка организации без регистрации: новая берёт из неё код инспекции и КПП, если их не передали. */
async function registrationFields(
  conn: Connection,
  passed: Requisites,
  card?: ODataEntity,
): Promise<Row | undefined> {
  if (!REGISTRATION_FIELDS.some(([arg]) => text(passed[arg]))) return undefined;
  const r = { ...passed };
  if (card) {
    const from = (arg: keyof Requisites, field: string) => {
      r[arg] = text(r[arg]) ?? text(String(card[field] ?? ""));
    };
    // Название прежней инспекции к новому коду не относится.
    if (!text(r.taxAuthority)) from("taxAuthorityName", "НаименованиеНалоговогоОргана");
    from("taxAuthority", "КодНалоговогоОргана");
    from("kpp", "КПП");
  }
  await requireEntity(conn, [REGISTRATIONS], "Справочник «Регистрации в налоговом органе»");
  const fields = fieldsBy(
    REGISTRATION_FIELDS,
    r,
    await propsOf(conn, REGISTRATIONS),
    "Регистрация в налоговой",
  );
  if (fields["Code"] || fields["НаименованиеИФНС"])
    fields["Description"] = String(fields["НаименованиеИФНС"] ?? `ИФНС ${String(fields["Code"])}`);
  return fields;
}

/** Код в карточке → его название: 1С подставляет название при выборе из списка, а при записи через OData — нет. */
const NAMED_CODES: ReadonlyArray<readonly [keyof Requisites, string, string]> = [
  ["taxAuthority", "КодНалоговогоОргана", "НаименованиеНалоговогоОргана"],
  ["okopf", "КодОКОПФ", "НаименованиеОКОПФ"],
  ["okfs", "КодОКФС", "НаименованиеОКФС"],
  ["okved", "КодОКВЭД2", "НаименованиеОКВЭД2"],
];

/** Код меняется, а его название не передано: в карточке останется пустое или прежнее название. */
function codeNameNotes(r: Requisites, props: ReadonlySet<string>, card: Row = {}): string[] {
  const left = NAMED_CODES.filter(
    ([arg, code, name]) =>
      text(r[arg]) &&
      props.has(name) &&
      !(arg === "taxAuthority" && text(r.taxAuthorityName)) &&
      // Тот же код с названием — менять нечего.
      !(card[name] && text(r[arg]) === String(card[code] ?? "").trim()),
  );
  if (!left.length) return [];
  const named = left.map(([, , name]) =>
    card[name] ? `${name} (сейчас прежнее: «${String(card[name])}»)` : name,
  );
  return [
    `Названия к кодам 1С сама не подставит: ${named.join(", ")}. Впишите их через write.entity.update_entity` +
      `${left.some(([arg]) => arg === "taxAuthority") ? ", название инспекции — аргументом taxAuthorityName" : ""}.`,
  ];
}

const contactsOf = (conn: Connection, r: Requisites): Promise<Row[]> =>
  contactRows(conn, ORGS, ORGANIZATION_CONTACTS, r);

// ─── Организация ───

type OrganizationInput = Requisites & {
  type: "legal" | "entrepreneur";
  name: string;
  inn: string;
  personRef?: string | undefined;
  confirm: boolean;
};

async function livePerson(conn: Connection, ref: string): Promise<ODataEntity> {
  await requireEntity(conn, [PERSONS], "Справочник «Физические лица»");
  const person = await entityOrUndefined(conn, PERSONS, ref);
  if (!person || person["DeletionMark"] === true || person["IsFolder"] === true)
    refuse(
      `Физлицо ${ref} не найдено, помечено на удаление или это группа. Создать — write.catalog.create_person`,
    );
  return person;
}

async function createOrganization(conn: Connection, a: OrganizationInput): Promise<CallToolResult> {
  const props = await requireTradeOrganizations(conn);
  const entrepreneur = a.type === "entrepreneur";
  checkRequisites(a, entrepreneur);
  if (entrepreneur && !a.personRef)
    refuse("personRef: для ИП нужна ссылка на физлицо. Создать его — write.catalog.create_person");
  if (!entrepreneur && a.personRef)
    refuse(
      "personRef — только для ИП. Руководителя юрлица назначает write.organization.set_responsible_person",
    );
  const inn = a.inn.trim();
  await innTwin(conn, inn, await ownRef(conn, a.confirm));
  const notes: string[] = [];
  if (a.personRef) {
    const person = await livePerson(conn, a.personRef);
    const personInn = String(person["ИНН"] ?? "").trim();
    if (personInn && personInn !== inn)
      refuse(`ИНН организации ${inn} не совпадает с ИНН физлица ${personInn}: у ИП он один`);
    if (!personInn) notes.push("В карточке физлица нет ИНН: внесите его через write.catalog.update_person.");
  }
  const registration = await registrationFields(conn, a);
  const contacts = await contactsOf(conn, a);
  const currency = props.has("ВалютаРегламентированногоУчета_Key")
    ? await resolveDefaultCurrency(conn, true)
    : undefined;
  let country: string | undefined;
  if (props.has("СтранаРегистрации_Key") && (await conn.available()).has("Catalog_СтраныМира")) {
    const found = await findCountry(conn, "643");
    if (typeof found === "string") country = found;
  }
  const payload: Row = {
    ...fieldsBy(ORG_FIELDS, { ...a, fullName: a.fullName ?? a.name }, props, "Карточка организации"),
    ЮрФизЛицо: entrepreneur ? "ИндивидуальныйПредприниматель" : "ЮрЛицо",
    ...(props.has("ЮридическоеФизическоеЛицо")
      ? { ЮридическоеФизическоеЛицо: entrepreneur ? "ФизическоеЛицо" : "ЮридическоеЛицо" }
      : {}),
    ...(a.personRef ? { ИндивидуальныйПредприниматель_Key: refGuid(a.personRef) } : {}),
    ...(props.has("Статус") ? { Статус: "Действует" } : {}),
    ...(currency ? { ВалютаРегламентированногоУчета_Key: currency } : {}),
    ...(country ? { СтранаРегистрации_Key: country } : {}),
    ...(contacts.length ? { КонтактнаяИнформация: contacts } : {}),
  };
  if (props.has("ВалютаРегламентированногоУчета_Key") && !currency)
    notes.push("Рубль (код 643) в справочнике валют не найден: валюту учёта укажите в карточке 1С.");
  if (!a.confirm) {
    notes.push(
      registration
        ? "Вместе с организацией запишется её регистрация в налоговой." +
            (registration["Code"]
              ? ""
              : " Код инспекции не указан, она будет без него: добавьте taxAuthority сейчас или позже через update_organization.")
        : "Код налоговой, КПП и ОКТМО не указаны: регистрация в налоговой не создаётся, её добавит update_organization.",
      "Если в базе уже есть своя организация, в 1С должна быть включена настройка «Несколько организаций»: через OData она не видна.",
      "Учётную политику и налоги новой организации задают в 1С.",
      ...codeNameNotes(a, props),
    );
  }
  const result = await createCore(conn, ORGS, payload, a.confirm, notes, () => undefined);
  if (result.isError) return result;
  const sc = result.structuredContent as Row;
  if (!a.confirm)
    return registration
      ? withContent(result, { ...sc, willAlsoCreate: { [REGISTRATIONS]: registration } })
      : result;

  invalidateOrganizations(conn);
  const ref = String(sc["ref"]);
  if (sc["deletionMark"] === true) return result;
  let registered: string | undefined;
  const sent: StoredCheck[] = [{ what: "организация", set: ORGS, ref, sent: payload }];
  try {
    // Без головной организации (ссылки на саму себя) карточка в 1С неполная; ссылка известна только после записи.
    const saved = await readEntity(conn, ORGS, ref, ["Ref_Key", "ГоловнаяОрганизация_Key"]);
    if (!real(saved["ГоловнаяОрганизация_Key"]))
      await patchEntity(conn, sent, "организация", ORGS, ref, { ГоловнаяОрганизация_Key: ref });
    if (registration) registered = await writeRegistration(conn, sent, ref, registration);
  } catch (e) {
    unfinished(`организация (${ref})`, registration ? "регистрация в налоговой" : "головная организация", e);
  }
  return withStoredCheck(
    conn,
    withContent(result, { ...sc, ...(registered ? { registrationRef: registered } : {}) }),
    sent,
  );
}

async function updateOrganization(
  conn: Connection,
  a: Requisites & { organization: string; confirm: boolean },
): Promise<CallToolResult> {
  const props = await requireTradeOrganizations(conn);
  const found = await resolveOrganization(conn, a.organization);
  const org = await readEntity(conn, ORGS, found.ref);
  if (org["Predefined"] === true && text(a.inn))
    refuse(`«${found.name}» — служебная управленческая организация: ИНН у неё не бывает`);
  checkRequisites(a, org["ЮрФизЛицо"] === "ИндивидуальныйПредприниматель");
  const inn = text(a.inn);
  if (inn && inn !== String(org["ИНН"] ?? "").trim()) await innTwin(conn, inn, low(found.ref));
  const fields = fieldsBy(ORG_FIELDS, a, props, "Карточка организации");
  const linked = real(org["РегистрацияВНалоговомОргане_Key"]);
  const registration = await registrationFields(conn, a, linked ? undefined : org);
  const contacts = await contactsOf(conn, a);
  const notes = codeNameNotes(a, props, org);
  if (contacts.length) {
    const previous = org["КонтактнаяИнформация"];
    if (!Array.isArray(previous)) refuse("Не удалось прочитать прежние контакты организации");
    fields["КонтактнаяИнформация"] = mergeContacts(previous as Row[], contacts);
    notes.push("Заменяются контакты только переданных видов, остальные остаются.");
  }
  if (!Object.keys(fields).length && !registration) refuse("Не задано ни одного реквизита для изменения");
  if (registration && !a.confirm)
    notes.push(
      linked
        ? "Изменится и регистрация организации в налоговой."
        : "У организации нет регистрации в налоговой: она будет создана.",
    );
  const linkedWrites: StoredCheck[] = [];
  if (registration && a.confirm) {
    try {
      await writeRegistration(conn, linkedWrites, found.ref, registration);
    } catch (e) {
      throw new ODataError({
        kind: e instanceof ODataError ? e.kind : "unknown",
        message: `Запись регистрации в налоговой не подтверждена, карточка организации не менялась: ${errorText(e)}. Повторите вызов с теми же аргументами: второй регистрации не появится.`,
      });
    }
  }
  // Только ОКТМО или дата учёта: в самой организации менять нечего.
  const own = Object.keys(fields).length ? fields : { Description: String(org["Description"]) };
  let result: CallToolResult;
  try {
    result = await patchOrPreview(conn, ORGS, found.ref, own, a.confirm, notes);
  } catch (e) {
    if (!registration || !a.confirm) throw e;
    throw new ODataError({
      kind: e instanceof ODataError ? e.kind : "unknown",
      message: `Регистрация в налоговой уже изменена, а запись карточки организации не подтверждена: ${errorText(e)}. Повторите вызов с теми же аргументами.`,
    });
  }
  if (a.confirm) invalidateOrganizations(conn);
  if (result.isError) return result;
  let sc = result.structuredContent as Row;
  const sent = fields["КонтактнаяИнформация"] as Row[] | undefined;
  if (a.confirm && sent) sc = await withContactsCheck(conn, ORGS, found.ref, sent, sc);
  if (!registration) return withContent(result, sc);
  if (!a.confirm) return withContent(result, { ...sc, registration });
  return withStoredCheck(conn, withContent(result, { ...sc, registrationUpdated: true }), linkedWrites);
}

// ─── Банковский счёт ───

const bankDetailsField = z
  .object({
    name: z.string().min(1).describe("Наименование банка"),
    correspondentAccount: z.string().optional().describe("Корреспондентский счёт"),
    city: z.string().optional().describe("Город"),
  })
  .optional()
  .describe(
    "Реквизиты банка вручную — только если его нет в классификаторе (в новой базе классификатор пуст). Спросите пользователя",
  );
type BankDetails = z.infer<typeof bankDetailsField>;

async function bankByBik(conn: Connection, bik: string): Promise<{ ref: string; name: string } | undefined> {
  if (!(await conn.available()).has(BANKS)) return undefined;
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${BANKS}${buildQuery({
      filter: and(cmp("Code", "eq", odataString(bik)), "IsFolder eq false", "DeletionMark eq false"),
      select: ["Ref_Key", "Description"],
      top: 2,
    })}`,
  );
  return value[0] ? { ref: String(value[0]["Ref_Key"]), name: String(value[0]["Description"]) } : undefined;
}

/** Поля банка: ссылка на классификатор, а с пустым классификатором — реквизиты, записанные в самом счёте. */
async function bankFields(
  conn: Connection,
  bik: string,
  details: BankDetails,
  notes: string[],
): Promise<Row> {
  const bank = await bankByBik(conn, bik);
  if (bank) {
    notes.push(`Банк: «${bank.name}», БИК ${bik}, из классификатора.`);
    if (details) notes.push("bankDetails не применены: банк есть в классификаторе.");
    return {
      Банк_Key: bank.ref,
      РучноеИзменениеРеквизитовБанка: false,
      БИКБанка: "",
      НаименованиеБанка: "",
      КоррСчетБанка: "",
      ГородБанка: "",
    };
  }
  if (!details)
    refuse(
      `Банка с БИК ${bik} нет в классификаторе банков. Загрузите классификатор в 1С («Банки» → «Загрузить ` +
        "классификатор») и повторите либо, если пользователь согласен, передайте реквизиты банка в bankDetails: они " +
        "запишутся в сам счёт",
    );
  const corr = text(details.correspondentAccount);
  if (corr) refuseIf([corrAccountError(corr, bik)]);
  notes.push(
    "Реквизиты банка записываются в сам счёт. После загрузки классификатора привяжите счёт к нему: " +
      "write.organization.update_bank_account с этим БИК.",
  );
  return {
    Банк_Key: EMPTY,
    РучноеИзменениеРеквизитовБанка: true,
    БИКБанка: bik,
    НаименованиеБанка: details.name.trim(),
    КоррСчетБанка: corr ?? "",
    ГородБанка: text(details.city) ?? "",
  };
}

const MAIN = "основной счёт организации";

const makeMainField = z.boolean().default(false).describe("Сделать основным счётом организации");

async function createAccount(
  conn: Connection,
  a: {
    organization: string;
    accountNumber: string;
    bik: string;
    bankDetails?: BankDetails;
    currency?: string | undefined;
    label?: string | undefined;
    makeMain: boolean;
    requirePaymentRequests: boolean;
    confirm: boolean;
  },
): Promise<CallToolResult> {
  await requireTradeOrganizations(conn);
  await requireEntity(conn, [ACCOUNTS], "Справочник «Банковские счета организаций»");
  const org = await resolveOrganization(conn, a.organization);
  const number = a.accountNumber.replace(/\s/g, "");
  const bik = a.bik.trim();
  refuseIf([bikError(bik) ?? accountError(number, bik)]);
  const own = await ownRef(conn, a.confirm);
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${ACCOUNTS}${buildQuery({
      filter: and(cmp("Owner_Key", "eq", odataGuid(org.ref)), cmp("НомерСчета", "eq", odataString(number))),
      select: ["Ref_Key", "Description", "DeletionMark"],
      top: 10,
    })}`,
  );
  const twin = value.find((r) => r["DeletionMark"] !== true && low(r["Ref_Key"]) !== own);
  if (twin)
    refuse(
      `Счёт ${number} у организации «${org.name}» уже есть (${String(twin["Ref_Key"])}). Изменить его — ` +
        "write.organization.update_bank_account",
    );
  const props = await propsOf(conn, ACCOUNTS);
  const currency = a.currency
    ? (await resolveCatalogItem(conn, CATALOGS.currencies, "Справочник «Валюты»", a.currency)).ref
    : await resolveDefaultCurrency(conn, true);
  if (!currency) refuse("Рубль (код 643) в справочнике валют не найден: укажите currency");
  const notes = [
    `Организация: «${org.name}».`,
    keyChecked(bik)
      ? "Ключ счёта сошёлся с БИК, но это не доказывает, что БИК верен: сверьте реквизиты с банком."
      : "Ключ счёта не проверен: БИК не банка, а казначейства или Банка России. Сверьте реквизиты.",
  ];
  const bank = await bankFields(conn, bik, a.bankDetails, notes);
  if (a.makeMain) notes.push("Счёт станет основным вместо прежнего.");
  const payload: Row = {
    Description: text(a.label) ?? number,
    Owner_Key: org.ref,
    ...(props.has("IsFolder") ? { IsFolder: false } : {}),
    ТипСчета: "Расчетный",
    НомерСчета: number,
    ВалютаДенежныхСредств_Key: currency,
    РазрешитьПлатежиБезУказанияЗаявок: !a.requirePaymentRequests,
    ...bank,
  };
  const result = await createCore(conn, ACCOUNTS, payload, a.confirm, notes, () => undefined);
  if (!a.confirm || result.isError) return result;
  const sc = result.structuredContent as Row;
  if (sc["deletionMark"] === true)
    return a.makeMain ? withContent(result, { ...sc, setAsMain: false }) : result;
  const sent: StoredCheck[] = [{ what: "счёт", set: ACCOUNTS, ref: String(sc["ref"]), sent: payload }];
  if (!a.makeMain) return withStoredCheck(conn, result, sent);
  try {
    await patchEntity(conn, sent, MAIN, ORGS, org.ref, { [MAIN_ACCOUNT]: String(sc["ref"]) });
  } catch (e) {
    unfinished(`счёт (${String(sc["ref"])})`, "признак основного счёта у организации", e);
  }
  return withStoredCheck(conn, withContent(result, { ...sc, setAsMain: true }), sent);
}

async function updateAccount(
  conn: Connection,
  a: {
    ref: string;
    bik?: string | undefined;
    bankDetails?: BankDetails;
    label?: string | undefined;
    closed?: boolean | undefined;
    requirePaymentRequests?: boolean | undefined;
    makeMain: boolean;
    confirm: boolean;
  },
): Promise<CallToolResult> {
  await requireTradeOrganizations(conn);
  await requireEntity(conn, [ACCOUNTS], "Справочник «Банковские счета организаций»");
  const account = await entityOrUndefined(conn, ACCOUNTS, a.ref);
  if (!account || account["IsFolder"] === true) refuse(`Счёт организации ${a.ref} не найден`);
  if (account["DeletionMark"] === true) refuse("Счёт помечен на удаление: сначала снимите пометку");
  const notes: string[] = [];
  const bik = text(a.bik);
  if (a.bankDetails && !bik) refuse("bankDetails передают вместе с bik");
  if (bik) refuseIf([bikError(bik) ?? accountError(String(account["НомерСчета"] ?? "").trim(), bik)]);
  if (a.makeMain && (a.closed ?? account["Закрыт"] === true)) refuse("Закрытый счёт основным не делают");
  const fields: Row = {
    ...(text(a.label) ? { Description: text(a.label) } : {}),
    ...(bik ? await bankFields(conn, bik, a.bankDetails, notes) : {}),
    ...(a.closed === undefined ? {} : { Закрыт: a.closed }),
    ...(a.requirePaymentRequests === undefined
      ? {}
      : { РазрешитьПлатежиБезУказанияЗаявок: !a.requirePaymentRequests }),
  };
  if (!Object.keys(fields).length && !a.makeMain) refuse("Не задано, что изменить");
  if (a.makeMain) notes.push("Счёт станет основным у организации вместо прежнего.");
  const own = Object.keys(fields).length ? fields : { Description: String(account["Description"]) };
  const result = await patchOrPreview(conn, ACCOUNTS, a.ref, own, a.confirm, notes);
  if (!a.confirm || result.isError || !a.makeMain) return result;
  const sent: StoredCheck[] = [];
  try {
    await patchEntity(conn, sent, MAIN, ORGS, String(account["Owner_Key"]), {
      [MAIN_ACCOUNT]: refGuid(a.ref),
    });
  } catch (e) {
    throw new ODataError({
      kind: e instanceof ODataError ? e.kind : "unknown",
      message: `Счёт изменён, но основным не стал: ${errorText(e)}. Повторите вызов с теми же аргументами.`,
    });
  }
  return withStoredCheck(
    conn,
    withContent(result, { ...(result.structuredContent as Row), setAsMain: true }),
    sent,
  );
}

// ─── Ответственные лица ───

const ROLES = {
  director: { value: "Руководитель", label: "руководитель", position: "Руководитель" },
  accountant: { value: "ГлавныйБухгалтер", label: "главный бухгалтер", position: "Главный бухгалтер" },
  cashier: { value: "Кассир", label: "кассир", position: "Кассир" },
} as const;

const previousDay = (d: string): string =>
  new Date(Date.parse(`${d}T00:00:00Z`) - 86_400_000).toISOString().slice(0, 10);

async function setResponsible(
  conn: Connection,
  a: {
    organization: string;
    role: keyof typeof ROLES;
    personRef: string;
    position?: string | undefined;
    from: string;
    replace: boolean;
    confirm: boolean;
  },
): Promise<CallToolResult> {
  await requireTradeOrganizations(conn);
  await requireEntity(conn, [OFFICERS], "Справочник «Ответственные лица организаций»");
  const org = await resolveOrganization(conn, a.organization);
  const role = ROLES[a.role];
  const from = a.from;
  const person = await livePerson(conn, a.personRef);
  const own = await ownRef(conn, a.confirm);
  const { rows } = await fetchAll<ODataEntity>(
    conn.client,
    OFFICERS,
    {
      filter: and(
        cmp("Owner_Key", "eq", odataGuid(org.ref)),
        cmp("ОтветственноеЛицо", "eq", odataString(role.value)),
        "DeletionMark eq false",
      ),
      select: ["Ref_Key", "Description", "ФизическоеЛицо_Key", "ДатаНачала", "ДатаОкончания"],
    },
    100,
    100,
  );
  const active = rows.filter(
    (r) => low(r["Ref_Key"]) !== own && (dayOf(r["ДатаОкончания"]) ?? "9999-12-31") >= from,
  );
  const describe = (r: ODataEntity) =>
    `«${String(r["Description"])}» с ${dayOf(r["ДатаНачала"]) ?? "неуказанной даты"} (${String(r["Ref_Key"])})`;
  const same = active.find((r) => low(r["ФизическоеЛицо_Key"]) === low(refGuid(a.personRef)));
  if (same) refuse(`Этот человек уже ${role.label} организации «${org.name}»: ${describe(same)}`);
  const later = active.find((r) => (dayOf(r["ДатаНачала"]) ?? "") >= from);
  if (later)
    refuse(
      `С ${from} или позже уже назначен ${role.label}: ${describe(later)}. Проверьте дату: прежнему ставится окончание днём раньше`,
    );
  if (active.length && !a.replace)
    refuse(
      `У организации «${org.name}» уже есть действующий ${role.label}: ${active.map(describe).join("; ")}. Если это смена, ` +
        `повторите с replace=true: прежнему поставится дата окончания ${previousDay(from)}`,
    );
  const position = text(a.position) ?? role.position;
  const name = String(person["Description"]);
  const notes = [
    `Организация: «${org.name}». Роль: ${role.label}. Человек: ${name}.`,
    ...(a.position ? [] : [`Должность не указана: взята «${position}».`]),
    ...active.map((r) => `Прежний ${role.label} ${describe(r)}: дата окончания станет ${previousDay(from)}.`),
  ];
  const payload: Row = {
    Description: `${name}, ${position}`.slice(0, 150),
    Owner_Key: org.ref,
    ОтветственноеЛицо: role.value,
    ФизическоеЛицо_Key: refGuid(a.personRef),
    Должность: position,
    ДатаНачала: day(from),
  };
  const result = await createCore(conn, OFFICERS, payload, a.confirm, notes, () => undefined);
  if (!a.confirm || result.isError) return result;
  const sc = result.structuredContent as Row;
  if (sc["deletionMark"] === true) return result;
  // Наименование составил коннектор, и 1С вправе его обрезать: пользователь его не задавал.
  const { Description: _composed, ...given } = payload;
  const sent: StoredCheck[] = [{ what: role.label, set: OFFICERS, ref: String(sc["ref"]), sent: given }];
  try {
    for (const r of active)
      await patchEntity(conn, sent, `прежний ${role.label}`, OFFICERS, String(r["Ref_Key"]), {
        ДатаОкончания: day(previousDay(from)),
      });
  } catch (e) {
    unfinished(`новый ${role.label} (${String(sc["ref"])})`, "дата окончания у прежнего", e);
  }
  return withStoredCheck(
    conn,
    withContent(result, {
      ...sc,
      ...(active.length ? { replaced: active.map((r) => String(r["Ref_Key"])) } : {}),
    }),
    sent,
  );
}

// ─── Регистрация инструментов ───

const orgField = z.string().min(1).describe("Организация: наименование, ИНН или Ref_Key");
const requestsField = "true — платежи со счёта или из кассы только по заявкам на расходование";

export function registerOrganizationWriteTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.organization.create_organization",
    {
      title: "Создать организацию (УТ 11, КА 2, ERP 2)",
      _meta: traits({ write: "create", secondStep: true }),
      description:
        "Заводит свою организацию или ИП вместе с регистрацией в налоговой, кодами и контактами. Контрагента создаёт " +
        "write.counterparty.create_counterparty. Для ИП сначала создайте физлицо (write.catalog.create_person). Реквизиты " +
        "берите у пользователя, пропущенные не придумывайте: их добавит update_organization. ИНН и ОГРН проверяются по " +
        "контрольным разрядам, повтор ИНН — отказ. Дальше: create_bank_account и set_responsible_person. По умолчанию " +
        "предпросмотр (dry-run); создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        type: z.enum(["legal", "entrepreneur"]).describe("legal — юрлицо, entrepreneur — ИП"),
        name: z.string().trim().min(1).describe("Рабочее наименование в 1С"),
        inn: z.string().describe("ИНН: 10 цифр у юрлица, 12 у ИП"),
        personRef: z.string().optional().describe("ИП, обязательно: Ref_Key физлица"),
        ...requisiteShape,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ...a }) =>
      guard("write.organization.create_organization", () => createOrganization(ctx.db(database), a)),
  );

  server.registerTool(
    "write.organization.update_organization",
    {
      title: "Изменить организацию (УТ 11, КА 2, ERP 2)",
      _meta: traits({ write: "edit", destructive: true, idempotent: true }),
      description:
        "Меняет реквизиты, коды и контакты своей организации; непереданное не трогает. Контакт заменяется только того же " +
        "вида. КПП, налоговая, ОКТМО и дата учёта меняются и в регистрации в налоговой, а если её нет, она создаётся. " +
        "Другие поля карточки меняет write.entity.update_entity. По умолчанию предпросмотр; применение — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        organization: orgField,
        name: z.string().optional().describe("Новое рабочее наименование"),
        inn: z.string().optional().describe("ИНН"),
        ...requisiteShape,
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, ...a }) =>
      guard("write.organization.update_organization", () => updateOrganization(ctx.db(database), a)),
  );

  server.registerTool(
    "write.organization.create_bank_account",
    {
      title: "Создать банковский счёт организации (УТ 11, КА 2, ERP 2)",
      _meta: traits({ write: "create", destructive: true, secondStep: true }),
      description:
        "Заводит расчётный счёт своей организации; счёт контрагента — write.counterparty.create_bank_account. Ключ счёта " +
        "проверяется по БИК, тот же номер у организации — отказ. Нет банка в классификаторе — отказ с вариантами. По " +
        "умолчанию предпросмотр; создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        organization: orgField,
        accountNumber: z.string().min(1).describe("Номер счёта, 20 цифр"),
        bik: z.string().min(1).describe("БИК банка, 9 цифр"),
        bankDetails: bankDetailsField,
        currency: z.string().optional().describe("Валюта: код или название; по умолчанию рубль"),
        label: z.string().optional().describe("Наименование счёта; по умолчанию его номер"),
        makeMain: makeMainField,
        requirePaymentRequests: z.boolean().default(false).describe(requestsField),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ...a }) =>
      guard("write.organization.create_bank_account", () => createAccount(ctx.db(database), a)),
  );

  server.registerTool(
    "write.organization.update_bank_account",
    {
      title: "Изменить банковский счёт организации (УТ 11, КА 2, ERP 2)",
      _meta: traits({ write: "edit", destructive: true, idempotent: true }),
      description:
        "Привязывает счёт к банку из классификатора (передайте bik — например, после загрузки классификатора), делает его " +
        "основным, закрывает или переименовывает. Номер счёта не меняется: для другого номера создайте новый счёт. По " +
        "умолчанию предпросмотр; применение — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        ref: z.string().describe("Ref_Key счёта (read.organization.get_organization_card, bankAccounts)"),
        bik: z.string().optional().describe("БИК банка, 9 цифр"),
        bankDetails: bankDetailsField,
        label: z.string().optional().describe("Новое наименование счёта"),
        closed: z.boolean().optional().describe("true — счёт закрыт, false — снова открыт"),
        requirePaymentRequests: z.boolean().optional().describe(requestsField),
        makeMain: makeMainField,
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, ...a }) =>
      guard("write.organization.update_bank_account", () => updateAccount(ctx.db(database), a)),
  );

  server.registerTool(
    "write.organization.set_responsible_person",
    {
      title: "Назначить ответственное лицо организации (УТ 11, КА 2, ERP 2)",
      _meta: traits({ write: "create", destructive: true, secondStep: true }),
      description:
        "Назначает руководителя, главного бухгалтера или кассира с даты: их подписи 1С ставит в печатные формы. Роль " +
        "занята — отказ с именем действующего; смена — с replace=true, прежнему ставится дата окончания. По умолчанию " +
        "предпросмотр; запись — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        organization: orgField,
        role: z
          .enum(["director", "accountant", "cashier"])
          .describe("director — руководитель, accountant — главный бухгалтер, cashier — кассир"),
        personRef: z.string().describe("Ref_Key физлица"),
        position: z
          .string()
          .optional()
          .describe("Должность для печатных форм, напр. «Генеральный директор»; без неё — название роли"),
        from: z.string().trim().min(1).describe("С какой даты, YYYY-MM-DD"),
        replace: z.boolean().default(false).describe("true — сменить действующего"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ...a }) =>
      guard("write.organization.set_responsible_person", () => setResponsible(ctx.db(database), a)),
  );
}
