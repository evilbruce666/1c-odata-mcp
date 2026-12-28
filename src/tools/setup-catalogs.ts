import { traits } from "./traits.js";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { CATALOGS } from "../config/mapping.js";
import { InputError } from "../errors.js";
import { PERSON_CONTACTS, contactRows, mergeContacts, withContactsCheck } from "../odata/contact-info.js";
import { tradeBase } from "../odata/configuration.js";
import { resolveOrganization } from "../odata/orgs.js";
import { requireEntity } from "../odata/publication.js";
import { and, buildQuery, cmp, odataGuid, odataString, or, refGuid } from "../odata/query.js";
import { innError, snilsError, snilsFormat } from "../odata/requisites.js";
import { createResultSchema, patchResultSchema } from "../schemas/output.js";
import { createdAndChecked } from "./stored-check.js";
import { databaseField, guard, withContent } from "./_shared.js";
import { ownRef } from "./organization-write.js";
import { KINDS, UNITS } from "../odata/configuration.js";
import { resolveUnit, vatRateFor } from "./trade-nomenclature.js";
import { previewDay } from "./trade-counterparty.js";
import {
  confirmField,
  createCore,
  patchOrPreview,
  resolveCatalogItem,
  resolveDefaultCurrency,
} from "./write-core.js";

/**
 * Справочники, без которых в чистой базе не завести ни товара, ни документа: физлицо, склад, касса, вид номенклатуры.
 * Создаётся рабочий минимум; остальные поля меняет write.entity.update_entity.
 */

const PERSONS = "Catalog_ФизическиеЛица";
const WAREHOUSES = "Catalog_Склады";
const CASH_DESKS = "Catalog_Кассы";
const GROUPS = "Catalog_ГруппыФинансовогоУчетаНоменклатуры";

type Row = Record<string, unknown>;
const low = (v: unknown): string => String(v ?? "").toLowerCase();
const text = (v: string | undefined): string | undefined => v?.trim() || undefined;

function refuse(message: string): never {
  throw new InputError(`${message.replace(/\.$/, "")}. Ничего не записано.`);
}

const propsOf = async (conn: Connection, set: string): Promise<Set<string>> =>
  new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));

async function find(conn: Connection, set: string, filter: string, select: string[]): Promise<ODataEntity[]> {
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${set}${buildQuery({ filter, select: ["Ref_Key", "Description", "DeletionMark", ...select], top: 20 })}`,
  );
  return value;
}

/** Действующий элемент с тем же наименованием, кроме созданного этой же операцией. */
async function nameTwin(
  conn: Connection,
  set: string,
  name: string,
  confirm: boolean,
  owner?: string,
): Promise<ODataEntity | undefined> {
  const own = await ownRef(conn, confirm);
  const rows = await find(
    conn,
    set,
    and(cmp("Description", "eq", odataString(name)), owner && cmp("Owner_Key", "eq", odataGuid(owner))),
    [],
  );
  return rows.find((r) => r["DeletionMark"] !== true && low(r["Ref_Key"]) !== own);
}

/** Создание с чтением записанного: ответ «создано» — только о том, что в 1С действительно сохранилось. */
const create = (
  conn: Connection,
  what: string,
  set: string,
  payload: Row,
  confirm: boolean,
  notes: string[],
): Promise<CallToolResult> =>
  createdAndChecked(conn, what, set, payload, () =>
    createCore(conn, set, payload, confirm, notes, () => undefined),
  );

// ─── Физлицо ───

const personShape = {
  birthDate: z.string().optional().describe("Дата рождения, YYYY-MM-DD"),
  sex: z.enum(["male", "female"]).optional().describe("Пол"),
  inn: z.string().optional().describe("ИНН, 12 цифр"),
  snils: z.string().optional().describe("СНИЛС, 11 цифр"),
  phone: z.string().optional().describe("Мобильный телефон"),
  email: z.string().optional().describe("Электронная почта"),
  registrationAddress: z.string().optional().describe("Адрес по прописке одной строкой"),
  residenceAddress: z.string().optional().describe("Адрес места проживания одной строкой"),
};
interface PersonInput {
  fullName?: string | undefined;
  birthDate?: string | undefined;
  sex?: "male" | "female" | undefined;
  inn?: string | undefined;
  snils?: string | undefined;
  phone?: string | undefined;
  email?: string | undefined;
  registrationAddress?: string | undefined;
  residenceAddress?: string | undefined;
}

/** «Фамилия Имя Отчество» по частям; больше трёх слов или одно — не делим: угадать границу нельзя. */
function nameParts(fullName: string): Row {
  const [last, first, middle, ...rest] = fullName.split(" ");
  if (!first || rest.length) return {};
  return { Фамилия: last, Имя: first, Отчество: middle ?? "" };
}

async function personFields(conn: Connection, a: PersonInput, except: string | undefined): Promise<Row> {
  const inn = text(a.inn);
  const snils = text(a.snils);
  const bad = [inn && innError(inn, 12), snils && snilsError(snils)].filter(Boolean);
  if (bad.length) refuse(bad.join("; "));
  const props = await propsOf(conn, PERSONS);
  const formatted = snils && snilsFormat(snils);
  // Состав полей у конфигураций разный (в УТ нет ИНН и СНИЛС физлица): названное пользователем не отбрасывается молча.
  const absent = (
    [
      ["inn", "ИНН", inn],
      ["snils", "СтраховойНомерПФР", snils],
      ["birthDate", "ДатаРождения", a.birthDate],
      ["sex", "Пол", a.sex],
    ] as const
  ).filter(([, field, value]) => value && !props.has(field));
  if (absent.length)
    refuse(
      `В карточке физлица этой базы нет полей: ${absent.map(([arg, field]) => `${arg} (${field})`).join(", ")}. Уберите эти аргументы`,
    );
  if (inn || formatted) {
    const rows = await find(
      conn,
      PERSONS,
      or(
        inn && cmp("ИНН", "eq", odataString(inn)),
        formatted && cmp("СтраховойНомерПФР", "eq", odataString(formatted)),
      ),
      props.has("ИНН") ? ["ИНН"] : [],
    );
    const twin = rows.find((r) => r["DeletionMark"] !== true && low(r["Ref_Key"]) !== except);
    if (twin) {
      const by = inn && String(twin["ИНН"]).trim() === inn ? `ИНН ${inn}` : `СНИЛС ${formatted}`;
      refuse(
        `Физлицо с тем же ${by} уже есть: «${String(twin["Description"])}» (${String(twin["Ref_Key"])}). Используйте его`,
      );
    }
  }
  const fullName = text(a.fullName)?.replace(/\s+/g, " ");
  const contacts = await contactRows(conn, PERSONS, PERSON_CONTACTS, a);
  const fields: Row = {
    ...(fullName ? { Description: fullName, ФИО: fullName, ...nameParts(fullName) } : {}),
    ...(a.birthDate ? { ДатаРождения: `${a.birthDate}T00:00:00` } : {}),
    ...(a.sex ? { Пол: a.sex === "male" ? "Мужской" : "Женский" } : {}),
    ...(inn ? { ИНН: inn } : {}),
    ...(formatted ? { СтраховойНомерПФР: formatted } : {}),
    ...(contacts.length ? { КонтактнаяИнформация: contacts } : {}),
  };
  return Object.fromEntries(Object.entries(fields).filter(([k]) => props.has(k)));
}

async function createPerson(
  conn: Connection,
  a: PersonInput & { fullName: string; confirm: boolean },
): Promise<CallToolResult> {
  await requireEntity(conn, [PERSONS], "Справочник «Физические лица»");
  const own = await ownRef(conn, a.confirm);
  const fields = await personFields(conn, a, own);
  const props = await propsOf(conn, PERSONS);
  const notes: string[] = [];
  if (!a.confirm) {
    const name = String(fields["Description"]);
    const twins = (
      await find(conn, PERSONS, cmp("Description", "eq", odataString(name)), props.has("ИНН") ? ["ИНН"] : [])
    ).filter((r) => r["DeletionMark"] !== true);
    if (twins.length)
      notes.push(
        `ВНИМАНИЕ: физлицо с таким ФИО уже есть: ${twins
          .map(
            (r) =>
              `${String(r["Ref_Key"])}${r["ИНН"] ? `, ИНН ${String(r["ИНН"])}` : props.has("ИНН") ? ", без ИНН" : ""}`,
          )
          .join("; ")}. Уточните у пользователя, не тот же ли это человек.`,
      );
    if (props.has("Фамилия") && !fields["Фамилия"])
      notes.push("ФИО не из двух-трёх слов: фамилию, имя и отчество по отдельности проверьте в 1С.");
  }
  const payload = { ...(props.has("IsFolder") ? { IsFolder: false } : {}), ...fields };
  return create(conn, "физлицо", PERSONS, payload, a.confirm, notes);
}

async function updatePerson(
  conn: Connection,
  a: PersonInput & { ref: string; confirm: boolean },
): Promise<CallToolResult> {
  await requireEntity(conn, [PERSONS], "Справочник «Физические лица»");
  const ref = refGuid(a.ref);
  const fields = await personFields(conn, a, low(ref));
  if (!Object.keys(fields).length) refuse("Не задано ни одного поля для изменения");
  const notes: string[] = [];
  if (fields["КонтактнаяИнформация"]) {
    const current = await conn.client.getEntity<ODataEntity>(`${PERSONS}(${odataGuid(ref)})?$format=json`);
    const rows = current["КонтактнаяИнформация"];
    if (!Array.isArray(rows)) refuse("Не удалось прочитать прежние контакты физлица");
    fields["КонтактнаяИнформация"] = mergeContacts(rows as Row[], fields["КонтактнаяИнформация"] as Row[]);
    notes.push("Заменяются контакты только переданных видов, остальные остаются.");
  }
  const whole = fields["ФИО"] && !fields["Фамилия"] && (await propsOf(conn, PERSONS)).has("Фамилия");
  if (whole) {
    const now = await conn.client.getEntity<ODataEntity>(
      `${PERSONS}(${odataGuid(ref)})${buildQuery({ select: ["Фамилия", "Имя", "Отчество"] })}`,
    );
    const parts = [now["Фамилия"], now["Имя"], now["Отчество"]].filter(Boolean).join(" ");
    if (parts && parts !== fields["ФИО"])
      notes.push(
        `ВНИМАНИЕ: новое ФИО не из двух-трёх слов, на части его не разделить. По отдельности осталось прежнее: «${parts}». ` +
          "Поля Фамилия, Имя, Отчество меняет write.entity.update_entity.",
      );
  }
  const result = await patchOrPreview(conn, PERSONS, ref, fields, a.confirm, notes);
  const sent = fields["КонтактнаяИнформация"] as Row[] | undefined;
  if (!a.confirm || result.isError || !sent) return result;
  return withContent(
    result,
    await withContactsCheck(conn, PERSONS, ref, sent, result.structuredContent as Row),
  );
}

// ─── Склад, касса, вид номенклатуры ───

/** Склад и касса устроены так только в УТ, КА и ERP; в Бухгалтерии и Рознице — иначе. */
async function requireTradeField(
  conn: Connection,
  set: string,
  field: string,
  what: string,
): Promise<Set<string>> {
  const elsewhere = `${what}: создание поддержано в Управлении торговлей 11, КА 2 и ERP 2. Здесь заведите элемент в 1С`;
  if (!(await tradeBase(conn))) refuse(elsewhere);
  await requireEntity(conn, [set], what);
  const props = await propsOf(conn, set);
  if (!props.has(field)) refuse(elsewhere);
  return props;
}

async function createWarehouse(
  conn: Connection,
  a: {
    name: string;
    type: "wholesale" | "retail";
    retailPriceKind?: string | undefined;
    parentRef?: string | undefined;
    departmentRef?: string | undefined;
    confirm: boolean;
  },
): Promise<CallToolResult> {
  const props = await requireTradeField(conn, WAREHOUSES, "ТипСклада", "Справочник «Склады»");
  const twin = await nameTwin(conn, WAREHOUSES, a.name, a.confirm);
  if (twin) refuse(`Склад «${a.name}» уже есть (${String(twin["Ref_Key"])})`);
  if (a.type === "retail" && !a.retailPriceKind)
    refuse("Розничному магазину нужен вид розничных цен: укажите retailPriceKind");
  if (a.type === "wholesale" && a.retailPriceKind) refuse("retailPriceKind — только для розничного магазина");
  const price = a.retailPriceKind
    ? await resolveCatalogItem(conn, ["Catalog_ВидыЦен"], "Вид цен", a.retailPriceKind)
    : undefined;
  return create(
    conn,
    "склад",
    WAREHOUSES,
    {
      Description: a.name,
      ...(props.has("IsFolder") ? { IsFolder: false } : {}),
      ТипСклада: a.type === "retail" ? "РозничныйМагазин" : "ОптовыйСклад",
      ...(price ? { РозничныйВидЦены_Key: price.ref } : {}),
      ...(a.parentRef ? { Parent_Key: refGuid(a.parentRef) } : {}),
      ...(a.departmentRef ? { Подразделение_Key: refGuid(a.departmentRef) } : {}),
    },
    a.confirm,
    [
      "Склад без ордерной схемы и адресного хранения: их включают в карточке склада в 1С.",
      ...(price ? [`Вид розничных цен: «${price.name}».`] : []),
    ],
  );
}

async function createCashDesk(
  conn: Connection,
  a: {
    organization: string;
    name: string;
    currency?: string | undefined;
    departmentRef?: string | undefined;
    requirePaymentRequests: boolean;
    confirm: boolean;
  },
): Promise<CallToolResult> {
  await requireTradeField(conn, CASH_DESKS, "РазрешитьПлатежиБезУказанияЗаявок", "Справочник «Кассы»");
  const org = await resolveOrganization(conn, a.organization);
  const twin = await nameTwin(conn, CASH_DESKS, a.name, a.confirm, org.ref);
  if (twin) refuse(`Касса «${a.name}» у организации «${org.name}» уже есть (${String(twin["Ref_Key"])})`);
  const currency = a.currency
    ? (await resolveCatalogItem(conn, CATALOGS.currencies, "Справочник «Валюты»", a.currency)).ref
    : await resolveDefaultCurrency(conn, true);
  if (!currency) refuse("Рубль (код 643) в справочнике валют не найден: укажите currency");
  return create(
    conn,
    "касса",
    CASH_DESKS,
    {
      Description: a.name,
      Owner_Key: org.ref,
      ВалютаДенежныхСредств_Key: currency,
      РазрешитьПлатежиБезУказанияЗаявок: !a.requirePaymentRequests,
      ...(a.departmentRef ? { Подразделение_Key: refGuid(a.departmentRef) } : {}),
    },
    a.confirm,
    [`Организация: «${org.name}». Это касса предприятия, а не касса ККМ.`],
  );
}

const KIND_TYPES = { goods: "Товар", service: "Услуга", work: "Работа" } as const;

async function createItemKind(
  conn: Connection,
  a: {
    name: string;
    type: keyof typeof KIND_TYPES;
    unit?: string | undefined;
    vatRate?: string | undefined;
    financialGroup?: string | undefined;
    parentRef?: string | undefined;
    confirm: boolean;
  },
): Promise<CallToolResult> {
  const props = await requireTradeField(conn, KINDS, "ТипНоменклатуры", "Справочник «Виды номенклатуры»");
  await requireEntity(conn, [UNITS], "Справочник «Упаковки и единицы измерения»");
  const twin = await nameTwin(conn, KINDS, a.name, a.confirm);
  if (twin) refuse(`Вид номенклатуры «${a.name}» уже есть (${String(twin["Ref_Key"])})`);
  const notes: string[] = [];
  const unit = await resolveUnit(conn, "Catalog_Номенклатура", a.unit ?? "796", notes);
  if (typeof unit === "string") throw new InputError(unit);
  const rate = await vatRateFor(conn, a.vatRate, await previewDay(conn));
  if (typeof rate === "string") throw new InputError(rate);
  const group = a.financialGroup
    ? await resolveCatalogItem(conn, [GROUPS], "Группа финансового учёта", a.financialGroup)
    : undefined;
  notes.push(
    `Единица «${String(unit["Description"])}», ставка НДС «${String(rate["Description"])}», без характеристик и серий.`,
  );
  if (!group && props.has("ГруппаФинансовогоУчета_Key"))
    notes.push(
      "Группа финансового учёта не указана: по ней 1С выбирает счета учёта. Если в базе ведётся бухучёт, передайте financialGroup.",
    );
  const payload: Row = {
    Description: a.name,
    IsFolder: false,
    ...(a.parentRef ? { Parent_Key: refGuid(a.parentRef) } : {}),
    ТипНоменклатуры: KIND_TYPES[a.type],
    ИспользованиеХарактеристик: "НеИспользовать",
    ВариантОформленияПродажи: "РеализацияТоваровУслуг",
    ЕдиницаИзмерения_Key: String(unit["Ref_Key"]),
    СтавкаНДС_Key: String(rate["Ref_Key"]),
    ...(group ? { ГруппаФинансовогоУчета_Key: group.ref } : {}),
  };
  return create(
    conn,
    "вид номенклатуры",
    KINDS,
    Object.fromEntries(Object.entries(payload).filter(([k]) => props.has(k))),
    a.confirm,
    notes,
  );
}

const nameField = z.string().trim().min(1).describe("Наименование");
const parentField = z.string().optional().describe("Ref_Key группы, в которую положить");

export function registerSetupCatalogTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.catalog.create_person",
    {
      title: "Создать физическое лицо",
      _meta: traits({ write: "create", secondStep: true }),
      description:
        "Заводит физлицо: для ИП, руководителя, подотчётного лица. Обязательно только ФИО, остальное берите у " +
        "пользователя и не придумывайте. Тот же ИНН или СНИЛС — отказ, то же ФИО — предупреждение. Приём на работу так " +
        "не оформить. По умолчанию предпросмотр (dry-run); создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        fullName: z.string().trim().min(1).describe("Фамилия Имя Отчество"),
        ...personShape,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ...a }) => guard("write.catalog.create_person", () => createPerson(ctx.db(database), a)),
  );

  server.registerTool(
    "write.catalog.update_person",
    {
      title: "Изменить физическое лицо",
      _meta: traits({ write: "edit", destructive: true, idempotent: true }),
      description:
        "Меняет ФИО, дату рождения, пол, ИНН, СНИЛС и контакты физлица; непереданное не трогает, контакт заменяется " +
        "только того же вида. По умолчанию предпросмотр; применение — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        ref: z.string().describe("Ref_Key физлица (read.schema.read_catalog, Catalog_ФизическиеЛица)"),
        fullName: z.string().optional().describe("Фамилия Имя Отчество"),
        ...personShape,
        confirm: confirmField,
      }),
      outputSchema: patchResultSchema,
    },
    ({ database, ...a }) => guard("write.catalog.update_person", () => updatePerson(ctx.db(database), a)),
  );

  server.registerTool(
    "write.catalog.create_warehouse",
    {
      title: "Создать склад (УТ 11, КА 2, ERP 2)",
      _meta: traits({ write: "create", secondStep: true }),
      description:
        "Заводит оптовый склад или розничный магазин. Есть ли он уже — read.catalog.list_warehouses. По умолчанию " +
        "предпросмотр; создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        name: nameField,
        type: z
          .enum(["wholesale", "retail"])
          .default("wholesale")
          .describe("wholesale — оптовый склад, retail — розничный магазин"),
        retailPriceKind: z
          .string()
          .optional()
          .describe("Магазин, обязательно: вид цен (название или Ref_Key)"),
        parentRef: parentField,
        departmentRef: z.string().optional().describe("Ref_Key подразделения"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ...a }) =>
      guard("write.catalog.create_warehouse", () => createWarehouse(ctx.db(database), a)),
  );

  server.registerTool(
    "write.catalog.create_cash_desk",
    {
      title: "Создать кассу организации (УТ 11, КА 2, ERP 2)",
      _meta: traits({ write: "create", secondStep: true }),
      description:
        "Заводит кассу предприятия для приходных и расходных ордеров; кассу ККМ так не создать. По умолчанию " +
        "предпросмотр; создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        organization: z.string().min(1).describe("Организация: наименование, ИНН или Ref_Key"),
        name: nameField,
        currency: z.string().optional().describe("Валюта: код или название; по умолчанию рубль"),
        departmentRef: z.string().optional().describe("Ref_Key подразделения"),
        requirePaymentRequests: z
          .boolean()
          .default(false)
          .describe("true — выдача из кассы только по заявкам на расходование"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ...a }) =>
      guard("write.catalog.create_cash_desk", () => createCashDesk(ctx.db(database), a)),
  );

  server.registerTool(
    "write.catalog.create_nomenclature_kind",
    {
      title: "Создать вид номенклатуры (УТ 11, КА 2, ERP 2)",
      _meta: traits({ write: "create", secondStep: true }),
      description:
        "Заводит вид номенклатуры — без него не создать ни товара, ни услуги (write.catalog.create_nomenclature, kind). " +
        "Вид простой: без характеристик, серий и маркировки, их настраивают в 1С. По умолчанию предпросмотр; создание — " +
        "при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        name: nameField,
        type: z.enum(["goods", "service", "work"]).describe("goods — товар, service — услуга, work — работа"),
        unit: z.string().optional().describe("Единица измерения: название, код или Ref_Key; по умолчанию шт"),
        vatRate: z.string().optional().describe("Ставка НДС: название или Ref_Key; по умолчанию основная"),
        financialGroup: z
          .string()
          .optional()
          .describe("Группа финансового учёта номенклатуры: название или Ref_Key"),
        parentRef: parentField,
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ...a }) =>
      guard("write.catalog.create_nomenclature_kind", () => createItemKind(ctx.db(database), a)),
  );
}
