import { loanContractsOf } from "./loans.js";
import { noteUnknownRef } from "../odata/known-ref.js";
import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import { callPageStart } from "../odata/call-context.js";
import type { Connection, ServerContext } from "../context.js";
import { ok, fail, guard, withTruncationNote, databaseField, organizationField } from "./_shared.js";
import { fetchAll } from "../odata/pagination.js";
import { and, cmp, contains, odataGuid, odataString, or, buildQuery } from "../odata/query.js";
import {
  CATALOGS,
  COUNTERPARTY_FIELDS as CF,
  DOC_FIELDS,
  DOCUMENTS,
  resolveEntity,
} from "../config/mapping.js";
import { resolveOrganization } from "../odata/orgs.js";
import { requireEntity } from "../odata/publication.js";
import type { Counterparty, DocumentSummary } from "../types/domain.js";
import type { ODataEntity } from "../types/odata.js";
import {
  truncatedList,
  counterpartySchema,
  contractSchema,
  counterpartyHistoryResultSchema,
} from "../schemas/output.js";
import { GUID_RE } from "../odata/accounting.js";
import { namesBySet } from "./document-names.js";

function toCounterparty(r: ODataEntity): Counterparty {
  return {
    ref: String(r[CF.ref] ?? ""),
    name: String(r[CF.name] ?? ""),
    code: r[CF.code] ? String(r[CF.code]) : undefined,
    inn: r[CF.inn] ? String(r[CF.inn]) : undefined,
    kpp: r[CF.kpp] ? String(r[CF.kpp]) : undefined,
    fullName: r[CF.fullName] ? String(r[CF.fullName]) : undefined,
    isFolder: typeof r[CF.isFolder] === "boolean" ? (r[CF.isFolder] as boolean) : undefined,
    parentRef: typeof r.Parent_Key === "string" ? r.Parent_Key : undefined,
    dataVersion: typeof r.DataVersion === "string" ? r.DataVersion : undefined,
    deletionMark: typeof r.DeletionMark === "boolean" ? r.DeletionMark : undefined,
  };
}

/**
 * Вид договора БП (ВидДоговора) и УТ (ТипДоговора, те же значения — сверено на копии УТ 11.5 15.12.2026) → роль
 * контрагента. Неизвестный вид — как есть (не угадываем).
 */
const CONTRACT_ROLES: Record<string, string> = {
  СПокупателем: "покупатель",
  СПоставщиком: "поставщик",
  СКомитентом: "комитент",
  СКомиссионером: "комиссионер",
  СКомитентомНаЗакупку: "комитент на закупку",
  СКомиссионеромНаЗакупку: "комиссионер на закупку",
  СФакторинговойКомпанией: "факторинговая компания",
  СЛизингодателем: "лизингодатель",
  СТранспортнойКомпанией: "транспортная компания",
  ЗаемПолученный: "займодавец",
  Прочее: "прочее",
};

/**
 * Роли контрагентов по видам их договоров — признака «покупатель/поставщик» в справочнике
 * контрагентов БП нет. Договоры, помеченные на удаление, не учитываются.
 */
export async function counterpartyRoles(
  conn: Connection,
  refs: readonly string[],
): Promise<Map<string, { roles: string[]; contracts: number }>> {
  const out = new Map<string, { roles: string[]; contracts: number }>();
  const set = resolveEntity(CATALOGS.contracts, await conn.available());
  if (!set || refs.length === 0) return out;
  // В БП договор подчинён контрагенту (Owner_Key, ВидДоговора), в УТ — ссылка Контрагент_Key и ТипДоговора
  // с теми же значениями, в Рознице и УНФ — составное Owner и ВидДоговора. Поля берутся из схемы: запрос
  // несуществующего поля 1С отвергает целиком.
  const fields = await fieldsOf(conn, set);
  const owner = CONTRACT_OWNER_FIELDS.find((f) => fields.has(f));
  const kindField = ["ВидДоговора", "ТипДоговора"].find((f) => fields.has(f));
  if (!owner) return out;
  const BATCH = 20;
  for (let i = 0; i < refs.length; i += BATCH) {
    const batch = refs.slice(i, i + BATCH);
    const filter = and(or(...batch.map((k) => ownerCondition(owner, k))), cmp("DeletionMark", "eq", "false"));
    const { rows } = await fetchAll(
      conn.client,
      set,
      { filter, select: [owner, ...(kindField ? [kindField] : [])] },
      conn.behavior.pageSize,
      conn.behavior.maxRows,
    );
    for (const row of rows) {
      const ownerRef = String(row[owner] ?? "");
      const kind = kindField ? String(row[kindField] ?? "") : "";
      const cur = out.get(ownerRef) ?? { roles: [], contracts: 0 };
      cur.contracts += 1;
      const role = kind ? (CONTRACT_ROLES[kind] ?? kind) : undefined;
      if (role && !cur.roles.includes(role)) cur.roles.push(role);
      out.set(ownerRef, cur);
    }
  }
  return out;
}

/**
 * Поле владельца договора и условие «договор этого контрагента»: в БП — Owner_Key, в УТ — Контрагент_Key, в Рознице и
 * УНФ — составное Owner (+ Owner_Type), отбор через cast.
 */
const CONTRACT_OWNER_FIELDS = ["Owner_Key", "Контрагент_Key", "Owner"] as const;
function ownerCondition(owner: string, ref: string): string {
  return owner === "Owner"
    ? `Owner eq cast(${odataGuid(ref)}, '${CATALOGS.counterparties[0]}')`
    : cmp(owner, "eq", odataGuid(ref));
}

/** Поля объекта по схеме базы. */
async function fieldsOf(conn: Connection, set: string): Promise<Set<string>> {
  return new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
}

const counterpartySet = (conn: Connection): Promise<string> =>
  requireEntity(conn, CATALOGS.counterparties, "Справочник «Контрагенты»");

export function registerCounterpartyTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.counterparty.find_counterparty",
    {
      title: "Поиск контрагента",
      description:
        "Ищет контрагентов по части названия или по ИНН; subjectKind=group ищет группы в том же справочнике, all — оба вида. По умолчанию только контрагенты. Возвращает Parent_Key как parentRef и DataVersion как dataVersion для безопасного изменения группы. Возвращает список совпадений " +
        "с Ref_Key (используйте его в get_counterparty и истории взаиморасчётов), полным наименованием " +
        "и ролями по видам договоров (roles: покупатель, поставщик, комитент…; contracts — число договоров) — " +
        "помогает выбрать из однофамильцев. " +
        "Своё юрлицо здесь не ищите: оно задаётся параметром organization (read.system.list_organizations). " +
        "Пример: «найди контрагента Ромашка» или «контрагент с ИНН 7701234567».",
      inputSchema: z.object({
        database: databaseField,
        query: z.string().min(1).describe("Часть названия или ИНН контрагента"),
        subjectKind: z.enum(["counterparty", "group", "all"]).default("counterparty"),
        limit: z.number().int().positive().max(100).default(20).describe("Сколько вернуть"),
      }),
      outputSchema: truncatedList(counterpartySchema),
    },
    ({ database, query, limit, subjectKind = "counterparty" }) =>
      guard("read.counterparty.find_counterparty", async () => {
        const conn = ctx.db(database);
        const set = await counterpartySet(conn);
        // В УТ у контрагентов нет кода и групп (группы — у партнёров): запрос этих полей 1С отвергает целиком.
        const fields = await fieldsOf(conn, set);
        const hierarchical = fields.has(CF.isFolder);
        if (subjectKind === "group" && !hierarchical) {
          return fail(
            "В этой базе справочник контрагентов без групп (в Управлении торговлей группы ведутся у партнёров).",
            "refused",
          );
        }
        const isInn = /^\d{10,12}$/.test(query.trim());
        const filter = and(
          isInn ? cmp(CF.inn, "eq", odataString(query.trim())) : contains(CF.name, query),
          subjectKind === "all" || !hierarchical
            ? undefined
            : cmp(CF.isFolder, "eq", subjectKind === "group" ? "true" : "false"),
        );

        // На одну строку больше предела: иначе ровно cap строк выглядели бы как неполный ответ.
        const cap = Math.min(limit, conn.behavior.maxRows);
        const { rows: fetched } = await fetchAll(
          conn.client,
          set,
          {
            filter,
            select: [
              CF.ref,
              CF.name,
              CF.code,
              CF.inn,
              CF.kpp,
              CF.fullName,
              CF.isFolder,
              "Parent_Key",
              "DataVersion",
              "DeletionMark",
            ].filter((f) => fields.has(f)),
          },
          conn.behavior.pageSize,
          cap + 1,
        );
        const truncated = fetched.length > cap;
        const rows = fetched.slice(0, cap);

        const found = rows
          .map(toCounterparty)
          .filter(
            (c) => subjectKind === "all" || (subjectKind === "group" ? c.isFolder === true : !c.isFolder),
          );
        const roles = await counterpartyRoles(
          conn,
          // Строки до начала страницы обёртка отбросит: роли для них у 1С не запрашиваем.
          found
            .slice(callPageStart())
            .filter((c) => !c.isFolder)
            .map((c) => c.ref),
        );
        const items = found.map((c) => {
          const r = roles.get(c.ref);
          return { ...c, roles: r?.roles ?? [], contracts: r?.contracts ?? 0 };
        });
        return ok(withTruncationNote(items, truncated, cap));
      }),
  );

  server.registerTool(
    "read.counterparty.list_contracts",
    {
      title: "Договоры контрагента",
      description:
        "Договоры контрагента: номер, дата, вид (с покупателем, с поставщиком…), организация, валюта " +
        "взаиморасчётов, срок действия, закрыт ли. Ref_Key договора передавайте в contractRef инструментов записи. " +
        "Ref_Key контрагента — из find_counterparty. Помеченные на удаление — только с includeDeleted. " +
        "Договоры кредитов, займов и депозитов УТ, КА и ERP — в loanContracts: это другой справочник. " +
        "Пример: «какие договоры у Ромашки», «договор поставки с ООО Вектор».",
      inputSchema: z.object({
        database: databaseField,
        counterpartyRef: z.string().describe("Ref_Key контрагента (GUID) из find_counterparty"),
        organization: organizationField.describe(
          "Только договоры этой организации (название, ИНН или Ref_Key). Не задано — договоры всех организаций.",
        ),
        includeDeleted: z.boolean().default(false).describe("Показать и помеченные на удаление"),
        limit: z.number().int().positive().max(200).default(50).describe("Сколько вернуть"),
      }),
      outputSchema: truncatedList(contractSchema),
    },
    ({ database, counterpartyRef, organization, includeDeleted = false, limit }) =>
      guard("read.counterparty.list_contracts", async () => {
        const conn = ctx.db(database);
        const set = await requireEntity(conn, CATALOGS.contracts, "Справочник «Договоры контрагентов»");
        const fields = await fieldsOf(conn, set);
        // БП: договор подчинён контрагенту (Owner_Key), вид — ВидДоговора, «закрыт» — флаг. УТ: ссылка
        // Контрагент_Key, ТипДоговора, Статус, партнёр. Розница и УНФ: составное Owner, НомерДоговора, ДатаДоговора,
        // ВалютаРасчетов_Key, «закрыт» — Недействителен. Поля берутся из схемы: несуществующее 1С отвергает целиком.
        const has = (f: string) => fields.has(f);
        const owner = CONTRACT_OWNER_FIELDS.find(has);
        if (!owner) return fail("В справочнике договоров нет ссылки на контрагента.", "refused");
        const ref = counterpartyRef.trim().replace(/^\{|\}$/g, "");
        if (!GUID_RE.test(ref))
          return fail("counterpartyRef — Ref_Key контрагента (GUID) из find_counterparty.", "refused");
        const orgKey = organization ? (await resolveOrganization(conn, organization)).ref : undefined;
        const kindField = ["ВидДоговора", "ТипДоговора"].find(has);
        const validTo = ["СрокДействия", "ДатаОкончанияДействия"].find(has);
        const numberField = ["Номер", "НомерДоговора"].find(has);
        const dateField = ["Дата", "ДатаДоговора"].find(has);
        const currencyField = ["ВалютаВзаиморасчетов_Key", "ВалютаРасчетов_Key"].find(has);
        const closedField = ["ДоговорЗакрыт", "Недействителен"].find(has);
        const filter = and(
          ownerCondition(owner, ref),
          orgKey && has("Организация_Key") ? cmp("Организация_Key", "eq", odataGuid(orgKey)) : undefined,
          includeDeleted ? undefined : cmp("DeletionMark", "eq", "false"),
          has("IsFolder") ? cmp("IsFolder", "eq", "false") : undefined,
        );
        const cap = Math.min(limit, conn.behavior.maxRows);
        const { rows: fetched } = await fetchAll(
          conn.client,
          set,
          {
            filter,
            select: [
              "Ref_Key",
              "Description",
              "Организация_Key",
              "Партнер_Key",
              "Статус",
              "DeletionMark",
              ...[kindField, validTo, numberField, dateField, currencyField, closedField].filter(
                (f): f is string => !!f,
              ),
            ].filter(has),
            ...(dateField ? { orderby: `${dateField} desc` } : {}),
          },
          conn.behavior.pageSize,
          cap + 1,
        );
        const loans = await loanContractsOf(conn, ref, { orgKey, includeDeleted });
        if (!fetched.length && !loans.length) await noteUnknownRef(conn, "counterparty", ref);
        const truncated = fetched.length > cap;
        const rows = fetched.slice(0, cap);
        const refOf = (v: unknown) =>
          typeof v === "string" && GUID_RE.test(v) && !/^0{8}-/.test(v) ? v : undefined;
        const dateOf = (v: unknown) =>
          typeof v === "string" && v && !v.startsWith("0001-") ? v.slice(0, 10) : undefined;
        const ORGS = CATALOGS.organizations[0];
        const CUR = CATALOGS.currencies[0];
        const names = await namesBySet(
          conn,
          new Map([
            [ORGS, new Set(rows.map((r) => refOf(r["Организация_Key"])).filter((x): x is string => !!x))],
            [
              CUR,
              new Set(
                rows.map((r) => refOf(currencyField && r[currencyField])).filter((x): x is string => !!x),
              ),
            ],
          ]),
        );
        const nameOf = (set: string, v: unknown) => {
          const r = refOf(v);
          return r ? names.get(`${set}|${r.toLowerCase()}`) : undefined;
        };
        const items = rows.map((r) => {
          const kind = kindField ? String(r[kindField] ?? "") : "";
          const status = typeof r["Статус"] === "string" && r["Статус"] ? r["Статус"] : undefined;
          const closedFlag = closedField ? r[closedField] : undefined;
          const closed =
            typeof closedFlag === "boolean" ? closedFlag : status ? status === "Закрыт" : undefined;
          return {
            ref: String(r["Ref_Key"] ?? ""),
            name: String(r["Description"] ?? ""),
            number:
              numberField && typeof r[numberField] === "string" && r[numberField]
                ? r[numberField]
                : undefined,
            date: dateField ? dateOf(r[dateField]) : undefined,
            kind: kind || undefined,
            role: kind ? (CONTRACT_ROLES[kind] ?? undefined) : undefined,
            organization: nameOf(ORGS, r["Организация_Key"]),
            organizationRef: refOf(r["Организация_Key"]),
            currency: currencyField ? nameOf(CUR, r[currencyField]) : undefined,
            currencyRef: currencyField ? refOf(r[currencyField]) : undefined,
            partnerRef: refOf(r["Партнер_Key"]),
            validTo: validTo ? dateOf(r[validTo]) : undefined,
            status,
            closed,
            deletionMark: r["DeletionMark"] === true ? true : undefined,
          };
        });
        return ok({
          ...withTruncationNote(items, truncated, cap),
          ...(loans.length ? { loanContracts: loans } : {}),
        });
      }),
  );

  server.registerTool(
    "read.counterparty.get_counterparty",
    {
      title: "Карточка контрагента",
      description:
        "Возвращает полную карточку контрагента по его Ref_Key: реквизиты (ИНН/КПП), " +
        "наименования, код. Ref_Key берётся из find_counterparty.",
      inputSchema: z.object({
        database: databaseField,
        ref: z.string().describe("Ref_Key контрагента (GUID)"),
      }),
      outputSchema: counterpartySchema,
    },
    ({ database, ref }) =>
      guard("read.counterparty.get_counterparty", async () => {
        const conn = ctx.db(database);
        const set = await counterpartySet(conn);
        const path = `${set}(guid'${ref.replace(/[{}']/g, "")}')${buildQuery({})}`;
        const entity = await conn.client.getEntity(path);
        return ok(toCounterparty(entity));
      }),
  );

  /**
   * Розница и УНФ: накладные многооперационные — в историю клиента идёт только продажа покупателю, поставщика — только
   * поступление от поставщика (возвраты и комиссия, как и в Бухгалтерии, сюда не входят). В БП и УТ этих документов нет.
   */
  const UNF_HISTORY = {
    customer: ["Document_РасходнаяНакладная", "Document_СчетНаОплату"],
    supplier: ["Document_ПриходнаяНакладная"],
    operations: {
      Document_РасходнаяНакладная: "ПродажаПокупателю",
      Document_ПриходнаяНакладная: "ПоступлениеОтПоставщика",
    } as Readonly<Record<string, string>>,
  } as const;

  const historyInput = {
    database: databaseField,
    organization: organizationField,
    ref: z.string().describe("Ref_Key контрагента"),
    from: z.string().optional().describe("Дата начала периода (YYYY-MM-DD)"),
    to: z.string().optional().describe("Дата конца периода (YYYY-MM-DD)"),
    limit: z.number().int().positive().max(500).default(100).describe("Сколько документов вернуть"),
  };

  async function history(
    conn: Connection,
    docKeys: readonly string[],
    ref: string,
    orgKey: string | undefined,
    from: string | undefined,
    to: string | undefined,
    limit: number,
    operations: Readonly<Record<string, string>> = {},
  ): Promise<{ docs: DocumentSummary[]; truncated: boolean; usedSets: string[] }> {
    const available = await conn.available();
    const guid = odataGuid(ref);
    const docs: DocumentSummary[] = [];
    const usedSets: string[] = [];
    let truncated = false;

    for (const key of docKeys) {
      const set = resolveEntity([key], available);
      if (!set) continue;
      usedSets.push(set);
      const filter = and(
        cmp(DOC_FIELDS.counterparty, "eq", guid),
        orgKey ? cmp(DOC_FIELDS.organization, "eq", odataGuid(orgKey)) : undefined,
        from ? cmp(DOC_FIELDS.date, "ge", `datetime'${from}T00:00:00'`) : undefined,
        to ? cmp(DOC_FIELDS.date, "le", `datetime'${to}T23:59:59'`) : undefined,
        operations[set] ? cmp("ВидОперации", "eq", odataString(operations[set])) : undefined,
      );
      const { rows, truncated: t } = await fetchAll(
        conn.client,
        set,
        { filter, orderby: `${DOC_FIELDS.date} desc` },
        conn.behavior.pageSize,
        limit,
      );
      truncated ||= t;
      for (const r of rows) {
        docs.push({
          ref: String(r[DOC_FIELDS.ref] ?? ""),
          type: set,
          entitySet: set,
          number: r[DOC_FIELDS.number] ? String(r[DOC_FIELDS.number]) : undefined,
          date: r[DOC_FIELDS.date] ? String(r[DOC_FIELDS.date]) : undefined,
          posted: typeof r[DOC_FIELDS.posted] === "boolean" ? (r[DOC_FIELDS.posted] as boolean) : undefined,
          deletionMark:
            typeof r[DOC_FIELDS.deletionMark] === "boolean"
              ? (r[DOC_FIELDS.deletionMark] as boolean)
              : undefined,
          amount: typeof r[DOC_FIELDS.amount] === "number" ? (r[DOC_FIELDS.amount] as number) : undefined,
        });
      }
    }
    docs.sort((a, b) => (b.date ?? "").localeCompare(a.date ?? ""));
    return { docs: docs.slice(0, limit), truncated, usedSets };
  }

  async function orgKeyOf(conn: Connection, organization?: string): Promise<string | undefined> {
    return organization ? (await resolveOrganization(conn, organization)).ref : undefined;
  }

  server.registerTool(
    "read.counterparty.get_customer_history",
    {
      title: "История по покупателю",
      description:
        "Документы реализации и счета по контрагенту-покупателю за период. " +
        "Показывает, что и на какие суммы продавали клиенту. Ref_Key — из find_counterparty." +
        " " +
        "Без from/to — за всё время, новые первыми, по всем организациям, если organization не задан; в списке есть и непроведённые (posted=false), и помеченные на удаление (deletionMark=true): в суммы их включать нельзя. Это список документов; суммы по клиентам и месяцам — get_sales_breakdown, по товарам и марже — get_sales_report.",
      inputSchema: z.object(historyInput),
      outputSchema: counterpartyHistoryResultSchema,
    },
    ({ database, organization, ref, from, to, limit }) =>
      guard("read.counterparty.get_customer_history", async () => {
        const conn = ctx.db(database);
        const orgKey = await orgKeyOf(conn, organization);
        const r = await history(
          conn,
          [...DOCUMENTS.sales, ...DOCUMENTS.customerInvoice, ...UNF_HISTORY.customer],
          ref,
          orgKey,
          from,
          to,
          limit,
          UNF_HISTORY.operations,
        );
        if (r.usedSets.length === 0) {
          return fail("Документы продаж не опубликованы в OData. Добавьте их в «Состав OData».");
        }
        if (!r.docs.length) await noteUnknownRef(conn, "counterparty", ref);
        return ok({
          counterparty: ref,
          period: { from, to },
          ...withTruncationNote(r.docs, r.truncated, limit),
        });
      }),
  );

  server.registerTool(
    "read.counterparty.get_supplier_history",
    {
      title: "История по поставщику",
      description:
        "Документы поступления по контрагенту-поставщику за период. " +
        "Показывает закупки у поставщика. Ref_Key — из find_counterparty." +
        " " +
        "Без from/to — за всё время, новые первыми, по всем организациям, если organization не задан; в списке есть и непроведённые (posted=false), и помеченные на удаление (deletionMark=true): в суммы их включать нельзя. Суммы и рейтинг поставщиков — get_purchases_breakdown, в УТ по товарам — get_purchases_report.",
      inputSchema: z.object(historyInput),
      outputSchema: counterpartyHistoryResultSchema,
    },
    ({ database, organization, ref, from, to, limit }) =>
      guard("read.counterparty.get_supplier_history", async () => {
        const conn = ctx.db(database);
        const orgKey = await orgKeyOf(conn, organization);
        const r = await history(
          conn,
          [...DOCUMENTS.purchases, ...UNF_HISTORY.supplier],
          ref,
          orgKey,
          from,
          to,
          limit,
          UNF_HISTORY.operations,
        );
        if (r.usedSets.length === 0) {
          return fail("Документы поступлений не опубликованы в OData. Добавьте их в «Состав OData».");
        }
        if (!r.docs.length) await noteUnknownRef(conn, "counterparty", ref);
        return ok({
          counterparty: ref,
          period: { from, to },
          ...withTruncationNote(r.docs, r.truncated, limit),
        });
      }),
  );
}
