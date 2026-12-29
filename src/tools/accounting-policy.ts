import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { ServerContext } from "../context.js";
import { readAccountingPolicy } from "../odata/accounting-policy.js";
import { readGroupAccounts } from "../odata/item-group-accounts.js";
import { listOrganizations, resolveOrganization } from "../odata/orgs.js";
import { accountingPolicyResultSchema, itemGroupAccountsResultSchema } from "../schemas/output.js";
import { databaseField, guard, ok, organizationField } from "./_shared.js";
import { localDate } from "./local-date.js";

const asOfField = z
  .string()
  .regex(/^\d{4}-\d{2}-\d{2}$/, "Дата в формате YYYY-MM-DD")
  .optional()
  .describe("На какую дату; без параметра — сегодня (YYYY-MM-DD)");

export function registerAccountingPolicyTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.accounting.get_accounting_policy",
    {
      title: "Учётная политика и налоги",
      description:
        "Учётная политика и налоговые настройки организаций на дату (КА 2, ERP 2): режим налогообложения (taxRegime — как в " +
        "карточке организации), объект и ставка УСН, НДС и НДС при УСН, налог на прибыль, ПБУ 18/02, метод оценки запасов, " +
        "учёт выпуска по плановой стоимости. У каждого раздела status: set — задано, from — с какой даты; not_set — записей " +
        "нет; not_read — регистр закрыт в OData или нет прав, это НЕ «не задано». Без organization — все организации. " +
        "Только чтение, меняют настройки в 1С. В Бухгалтерии и Управлении торговлей этих регистров нет: там режим " +
        "налогообложения — в get_organization_card.",
      inputSchema: z.object({ database: databaseField, organization: organizationField, asOf: asOfField }),
      outputSchema: accountingPolicyResultSchema,
    },
    ({ database, organization, asOf }) =>
      guard("read.accounting.get_accounting_policy", async () => {
        const conn = ctx.db(database);
        const orgs = organization
          ? [await resolveOrganization(conn, organization)]
          : await listOrganizations(conn);
        const date = asOf ?? localDate(new Date());
        return ok({ database: conn.cfg.name, asOf: date, ...(await readAccountingPolicy(conn, orgs, date)) });
      }),
  );

  server.registerTool(
    "read.accounting.get_item_group_accounts",
    {
      title: "Счета групп финансового учёта",
      description:
        "Какие счета учёта заданы группам финансового учёта номенклатуры (КА 2, ERP 2) и у каких групп их нет " +
        "(withoutAccounts). Счёт бывает общим и уточнённым — для организации (organization) или места: склада, " +
        "подразделения (place). accountKind — вид счёта, как в 1С (НаСкладе и др.). Без счёта документ не отразится в " +
        "регламентированном учёте. group — часть названия или Ref_Key группы. Только чтение. Счета номенклатуры " +
        "Бухгалтерии устроены иначе — здесь их нет.",
      inputSchema: z.object({
        database: databaseField,
        group: z.string().trim().min(1).optional().describe("Группа: часть названия или Ref_Key"),
        organization: organizationField,
        asOf: asOfField,
      }),
      outputSchema: itemGroupAccountsResultSchema,
    },
    ({ database, group, organization, asOf }) =>
      guard("read.accounting.get_item_group_accounts", async () => {
        const conn = ctx.db(database);
        const orgRef = organization ? (await resolveOrganization(conn, organization)).ref : undefined;
        const date = asOf ?? localDate(new Date());
        return ok({
          database: conn.cfg.name,
          asOf: date,
          ...(await readGroupAccounts(conn, { asOf: date, group, orgRef })),
        });
      }),
  );
}
