import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import { InputError } from "../errors.js";
import { resolveOrganization } from "../odata/orgs.js";
import { FILTER_OPERATORS, readCatalogRows, readRegisterRows } from "../odata/register-rows.js";
import { readCatalogResultSchema, readRegisterResultSchema } from "../schemas/output.js";
import {
  databaseField,
  fitToChars,
  guard,
  offsetField,
  ok,
  organizationField,
  pageOf,
  renderJson,
  snapshotField,
  snapshotFields,
} from "./_shared.js";
import { compactDocument } from "./document-names.js";

const NOT_TOTALS =
  "Это строки регистра, а не итоги: в движениях бывают сторно и корректировки, не складывайте их самостоятельно.";

const day = z.string().regex(/^\d{4}-\d{2}-\d{2}$/, "Дата в формате YYYY-MM-DD");

const filtersField = z
  .array(
    z.object({
      field: z.string().describe("Имя поля"),
      op: z.enum(FILTER_OPERATORS).describe("Сравнение; contains — подстрока в строковом поле"),
      value: z.union([z.string(), z.number(), z.boolean()]).describe("Значение"),
      type: z.string().optional().describe("Для ссылки в составном поле — её тип, напр. Catalog_Контрагенты"),
    }),
  )
  .max(10)
  .optional()
  .describe("Отборы, все одновременно");

export function registerReadRegisterTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "read.schema.read_register",
    {
      title: "Строки регистра",
      description:
        "Строки любого опубликованного регистра 1С (сведений, накопления, бухгалтерии) — только когда нет " +
        "профильного инструмента: долги, остатки, деньги, проводки, налоги и цены берите ими, они учитывают " +
        "сторно и особенности учёта. Сначала list_entities (class=informationRegister и т. п.) и describe_entity: " +
        "select обязателен, имена полей — из схемы. Возвращает строки, а не итоги: сами их не складывайте. У " +
        "регистра с регистратором читается таблица записей «…_RecordType» (её имя — в register). Даты в filters — " +
        "«2026-03-31» (весь день) или «2026-03-31T00:00:00»; ссылка составного поля — с type. Двоичные данные " +
        "и поля с «пароль», «секрет», «токен» в имени не читаются. Права — у пользователя 1С. Если truncated без nextOffset — прочитана часть: сузьте " +
        "отбор.",
      inputSchema: z.object({
        database: databaseField,
        register: z.string().describe("Имя регистра, напр. InformationRegister_КурсыВалют"),
        select: z.array(z.string()).min(1).max(30).describe("Поля, которые вернуть (из describe_entity)"),
        filters: filtersField,
        organization: organizationField,
        from: day.optional().describe("С даты по полю Period"),
        to: day.optional().describe("По дату по полю Period"),
        orderBy: z
          .string()
          .optional()
          .describe("Поле сортировки; без него порядок — по значениям выбранных полей"),
        descending: z.boolean().optional().describe("true — по убыванию orderBy (напр. последние записи)"),
        compact: z
          .boolean()
          .optional()
          .describe("true — без пустых значений, с названиями рядом со ссылками, где их можно определить"),
        limit: z.number().int().positive().max(500).default(100).describe("Сколько строк вернуть"),
        offset: offsetField,
        snapshot: snapshotField,
      }),
      outputSchema: readRegisterResultSchema,
    },
    ({ database, organization, compact, limit, offset, snapshot, ...request }) =>
      guard("read.schema.read_register", async () => {
        const conn = ctx.db(database);
        const orgRef = organization ? (await resolveOrganization(conn, organization)).ref : undefined;
        const found = await readRegisterRows(conn, { ...request, orgRef });
        return rowsPage(conn, found, { register: found.register }, NOT_TOTALS, {
          compact,
          limit,
          offset,
          snapshot,
          ordered: !!request.orderBy,
        });
      }),
  );

  server.registerTool(
    "read.schema.read_catalog",
    {
      title: "Элементы справочника",
      description:
        "Элементы любого опубликованного справочника 1С — когда нет профильного инструмента: контрагентов ищет " +
        "find_counterparty, товары — list_items, склады — list_warehouses, пользователей — list_users, договоры — " +
        "list_contracts, свою организацию показывает get_organization_card. Пригодится для физлиц, касс, видов " +
        "номенклатуры, статей, подразделений. Имена полей — из describe_entity, select обязателен. Помеченные на удаление " +
        "скрыты. Табличные части, двоичные данные и поля с «пароль», «секрет», «токен» в имени не читаются. В карточках " +
        "людей — персональные данные: запрашивайте только нужные поля. Права — у пользователя 1С.",
      inputSchema: z.object({
        database: databaseField,
        catalog: z.string().describe("Имя справочника, напр. Catalog_Кассы"),
        select: z.array(z.string()).min(1).max(30).describe("Поля, которые вернуть (из describe_entity)"),
        filters: filtersField,
        includeDeleted: z.boolean().optional().describe("true — вместе с помеченными на удаление"),
        orderBy: z.string().optional().describe("Поле сортировки; без него — по значениям выбранных полей"),
        descending: z.boolean().optional().describe("true — по убыванию orderBy"),
        compact: z
          .boolean()
          .optional()
          .describe("true — без пустых значений, с названиями рядом со ссылками, где их можно определить"),
        limit: z.number().int().positive().max(500).default(100).describe("Сколько элементов вернуть"),
        offset: offsetField,
        snapshot: snapshotField,
      }),
      outputSchema: readCatalogResultSchema,
    },
    ({ database, compact, limit, offset, snapshot, ...request }) =>
      guard("read.schema.read_catalog", async () => {
        const conn = ctx.db(database);
        const found = await readCatalogRows(conn, request);
        return rowsPage(
          conn,
          found,
          { catalog: found.catalog },
          found.deletedHidden ? "Помеченные на удаление не показаны (includeDeleted)." : "",
          { compact, limit, offset, snapshot, ordered: !!request.orderBy },
        );
      }),
  );
}

/** Страница строк: метка выборки, продолжение, заметка о пределе. */
async function rowsPage(
  conn: Connection,
  found: { rows: Array<Record<string, unknown>>; capped: boolean; limit: number },
  source: Record<string, string>,
  tail: string,
  o: {
    compact: boolean | undefined;
    limit: number;
    offset: number;
    snapshot: string | undefined;
    ordered: boolean;
  },
) {
  // matched — прочитано строк под отбором; при capped их в 1С больше.
  const head = { database: conn.cfg.name, ...source, matched: found.rows.length };
  // Метка — по всей выборке: изменилась любая строка, а не только их число.
  const changes = snapshotFields({ head, rows: found.rows }, o.snapshot);
  if (found.capped && o.offset > 0)
    throw new InputError(
      `Под отбором больше ${found.limit} строк, продолжения нет: сузьте отбор и читайте с offset=0.`,
    );
  let items: Array<Record<string, unknown>>;
  let page: Record<string, unknown>;
  let note: string | undefined;
  if (found.capped) {
    // Какие строки вошли в выборку, 1С не обещает: следующая страница могла бы потерять или повторить их.
    items = fitToChars(found.rows.slice(0, o.limit), renderJson(head).length);
    page = { offset: 0, returned: items.length, truncated: true };
    note =
      `Под отбором больше ${found.limit} строк: показаны ${items.length}, продолжения нет. ` +
      (o.ordered ? "Это первые по orderBy. " : "Это произвольная часть. ") +
      "Сузьте отбор.";
  } else ({ items, page, note } = pageOf(found.rows, { offset: o.offset, limit: o.limit, head }));
  const shown = o.compact
    ? ((await compactDocument(conn, { rows: items })) as { rows?: Array<Record<string, unknown>> }).rows
    : items;
  return ok({
    ...head,
    ...page,
    ...changes.fields,
    note: [changes.note, note, tail].filter(Boolean).join(" "),
    rows: shown ?? [],
  });
}
