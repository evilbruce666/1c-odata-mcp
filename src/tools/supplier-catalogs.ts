import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { readByRefs as readRefs } from "../odata/accounting.js";
import { tradeWithoutAccounting, unfRetail, withoutAccounting } from "../odata/configuration.js";
import { requireEntity } from "../odata/publication.js";
import { and, buildQuery, odataGuid, odataString } from "../odata/query.js";
import { createResultSchema } from "../schemas/output.js";
import { databaseField, fail, guard } from "./_shared.js";
import { findCountry } from "./receipt-line.js";
import { confirmField, createCore } from "./write.js";

/**
 * Справочники для поступления от поставщика: номер ГТД и характеристика номенклатуры. Каждый — отдельной записью
 * («один вызов — один объект»), в строку поступления они попадают ссылкой (create_purchase: customsDeclaration,
 * characteristicRef).
 *
 * Номер ГТД (живые базы, 17.12.2026): Розница и Бухгалтерия из одного кода «рег. номер/№ товара» сами заполняют
 * регистрационный номер (Розница — ещё код таможни, порядковый номер, номер товара, дату принятия); в УТ 1С выделяет
 * номер товара, а регистрационный номер оставляет пустым — его задаёт коннектор; страна происхождения в УТ — у
 * элемента, в Рознице и Бухгалтерии — в строке документа.
 *
 * Характеристика: Розница и УНФ — владелец номенклатура (составное поле), у позиции должен быть включён учёт по
 * характеристикам; в Бухгалтерии характеристик нет; в УТ справочник в тестовой базе не опубликован — пока отказ.
 */

const GTD_SET = "Catalog_НомераГТД";
const CHAR_SET = "Catalog_ХарактеристикиНоменклатуры";
/**
 * Номер декларации: код таможни / дата / порядковый номер [/ номер товара]. Части не сужаются по формату: в
 * порядковом номере бывает буква («10005030/060625/В501446» — 23% номеров 2025 года в копии УТ, ревью 17.12.2026).
 */
const GTD_RE = /^([^/\s]+\/[^/\s]+\/[^/\s]+)(?:\/([^/\s]+))?$/;

const guid = (s: string): string => s.trim().replace(/[{}']/g, "").toLowerCase();

type Config = "unf" | "trade" | "accounting";
async function configOf(conn: Connection): Promise<Config> {
  if (await unfRetail(conn)) return "unf";
  if ((await withoutAccounting(conn)) && (await tradeWithoutAccounting(conn))) return "trade";
  return "accounting";
}

export interface CustomsDeclarationInput {
  number: string;
  country?: string | undefined;
  comment?: string | undefined;
}

export async function createCustomsDeclaration(
  conn: Connection,
  input: CustomsDeclarationInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const n = input.number.trim();
  const m = GTD_RE.exec(n);
  if (!m)
    return fail(
      `«${input.number}» — не номер декларации: нужен вид «10702070/171226/0000001» или с номером товара ` +
        "«10702070/171226/0000001/001». Ничего не записано.",
    );
  const [, reg, item] = m as unknown as [string, string, string | undefined];
  const config = await configOf(conn);
  if (input.country && config !== "trade")
    return fail(
      "Страна происхождения в Рознице и Бухгалтерии задаётся в строке поступления (country в create_purchase), " +
        "а не у номера ГТД: уберите country. Ничего не записано.",
    );
  if (input.comment && config === "trade")
    return fail("У номера ГТД в Управлении торговлей комментария нет: уберите comment. Ничего не записано.");
  await requireEntity(conn, [GTD_SET], "Справочник «Номера ГТД»");
  // Двойник: тот же номер уже заведён (код в УТ дополнен пробелами — сравниваем без них).
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${GTD_SET}${buildQuery({
      filter: and(
        "DeletionMark eq false",
        `(РегистрационныйНомер eq ${odataString(reg)} or Code eq ${odataString(n)})`,
      ),
      select: ["Ref_Key", "Code"],
      top: 50,
    })}`,
  );
  const twin = value.find((v) => String(v["Code"]).trim() === n);
  if (twin)
    return fail(
      `Номер ГТД «${n}» уже есть в справочнике (${String(twin["Ref_Key"])}): укажите его в строке поступления ` +
        "(customsDeclaration). Ничего не записано.",
    );
  let payload: Record<string, unknown>;
  if (config === "trade") {
    const country = input.country ? await findCountry(conn, input.country) : undefined;
    if (country && typeof country !== "string") return fail(`${country.refusal}. Ничего не записано.`);
    payload = {
      Code: n,
      РегистрационныйНомер: reg,
      ...(item ? { ПорядковыйНомерТовара: item } : {}),
      ТипНомераГТД: "НомерГТД",
      ...(country ? { СтранаПроисхождения_Key: country } : {}),
    };
  } else
    payload = {
      Code: n,
      ...(input.comment ? { [config === "unf" ? "Описание" : "Комментарий"]: input.comment } : {}),
    };
  return createCore(conn, GTD_SET, payload, confirm, [
    config === "trade"
      ? `Регистрационный номер ${reg}${item ? `, номер товара ${item}` : ""}${input.country ? "" : "; страна происхождения не задана — укажите country, если товар импортный"}.`
      : "Регистрационный номер и номер товара 1С выделяет из кода сама; страна происхождения — в строке поступления.",
    "В строку поступления номер попадает параметром customsDeclaration (write.purchase.create_purchase).",
  ]);
}

export interface CharacteristicInput {
  nomenclatureRef: string;
  name: string;
  article?: string | undefined;
}

export async function createCharacteristic(
  conn: Connection,
  input: CharacteristicInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const config = await configOf(conn);
  if (config === "accounting")
    return fail(
      "В Бухгалтерии характеристик номенклатуры нет: размер или цвет заводят отдельной позицией номенклатуры " +
        "(write.catalog.create_nomenclature). Ничего не записано.",
    );
  if (config === "trade")
    return fail(
      "В Управлении торговлей характеристики коннектор пока не создаёт: там они привязаны к виду номенклатуры, и " +
        "запись не проверена на живой базе. Заведите характеристику в 1С. Ничего не записано.",
    );
  await requireEntity(conn, [CHAR_SET], "Справочник «Характеристики номенклатуры»");
  const name = input.name.trim();
  const ref = guid(input.nomenclatureRef);
  const found = await readRefs(
    conn,
    "Catalog_Номенклатура",
    [ref],
    ["Ref_Key", "Description", "IsFolder", "DeletionMark", "ТипНоменклатуры", "ИспользоватьХарактеристики"],
  );
  const item = [...found].find(([k]) => k.toLowerCase() === ref)?.[1];
  if (!item || item["IsFolder"] === true || item["DeletionMark"] === true)
    return fail(
      `Номенклатура ${input.nomenclatureRef} не найдена, помечена на удаление или это группа. Ничего не записано.`,
    );
  if (item["ИспользоватьХарактеристики"] !== true)
    return fail(
      `У «${String(item["Description"])}» учёт по характеристикам выключен: включите его — write.entity.update_entity ` +
        `с entitySet Catalog_Номенклатура и fields {"ИспользоватьХарактеристики": true}, — затем создайте характеристику. ` +
        "Ничего не записано.",
    );
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${CHAR_SET}${buildQuery({
      filter: and(
        `Owner eq cast(${odataGuid(ref)}, 'Catalog_Номенклатура')`,
        "DeletionMark eq false",
        `Description eq ${odataString(name)}`,
      ),
      select: ["Ref_Key", "Description"],
      top: 1,
    })}`,
  );
  if (value.length)
    return fail(
      `У «${String(item["Description"])}» уже есть характеристика «${name}» (${String(value[0]!["Ref_Key"])}): ` +
        "укажите её в строке поступления (characteristicRef). Ничего не записано.",
    );
  return createCore(
    conn,
    CHAR_SET,
    {
      Description: name,
      Owner: String(item["Ref_Key"]),
      Owner_Type: "StandardODATA.Catalog_Номенклатура",
      ...(input.article?.trim() ? { Артикул: input.article.trim() } : {}),
    },
    confirm,
    [
      `Характеристика «${name}» позиции «${String(item["Description"])}». В строку поступления она попадает ` +
        "параметром characteristicRef (write.purchase.create_purchase).",
    ],
  );
}

export function registerSupplierCatalogTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.catalog.create_customs_declaration",
    {
      title: "Создать номер ГТД",
      description:
        "Заводит номер таможенной декларации в справочнике «Номера ГТД» — для строки поступления импортного товара " +
        "(write.purchase.create_purchase, параметр customsDeclaration). number — «10702070/171226/0000001» или с " +
        "номером товара «…/001». Тот же номер уже есть — отказ со ссылкой на него. Розница и Бухгалтерия: " +
        "регистрационный номер и номер товара 1С выделяет сама, страна — в строке поступления (country здесь — отказ). " +
        "Управление торговлей: страна происхождения — у номера (country), комментария нет. По умолчанию предпросмотр " +
        "(dry-run); создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        number: z.string().trim().min(1).describe("Номер декларации, «рег. номер» или «рег. номер/№ товара»"),
        country: z
          .string()
          .trim()
          .min(1)
          .optional()
          .describe("Управление торговлей: страна происхождения — код (156) или название"),
        comment: z.string().trim().max(500).optional().describe("Розница и Бухгалтерия: комментарий"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.catalog.create_customs_declaration", async () =>
        createCustomsDeclaration(ctx.db(a.database), a, a.confirm),
      ),
  );

  server.registerTool(
    "write.catalog.create_characteristic",
    {
      title: "Создать характеристику номенклатуры",
      description:
        "Розница и УНФ: заводит характеристику позиции (размер, цвет) — для строки поступления " +
        "(write.purchase.create_purchase, параметр characteristicRef). У позиции должен быть включён учёт по " +
        "характеристикам; выключен — отказ с подсказкой, как включить. Такая характеристика у позиции уже есть — " +
        "отказ со ссылкой на неё. В Бухгалтерии характеристик нет — отказ; в Управлении торговлей пока отказ. " +
        "По умолчанию предпросмотр (dry-run); создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        nomenclatureRef: z.string().trim().min(1).describe("Ref_Key номенклатуры-владельца"),
        name: z
          .string()
          .trim()
          .min(1)
          .max(150)
          .describe("Наименование характеристики, напр. «42» или «Красный»"),
        article: z.string().trim().max(50).optional().describe("Артикул характеристики"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.catalog.create_characteristic", async () =>
        createCharacteristic(ctx.db(a.database), a, a.confirm),
      ),
  );
}
