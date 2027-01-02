import { traits } from "./traits.js";
import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { readByRefs as readRefs } from "../odata/accounting.js";
import { unfRetail } from "../odata/configuration.js";
import { EMPTY_REF } from "../odata/pricing.js";
import { requireEntity } from "../odata/publication.js";
import { odataGuid } from "../odata/query.js";
import { createResultSchema } from "../schemas/output.js";
import { databaseField, fail, guard, organizationField } from "./_shared.js";
import {
  NO_CHARACTERISTICS_BP,
  NO_CHARACTERISTICS_RETAIL,
  characteristicField,
  characteristicNotes,
  characteristicOf,
  characteristicsSavedNote,
  lineItemFields,
  namesCharacteristic,
} from "./characteristic.js";
import { tradeSalesSet } from "./trade-sales.js";
import {
  confirmField,
  createCore,
  docDate,
  goodsAccounts,
  resolveOrgRef,
  resolveWarehouse,
  findCatalogObject,
} from "./write-core.js";

/**
 * Комплектация и разукомплектация: из комплектующих собирается комплект (и обратно) на одном складе.
 * - Бухгалтерия 3.0 — «Комплектация номенклатуры» (вид «Комплектация» / «Разукомплектация»), комплект в шапке,
 *   комплектующие — «Комплектующие»; счета учёта — как у поступления (регистр счетов номенклатуры). Образец формы —
 *   живая ip, 17.12.2026: «НДС в стоимости товаров: не изменять», доля стоимости 0.
 * - Розница 3.0 и УНФ — «Комплектация запасов» (вид «Сборка» / «Разборка»), комплектующие — «Запасы». Склад
 *   материалов 1С без формы ставит основной — передаётся явно тот же склад (живая rtl: иначе «Не удалось провести»).
 * - Управление торговлей — «Сборка товаров» (статус, виды запасов, аналитика учёта): пока отказ.
 */

const GUID_RE = /^\{?[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}\}?$/i;
const componentsField = z
  .array(
    z.object({
      nomenclatureRef: z.string().trim().min(1).describe("Ref_Key комплектующего"),
      quantity: z.number().positive().describe("Количество на весь комплект (на quantity комплектов)"),
      characteristicRef: z
        .string()
        .trim()
        .regex(GUID_RE, "Ref_Key (GUID)")
        .optional()
        .describe("Управление торговлей, КА, ERP: Ref_Key характеристики комплектующего"),
    }),
  )
  .min(1)
  .max(200)
  .describe("Комплектующие");

const guid = (s: string): string => s.trim().replace(/[{}']/g, "").toLowerCase();

async function readByRefs(conn: Connection, set: string, refs: string[], select: string[]) {
  const found = await readRefs(conn, set, refs, select);
  return new Map([...found].map(([k, v]) => [k.toLowerCase(), v]));
}

interface AssemblyInput {
  organization?: string | undefined;
  warehouse?: string | undefined;
  kitRef: string;
  quantity: number;
  kitCharacteristicRef?: string | undefined;
  components: Array<{ nomenclatureRef: string; quantity: number; characteristicRef?: string | undefined }>;
  disassembly: boolean;
  date?: string | undefined;
  comment?: string | undefined;
}

/** Комплект и комплектующие: есть, не группы, не услуги; комплект не входит в свои комплектующие. */
async function checkItems(
  conn: Connection,
  set: string,
  input: AssemblyInput,
  typeField: string | undefined,
  goodsValue: unknown,
  extra: readonly string[] = [],
): Promise<Map<string, ODataEntity> | string> {
  const refs = [...new Set([input.kitRef, ...input.components.map((c) => c.nomenclatureRef)].map(guid))];
  if (input.components.some((c) => guid(c.nomenclatureRef) === guid(input.kitRef)))
    return "Комплект не может быть своим комплектующим. Ничего не записано.";
  const items = await readByRefs(conn, set, refs, [
    "Ref_Key",
    "Description",
    "IsFolder",
    "DeletionMark",
    ...(typeField ? [typeField] : []),
    ...(typeField === "ТипНоменклатуры" ? ["ЕдиницаИзмерения_Key"] : []),
    ...extra.filter((f) => f !== "Ref_Key" && f !== "Description"),
  ]);
  const bad = refs.filter((r) => {
    const i = items.get(r);
    return (
      !i || i["IsFolder"] === true || i["DeletionMark"] === true || (typeField && i[typeField] !== goodsValue)
    );
  });
  if (bad.length)
    return `Не товар (услуга, группа), не найдено или помечено на удаление: ${bad.join(", ")} — комплектуются только запасы. Ничего не записано.`;
  return items;
}

async function createUnfAssembly(
  conn: Connection,
  input: AssemblyInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const set = await requireEntity(conn, ["Document_КомплектацияЗапасов"], "Документ «Комплектация запасов»");
  const org = (await resolveOrgRef(conn, input.organization)).toLowerCase();
  if (!input.warehouse?.trim())
    return fail(
      "Укажите warehouse — склад, где собирается комплект (read.catalog.list_warehouses). Ничего не записано.",
    );
  const w = /^[0-9a-f-]{36}$/i.test(guid(input.warehouse))
    ? (
        await readByRefs(
          conn,
          "Catalog_СтруктурныеЕдиницы",
          [guid(input.warehouse)],
          ["Ref_Key", "Description", "ТипСтруктурнойЕдиницы"],
        )
      ).get(guid(input.warehouse))
    : await findCatalogObject(conn, "Catalog_СтруктурныеЕдиницы", input.warehouse.trim(), "Склад", false, [
        "ТипСтруктурнойЕдиницы",
      ]);
  if (!w || w["ТипСтруктурнойЕдиницы"] === "Подразделение")
    return fail(`Склад «${input.warehouse}» не найден или это подразделение. Ничего не записано.`);
  const items = await checkItems(conn, "Catalog_Номенклатура", input, "ТипНоменклатуры", "Запас");
  if (typeof items === "string") return fail(items);
  const unit = (ref: string) => {
    const u = String(items.get(guid(ref))?.["ЕдиницаИзмерения_Key"] ?? "");
    return u && u !== EMPTY_REF
      ? { ЕдиницаИзмерения: u, ЕдиницаИзмерения_Type: "StandardODATA.Catalog_КлассификаторЕдиницИзмерения" }
      : {};
  };
  const warehouse = String(w["Ref_Key"]);
  const payload = {
    Date: await docDate(conn, input.date),
    ВидОперации: input.disassembly ? "Разборка" : "Сборка",
    Организация_Key: org,
    СтруктурнаяЕдиница_Key: warehouse,
    СтруктурнаяЕдиницаМатериалы_Key: warehouse,
    Номенклатура_Key: guid(input.kitRef),
    Количество: input.quantity,
    ...unit(input.kitRef),
    ...(input.comment ? { Комментарий: input.comment } : {}),
    Запасы: input.components.map((c, i) => ({
      LineNumber: String(i + 1),
      Номенклатура_Key: guid(c.nomenclatureRef),
      Количество: c.quantity,
      СтруктурнаяЕдиница_Key: warehouse,
      ...unit(c.nomenclatureRef),
    })),
  };
  return createCore(conn, set, payload, confirm, [
    `${input.disassembly ? "Разборка" : "Сборка"} на складе «${String(w["Description"])}»: комплектующие ` +
      `${input.disassembly ? "приходуются" : "списываются"} с него же. Документ создаётся непроведённым — провести: ` +
      "write.document.post_document; не хватит остатка — 1С откажет в проведении (get_warehouse_stock).",
  ]);
}

async function createBpAssembly(
  conn: Connection,
  input: AssemblyInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const set = await requireEntity(
    conn,
    ["Document_КомплектацияНоменклатуры"],
    "Документ «Комплектация номенклатуры»",
  );
  const org = await resolveOrgRef(conn, input.organization);
  const warehouseKey = await resolveWarehouse(conn, input.warehouse);
  if (!warehouseKey)
    return fail("Укажите warehouse — склад комплектации: в базе их несколько. Ничего не записано.");
  const items = await checkItems(conn, "Catalog_Номенклатура", input, "Услуга", false);
  if (typeof items === "string") return fail(items);
  // Счета учёта — по регистру счетов номенклатуры, как у поступления на этот склад.
  const lines = [input.kitRef, ...input.components.map((c) => c.nomenclatureRef)].map((ref) => ({
    nomenclatureRef: guid(ref),
    quantity: 1,
    price: 0,
    vatRate: "БезНДС",
  }));
  const { lineAccountsFor } = await goodsAccounts(conn, org, lines, "purchase", undefined, warehouseKey);
  const account = (i: number) => lineAccountsFor(lines[i]!)["СчетУчета_Key"];
  const payload = Object.fromEntries(
    Object.entries({
      Date: await docDate(conn, input.date),
      ВидОперации: input.disassembly ? "Разукомплектация" : "Комплектация",
      Организация_Key: org,
      Склад_Key: warehouseKey,
      Номенклатура_Key: guid(input.kitRef),
      Количество: input.quantity,
      СчетУчета_Key: account(0),
      НДСвСтоимостиТоваров: "НеИзменять",
      Комментарий: input.comment,
      Комплектующие: input.components.map((c, i) =>
        Object.fromEntries(
          Object.entries({
            LineNumber: i + 1,
            Номенклатура_Key: guid(c.nomenclatureRef),
            Количество: c.quantity,
            ДоляСтоимости: 0,
            СчетУчета_Key: account(i + 1),
          }).filter(([, v]) => v !== undefined),
        ),
      ),
    }).filter(([, v]) => v !== undefined),
  );
  return createCore(conn, set, payload, confirm, [
    `${input.disassembly ? "Разукомплектация" : "Комплектация"}: счета учёта — по регистру счетов номенклатуры; ` +
      "документ создаётся непроведённым — провести: write.document.post_document.",
  ]);
}

const TRADE_SET = "Document_СборкаТоваров";
const TRADE_ACTIVITY = "СборкаПодДеятельность";

/**
 * Управление торговлей — «Сборка товаров» (копия рабочей базы, 17.12.2026: 230 проведённых сборок, ни одной разборки
 * — разборка пока отказ). Хозяйственная операция «Сборка товаров», статус «Собрано», комплект в шапке, комплектующие —
 * «Товары». Виды запасов и аналитику учёта 1С заполняет при проведении. Налогообложение НДС («Сборка под
 * деятельность») у организации одно — из её последней проведённой сборки; нет такой — пусто, с заметкой.
 */
async function createTradeAssembly(
  conn: Connection,
  input: AssemblyInput,
  confirm: boolean,
): Promise<CallToolResult> {
  if (input.disassembly)
    return fail(
      "Разборку в Управлении торговлей коннектор пока не создаёт: в проверочной базе нет ни одной проведённой " +
        "разборки, по которой сверить документ. Оформите её в 1С. Ничего не записано.",
    );
  const set = await requireEntity(conn, [TRADE_SET], "Документ «Сборка товаров»");
  const org = await resolveOrgRef(conn, input.organization);
  const warehouseKey = await resolveWarehouse(conn, input.warehouse);
  if (!warehouseKey)
    return fail("Укажите warehouse — склад сборки: в базе их несколько. Ничего не записано.");
  // Учёт по характеристикам — из тех же карточек: второго чтения номенклатуры нет.
  const items = await checkItems(
    conn,
    "Catalog_Номенклатура",
    input,
    "ТипНоменклатуры",
    "Товар",
    await lineItemFields(conn),
  );
  if (typeof items === "string") return fail(items);
  const characteristics = await characteristicNotes(
    conn,
    set,
    [{ nomenclatureRef: input.kitRef, characteristicRef: input.kitCharacteristicRef }, ...input.components],
    items,
  );
  const props = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
  let activity: string | undefined;
  let activityNote: string;
  if (props.has(TRADE_ACTIVITY)) {
    const last = (
      await conn.client.getCollection<ODataEntity>(
        `${set}?$format=json&$top=1&$orderby=Date desc&$select=Number,Date,${TRADE_ACTIVITY}` +
          `&$filter=Организация_Key eq ${odataGuid(guid(org))} and Posted eq true and DeletionMark eq false`,
      )
    ).value[0];
    activity = last?.[TRADE_ACTIVITY] ? String(last[TRADE_ACTIVITY]) : undefined;
    activityNote = activity
      ? `Налогообложение НДС «${activity}» — как в последней проведённой сборке организации № ${String(last!["Number"])}.`
      : "Налогообложение НДС сборки не заполнено: у организации нет проведённых сборок, откуда его взять. Проверьте документ в 1С.";
  } else activityNote = "Налогообложение НДС сборки в этой схеме не опубликовано — не заполняется.";
  const payload = Object.fromEntries(
    Object.entries({
      Date: await docDate(conn, input.date),
      Posted: false,
      ХозяйственнаяОперация: "СборкаТоваров",
      Статус: "СобраноРазобрано",
      Организация_Key: org,
      Склад_Key: warehouseKey,
      Номенклатура_Key: guid(input.kitRef),
      ...characteristicField(input.kitCharacteristicRef),
      Количество: input.quantity,
      КоличествоУпаковок: input.quantity,
      ...(activity ? { [TRADE_ACTIVITY]: activity } : {}),
      Комментарий: input.comment,
      Товары: input.components.map((c, i) => ({
        LineNumber: i + 1,
        Номенклатура_Key: guid(c.nomenclatureRef),
        ...characteristicField(c.characteristicRef),
        Количество: c.quantity,
        КоличествоУпаковок: c.quantity,
      })),
    }).filter(([, v]) => v !== undefined),
  );
  const kitCharacteristic = guid(input.kitCharacteristicRef ?? "");
  return createCore(
    conn,
    set,
    payload,
    confirm,
    [
      activityNote,
      ...characteristics,
      "Виды запасов и аналитику учёта 1С заполняет при проведении; серии коннектор в сборку не пишет. Документ " +
        "создаётся непроведённым — провести: write.document.post_document.",
    ],
    (created) =>
      [
        kitCharacteristic && characteristicOf(created) !== kitCharacteristic
          ? "1С не сохранила характеристику комплекта. Проверьте документ в 1С, прежде чем проводить."
          : "",
        characteristicsSavedNote(payload["Товары"] as Array<Record<string, unknown>>, created) ?? "",
      ]
        .filter(Boolean)
        .join(" ") || undefined,
  );
}

/** Сверка сборки УТ: комплект пришёл, комплектующие ушли — «Товары на складах» (В наличии) с нужным знаком. */
export async function verifyTradeAssemblyMovements(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  if (entitySet !== TRADE_SET || (await unfRetail(conn))) return undefined;
  const id = guid(ref);
  const register = "AccumulationRegister_ТоварыНаСкладах";
  const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(guid'${id}')?$format=json`);
  let rows: ODataEntity[] = [];
  try {
    const s = await conn.client.getEntity<ODataEntity>(
      `${register}(Recorder='${id}', Recorder_Type='StandardODATA.${entitySet}')?$format=json`,
    );
    rows = ((s["RecordSet"] as ODataEntity[] | undefined) ?? []).filter((r) => r["Active"] !== false);
  } catch (e) {
    if (!(e instanceof Error && /404|not_found|не найден/i.test(e.message))) throw e;
  }
  const qty = (n: unknown) => Math.round(Number(n ?? 0) * 1000);
  const mismatches: string[] = [];
  if (!post) {
    if (rows.length)
      mismatches.push(`после отмены проведения в ${register} осталось записей: ${rows.length}`);
  } else {
    const want = new Map<string, number>();
    // Комплект и деталь — разные характеристики одного товара: без неё в ключе приход и расход сложились бы.
    const key = (r: ODataEntity) =>
      [String(r["Номенклатура_Key"]).toLowerCase(), characteristicOf(r)].filter(Boolean).join(" ");
    const add = (r: ODataEntity, n: number) => {
      const k = key(r);
      want.set(k, (want.get(k) ?? 0) + n);
    };
    add(doc, qty(doc["Количество"]));
    for (const l of (doc["Товары"] as ODataEntity[] | undefined) ?? []) add(l, -qty(l["Количество"]));
    const got = new Map<string, number>();
    for (const r of rows) {
      const k = key(r);
      got.set(k, (got.get(k) ?? 0) + (r["RecordType"] === "Receipt" ? 1 : -1) * qty(r["ВНаличии"]));
    }
    for (const [k, n] of want) {
      if ((got.get(k) ?? 0) !== n)
        mismatches.push(`${k}: в регистре ${(got.get(k) ?? 0) / 1000}, в документе ${n / 1000}`);
      got.delete(k);
    }
    for (const [k, n] of got) if (n) mismatches.push(`${k}: лишнее движение ${n / 1000}`);
  }
  const matched = !mismatches.length;
  return {
    movementsVerified: matched,
    movements: { register, found: rows.length, ...(matched ? {} : { mismatches }) },
    ...(matched
      ? {}
      : {
          verified: false,
          note: post
            ? "Документ проведён, но движения по складу не совпали с комплектом и комплектующими. Проверьте его в 1С."
            : "Проведение отменено, но движения документа остались. Проверьте его в 1С.",
        }),
  };
}

export function registerAssemblyTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.warehouse.create_assembly",
    {
      title: "Комплектация (сборка) и разукомплектация",
      _meta: traits({ write: "create" }),
      description:
        "Собирает комплект из комплектующих на одном складе (или разбирает его — disassembly=true): Бухгалтерия — " +
        "«Комплектация номенклатуры», Розница и УНФ — «Комплектация запасов», Управление торговлей — «Сборка товаров» " +
        "(только сборка: разборка там пока отказ). Комплектующие — количество на весь документ (на quantity комплектов). Только запасы: " +
        "услуга и группа — отказ. Характеристики комплекта и комплектующих — в Управлении торговлей, КА и ERP. Документ НЕПРОВЕДЁННЫЙ; провести — write.document.post_document. По умолчанию " +
        "предпросмотр (dry-run); создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        organization: organizationField,
        warehouse: z.string().optional().describe("Склад — название, код или Ref_Key"),
        kitRef: z.string().trim().min(1).describe("Ref_Key комплекта (что собирается или разбирается)"),
        kitCharacteristicRef: z
          .string()
          .trim()
          .regex(GUID_RE, "Ref_Key (GUID)")
          .optional()
          .describe("Управление торговлей, КА, ERP: Ref_Key характеристики комплекта"),
        quantity: z.number().positive().describe("Количество комплектов"),
        components: componentsField,
        disassembly: z.boolean().default(false).describe("true — разборка комплекта на комплектующие"),
        date: z.string().optional().describe("Дата YYYY-MM-DD (по умолчанию — момент предпросмотра)"),
        comment: z.string().trim().max(500).optional().describe("Комментарий документа"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    (a) =>
      guard("write.warehouse.create_assembly", async () => {
        const conn = ctx.db(a.database);
        const characteristics = a.kitCharacteristicRef !== undefined || namesCharacteristic(a.components);
        if (await unfRetail(conn))
          return characteristics ? fail(NO_CHARACTERISTICS_RETAIL) : createUnfAssembly(conn, a, a.confirm);
        if (await tradeSalesSet(conn, "purchase")) return createTradeAssembly(conn, a, a.confirm);
        if (characteristics) return fail(NO_CHARACTERISTICS_BP);
        return createBpAssembly(conn, a, a.confirm);
      }),
  );
}

/** Сверка комплектации Розницы: комплект и комплектующие в «Запасах на складах» с нужным знаком. */
export async function verifyUnfAssemblyMovements(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  if (entitySet !== "Document_КомплектацияЗапасов" || !(await unfRetail(conn))) return undefined;
  const id = guid(ref);
  const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(guid'${id}')?$format=json`);
  let rows: ODataEntity[] = [];
  try {
    const s = await conn.client.getEntity<ODataEntity>(
      `AccumulationRegister_ЗапасыНаСкладах(Recorder='${id}', Recorder_Type='StandardODATA.${entitySet}')?$format=json`,
    );
    rows = ((s["RecordSet"] as ODataEntity[] | undefined) ?? []).filter((r) => r["Active"] !== false);
  } catch (e) {
    if (!(e instanceof Error && /404|not_found|не найден/i.test(e.message))) throw e;
  }
  const qty = (n: unknown) => Math.round(Number(n ?? 0) * 1000);
  const mismatches: string[] = [];
  if (!post) {
    if (rows.length) mismatches.push(`после отмены проведения осталось записей: ${rows.length}`);
  } else {
    const kitSign = doc["ВидОперации"] === "Разборка" ? -1 : 1;
    const want = new Map<string, number>();
    const add = (item: unknown, n: number) => {
      const k = String(item).toLowerCase();
      want.set(k, (want.get(k) ?? 0) + n);
    };
    add(doc["Номенклатура_Key"], kitSign * qty(doc["Количество"]));
    for (const l of (doc["Запасы"] as ODataEntity[] | undefined) ?? [])
      add(l["Номенклатура_Key"], -kitSign * qty(l["Количество"]));
    const got = new Map<string, number>();
    for (const r of rows) {
      const k = String(r["Номенклатура_Key"]).toLowerCase();
      got.set(k, (got.get(k) ?? 0) + (r["RecordType"] === "Receipt" ? 1 : -1) * qty(r["Количество"]));
    }
    for (const [k, n] of want) {
      if ((got.get(k) ?? 0) !== n)
        mismatches.push(`${k}: в регистре ${(got.get(k) ?? 0) / 1000}, в документе ${n / 1000}`);
      got.delete(k);
    }
    for (const [k, n] of got) if (n) mismatches.push(`${k}: лишнее движение ${n / 1000}`);
  }
  const matched = !mismatches.length;
  return {
    movementsVerified: matched,
    movements: {
      register: "AccumulationRegister_ЗапасыНаСкладах",
      found: rows.length,
      ...(matched ? {} : { mismatches }),
    },
    ...(matched
      ? {}
      : {
          verified: false,
          note: post
            ? "Документ проведён, но движения по складу не совпали с комплектом и комплектующими. Проверьте его в 1С."
            : "Проведение отменено, но движения документа остались. Проверьте его в 1С.",
        }),
  };
}
