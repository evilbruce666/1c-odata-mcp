import type { CallToolResult, McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import type { Connection, ServerContext } from "../context.js";
import { InputError } from "../errors.js";
import { freeAddress } from "../odata/contact-info.js";
import { tradeBase } from "../odata/configuration.js";
import { ODataError } from "../odata/errors.js";
import { fetchAll } from "../odata/pagination.js";
import { requireEntity } from "../odata/publication.js";
import { buildQuery, cmp, odataGuid, refGuid } from "../odata/query.js";
import { createResultSchema } from "../schemas/output.js";
import type { ODataEntity } from "../types/odata.js";
import { databaseField, guard } from "./_shared.js";
import { ownRef } from "./organization-write.js";
import { createdAndChecked } from "./stored-check.js";
import { traits } from "./traits.js";
import { PARTNERS, partnerOf } from "./trade-counterparty.js";
import { confirmField, createCore, resolveCatalogItem, resolveWarehouse } from "./write-core.js";

/**
 * Доставка 2.5 в УТ 11, КА 2 и ERP 2 (#77): точки доставки партнёров и складов, доставка в заказе клиента и реализации.
 * Правила сняты с живой КА 2.6 (31.12.2026). Если доставка планируется самим документом, 1С проводит его только с
 * точкой, зоной, точкой и зоной склада, а для способа «силами перевозчика» — ещё с перевозчиком; при планировании
 * отдельным документом хватает способа. Отказ при этом без причины («Не удалось провести»), поэтому недостающее
 * называем заранее. Адрес в документ и код строки доставки 1С переносит сама; пустой вариант планирования — ошибка
 * уже при записи.
 */
export const DELIVERY_POINTS = "Catalog_ТочкиДоставки";
const ZONES = "Catalog_ЗоныДоставки";
const WAREHOUSES = "Catalog_Склады";
const EMPTY = "00000000-0000-0000-0000-000000000000";
const MAX_NAME = 150;

type Row = Record<string, unknown>;
const low = (v: unknown): string => String(v ?? "").toLowerCase();
const key = (v: unknown): string => (v && String(v) !== EMPTY ? String(v) : "");
const plain = (v: unknown): string =>
  String(v ?? "")
    .trim()
    .replace(/\s+/g, " ")
    .toLowerCase();

function refuse(message: string): never {
  throw new InputError(`${message.replace(/\.$/, "")}. Ничего не записано.`);
}

/** Форма 1С у записанной точки эти поля тоже запирает: на адрес ссылаются прошлые документы. */
export const POINT_FIXED = [
  "Owner",
  "Owner_Type",
  "Адрес",
  "АдресЗначение",
  "АдресЗначенияПолей",
  "ИдентификаторАдреса",
] as const;
export const POINT_FIXED_REFUSAL =
  "Адрес и владельца записанной точки доставки не меняют: на неё ссылаются прошлые документы. Создайте новую " +
  "(write.catalog.create_delivery_point), а старой поставьте НеИспользуется. Ничего не записано.";

export const DELIVERY_OFF =
  "Точки доставки появляются в «Составе OData», когда в 1С включена «Доставка 2.5»: НСИ и администрирование → Склад " +
  "и доставка → Доставка. Вернуться с неё на прежнюю версию доставки 1С не даёт.";

async function requirePoints(conn: Connection): Promise<void> {
  if (!(await tradeBase(conn))) refuse("Точки доставки есть только в Управлении торговлей 11, КА 2 и ERP 2");
  await requireEntity(conn, [DELIVERY_POINTS], `Справочник «Точки доставки». ${DELIVERY_OFF}`);
}

/** Точки владельца, кроме помеченных. Владелец — составное поле: 1С сравнивает его только через cast. */
async function pointsOf(conn: Connection, ownerSet: string, owner: string): Promise<ODataEntity[]> {
  const { rows } = await fetchAll<ODataEntity>(
    conn.client,
    DELIVERY_POINTS,
    {
      filter: cmp("Owner", "eq", `cast(${odataGuid(owner)}, '${ownerSet}')`),
      select: [
        "Ref_Key",
        "Description",
        "Адрес",
        "ОсновнаяТочка",
        "НеИспользуется",
        "ЗонаДоставки_Key",
        "DeletionMark",
      ],
    },
    500,
    2000,
  );
  return rows.filter((r) => r["DeletionMark"] !== true);
}

/** Партнёр по ссылке на него или на контрагента. Контрагент без партнёра и неизвестная ссылка — разные отказы. */
async function livePartner(conn: Connection, ref: string, what: string): Promise<string> {
  const partner = await partnerOf(conn, ref);
  if (partner) return partner;
  return refuse(
    (await readRow(conn, "Catalog_Контрагенты", ref))
      ? `${what} ${ref}: у контрагента не указан партнёр, а доставка ведётся по партнёрам. Укажите его в карточке контрагента`
      : `${what} ${ref} не найден`,
  );
}

interface PointInput {
  counterpartyRef?: string | undefined;
  warehouse?: string | undefined;
  address: string;
  name?: string | undefined;
  zone?: string | undefined;
  main: boolean;
  confirm: boolean;
}

async function createPoint(conn: Connection, a: PointInput): Promise<CallToolResult> {
  await requirePoints(conn);
  if (!a.counterpartyRef === !a.warehouse)
    refuse("Укажите владельца точки: counterpartyRef (клиент) или warehouse (наш склад), одно из двух");
  const ownerSet = a.warehouse ? WAREHOUSES : PARTNERS;
  const owner = a.warehouse
    ? await resolveWarehouse(conn, a.warehouse)
    : await livePartner(conn, a.counterpartyRef!, "Контрагент или партнёр");
  if (!owner) refuse(`Склад «${a.warehouse}» не найден`);
  const address = a.address.replace(/\s+/g, " ");
  const own = await ownRef(conn, a.confirm);
  const others = (await pointsOf(conn, ownerSet, owner)).filter((p) => low(p["Ref_Key"]) !== own);
  const twin = others.find((p) => plain(p["Адрес"]) === plain(address));
  if (twin)
    refuse(
      `Точка с этим адресом у владельца уже есть: «${String(twin["Description"])}» (${String(twin["Ref_Key"])})` +
        (twin["НеИспользуется"] === true
          ? '. Она отключена: чтобы вернуть, write.entity.update_entity, fields {"НеИспользуется": false}'
          : ""),
    );
  const zone = a.zone ? await resolveCatalogItem(conn, [ZONES], "Зона доставки", a.zone) : undefined;
  const notes: string[] = ["Адрес записан свободной строкой: по классификатору его раскладывает 1С."];
  if (!zone)
    notes.push(
      "Зона доставки (zone) не указана: документ, в котором доставка планируется сразу, 1С без зоны не проведёт.",
    );
  const main = others.find((p) => p["ОсновнаяТочка"] === true);
  if (a.main && main)
    notes.push(
      `ВНИМАНИЕ: основной уже отмечена «${String(main["Description"])}» (${String(main["Ref_Key"])}): снимите у неё ` +
        "ОсновнаяТочка (write.entity.update_entity).",
    );
  const payload: Row = {
    Owner: owner,
    Owner_Type: `StandardODATA.${ownerSet}`,
    Description: (a.name?.trim() || address).slice(0, MAX_NAME),
    Адрес: address,
    АдресЗначение: String(freeAddress(address)["Значение"]),
    ОсновнаяТочка: a.main,
    ...(zone ? { ЗонаДоставки_Key: zone.ref } : {}),
  };
  return createdAndChecked(conn, "точка доставки", DELIVERY_POINTS, payload, () =>
    createCore(conn, DELIVERY_POINTS, payload, a.confirm, notes, () => undefined),
  );
}

// ─── Доставка в заказе клиента и реализации ───

const METHODS = {
  own: "НашимиСилами",
  courier: "НашКурьер",
  carrier: "СиламиПеревозчика",
  service: "ОпределяетСлужбаДоставки",
} as const;
const PLANNING = { document: "ТекущимДокументом", separate: "ОтдельнымДокументом" } as const;
/** Одно и то же поле: КА 2.6 — «Вариант…», УТ 11.5 — «Вид…» (схемы живых баз). */
const PLANNING_FIELDS = ["ВариантПланированияДоставки", "ВидПланированияДоставки"] as const;
const time = z
  .string()
  .regex(/^([01]\d|2[0-3]):[0-5]\d$/, "время — ЧЧ:ММ")
  .optional();

export const deliveryField = z
  .object({
    pointRef: z.string().optional().describe("Ref_Key точки доставки этого клиента (Catalog_ТочкиДоставки)"),
    method: z
      .enum(["own", "courier", "carrier", "service"])
      .default("own")
      .describe(
        "own — нашими силами, courier — наш курьер, carrier — силами перевозчика, service — определяет служба доставки",
      ),
    carrierRef: z.string().optional().describe("Для carrier: Ref_Key перевозчика (контрагент или партнёр)"),
    planning: z
      .enum(["document", "separate"])
      .optional()
      .describe(
        "document — доставка планируется этим документом, separate — отдельным; по умолчанию как у соглашения или клиента, иначе document",
      ),
    zone: z.string().optional().describe("Зона доставки: название или Ref_Key; по умолчанию зона точки"),
    timeFrom: time.describe("Доставить с, ЧЧ:ММ"),
    timeTo: time.describe("Доставить до, ЧЧ:ММ"),
    info: z.string().optional().describe("Дополнительная информация по доставке"),
  })
  .optional()
  .describe(
    "Управление торговлей, КА, ERP с «Доставкой 2.5»: доставка клиенту. Без неё документ без доставки. Точку создаёт write.catalog.create_delivery_point",
  );
export type DeliveryInput = NonNullable<z.infer<typeof deliveryField>>;

const propsOf = async (conn: Connection, set: string): Promise<Set<string>> =>
  new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));

async function readRow(conn: Connection, set: string, ref: string): Promise<ODataEntity | undefined> {
  try {
    return await conn.client.getEntity<ODataEntity>(`${set}(${odataGuid(refGuid(ref))})${buildQuery({})}`);
  } catch (e) {
    if (e instanceof ODataError && e.kind === "not_found") return undefined;
    throw e;
  }
}

/** Как планируется доставка: указано → соглашение → партнёр → сам документ (так же заполняет форма 1С). */
async function planningOf(
  conn: Connection,
  given: DeliveryInput["planning"],
  partner: string,
  agreement: string | undefined,
): Promise<string> {
  if (given) return PLANNING[given];
  for (const [set, ref] of [
    ["Catalog_СоглашенияСКлиентами", agreement],
    [PARTNERS, partner],
  ] as const) {
    if (!ref) continue;
    const props = await propsOf(conn, set);
    const field = PLANNING_FIELDS.find((f) => props.has(f));
    const value = field && String((await readRow(conn, set, ref))?.[field] ?? "");
    if (value) return value;
  }
  return PLANNING.document;
}

/** Точка отправки склада: основная, иначе единственная. Несколько без основной — выбирает пользователь. */
async function warehousePoint(
  conn: Connection,
  warehouse: string,
): Promise<{ point: ODataEntity | undefined; several: ODataEntity[] }> {
  const points = (await pointsOf(conn, WAREHOUSES, warehouse)).filter((p) => p["НеИспользуется"] !== true);
  const point =
    points.find((p) => p["ОсновнаяТочка"] === true) ?? (points.length === 1 ? points[0] : undefined);
  return { point, several: point ? [] : points };
}

/** Что в доставке реализации не так, как в заказе: пустое в заказе не сравнивается (доставка по строкам). */
export function orderDeliveryNote(order: Row, head: Row): string | undefined {
  const differs = (
    [
      ["способ", "СпособДоставки25"],
      ["планирование", PLANNING_FIELDS.find((f) => f in head) ?? PLANNING_FIELDS[0]],
      ["точка", "ТочкаДоставки_Key"],
      ["зона", "ЗонаДоставки_Key"],
      ["перевозчик", "ПеревозчикПартнер_Key"],
    ] as const
  ).filter(([, f]) => key(order[f]) && low(key(order[f])) !== low(key(head[f])));
  return differs.length
    ? `ВНИМАНИЕ: доставка расходится с заказом клиента: ${differs
        .map(([label, f]) => `${label} — в заказе ${String(order[f])}, здесь ${key(head[f]) || "не указано"}`)
        .join("; ")}. Если это не намеренно, задайте в delivery то же, что в заказе.`
    : undefined;
}

/** Поля доставки шапки документа и заметки о том, чего 1С не хватит для проведения. */
export async function deliveryHead(
  conn: Connection,
  set: string,
  d: DeliveryInput,
  doc: { partner: string; agreement?: string | undefined; warehouse: string },
): Promise<{ head: Row; notes: string[] }> {
  const props = await propsOf(conn, set);
  const planningField = PLANNING_FIELDS.find((f) => props.has(f));
  if (!planningField || !props.has("СпособДоставки25") || !props.has("ТочкаДоставки_Key"))
    refuse("delivery: в документе этой базы нет полей «Доставки 2.5»");
  await requirePoints(conn);
  if (d.method === "carrier" && !d.carrierRef)
    refuse("delivery: для способа carrier укажите carrierRef — перевозчика");
  if (d.method !== "carrier" && d.carrierRef) refuse("delivery: carrierRef — только для способа carrier");
  const planning = await planningOf(conn, d.planning, doc.partner, doc.agreement);
  const inDocument = planning === PLANNING.document;
  if (!d.pointRef && inDocument)
    refuse(
      "delivery: укажите pointRef — точку доставки клиента. Без неё 1С проводит документ, только если доставка " +
        "планируется отдельным (planning: separate)",
    );
  const point = d.pointRef ? await readRow(conn, DELIVERY_POINTS, d.pointRef) : undefined;
  if (d.pointRef) {
    if (!point) refuse(`delivery: точка доставки ${d.pointRef} не найдена`);
    if (point["DeletionMark"] === true) refuse(`delivery: точка доставки ${d.pointRef} помечена на удаление`);
    if (point["НеИспользуется"] === true)
      refuse(`delivery: точка доставки ${d.pointRef} отмечена как неиспользуемая`);
    if (low(point["Owner"]) !== low(doc.partner))
      refuse(`delivery: точка доставки ${d.pointRef} — другого клиента`);
  }
  const carrier = d.carrierRef ? await livePartner(conn, d.carrierRef, "delivery: перевозчик") : undefined;
  const zone = d.zone
    ? (await resolveCatalogItem(conn, [ZONES], "Зона доставки", d.zone)).ref
    : key(point?.["ЗонаДоставки_Key"]);
  const { point: from, several } = await warehousePoint(conn, doc.warehouse);
  const fromZone = key(from?.["ЗонаДоставки_Key"]);

  const notes: string[] = [];
  const lacks = [
    ...(zone ? [] : ["зоны доставки (delivery.zone или зона в карточке точки)"]),
    ...(from
      ? fromZone
        ? []
        : [`зоны у точки склада «${String(from["Description"])}»`]
      : several.length
        ? [
            "основной точки отправки склада: точек несколько, отметьте одну — write.entity.update_entity, " +
              `${DELIVERY_POINTS}, fields {"ОсновнаяТочка": true}: ${several
                .slice(0, 5)
                .map((p) => `«${String(p["Description"])}» (${String(p["Ref_Key"])})`)
                .join(", ")}`,
          ]
        : ["точки отправки склада (write.catalog.create_delivery_point с warehouse и main=true)"]),
  ];
  if (inDocument && lacks.length)
    notes.push(`ВНИМАНИЕ: 1С не проведёт документ с доставкой без ${lacks.join(" и без ")}.`);
  if (!d.planning)
    notes.push(
      `Доставка планируется ${inDocument ? "этим документом" : "отдельным документом"}: planning не указан, взято из соглашения, карточки клиента или по умолчанию.`,
    );
  if (d.timeFrom && d.timeTo && d.timeFrom > d.timeTo) refuse("delivery: timeFrom позже timeTo");
  const head: Row = {
    ТребуетсяДоставка: true,
    [planningField]: planning,
    СпособДоставки25: METHODS[d.method],
    ...(props.has("СпособУказанияДоставки") ? { СпособУказанияДоставки: "НаВесьДокумент" } : {}),
    ...(point ? { ТочкаДоставки_Key: String(point["Ref_Key"]) } : {}),
    ...(zone ? { ЗонаДоставки_Key: zone } : {}),
    ...(carrier ? { ПеревозчикПартнер_Key: carrier } : {}),
    ...(d.timeFrom ? { ВремяДоставкиС: `0001-01-01T${d.timeFrom}:00` } : {}),
    ...(d.timeTo ? { ВремяДоставкиПо: `0001-01-01T${d.timeTo}:00` } : {}),
    ...(d.info ? { ДополнительнаяИнформацияПоДоставке: d.info } : {}),
    ...(from
      ? {
          СкладыСведенияДоставки: [
            {
              LineNumber: 1,
              Склад_Key: doc.warehouse,
              ТочкаСклада_Key: String(from["Ref_Key"]),
              ...(fromZone ? { ЗонаСклада_Key: fromZone } : {}),
            },
          ],
        }
      : {}),
  };
  return { head, notes };
}

export function registerDeliveryTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.catalog.create_delivery_point",
    {
      title: "Создать точку доставки (УТ 11, КА 2, ERP 2)",
      _meta: traits({ write: "create", secondStep: true }),
      description:
        "Заводит адрес доставки клиента или адрес отправки своего склада — справочник «Точки доставки». Нужна включённая " +
        "«Доставка 2.5». Адрес берите у пользователя и не придумывайте; тот же адрес у владельца — отказ. У созданной " +
        "точки адрес не меняют: другой адрес — новая точка. Точку в документ ставит delivery.pointRef " +
        "(write.sales.create_customer_order, create_shipment). По умолчанию предпросмотр; создание — при confirm=true.",
      inputSchema: z.object({
        database: databaseField,
        counterpartyRef: z.string().optional().describe("Клиент: Ref_Key контрагента или партнёра"),
        warehouse: z.string().optional().describe("Вместо клиента — свой склад: название или Ref_Key"),
        address: z.string().trim().min(1).max(500).describe("Адрес одной строкой"),
        name: z.string().optional().describe("Наименование точки; по умолчанию адрес"),
        zone: z.string().optional().describe("Зона доставки: название или Ref_Key (Catalog_ЗоныДоставки)"),
        main: z
          .boolean()
          .default(false)
          .describe("true — основная точка владельца; у склада её 1С подставляет в документы сама"),
        confirm: confirmField,
      }),
      outputSchema: createResultSchema,
    },
    ({ database, ...a }) =>
      guard("write.catalog.create_delivery_point", () => createPoint(ctx.db(database), a)),
  );
}
