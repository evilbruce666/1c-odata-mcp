import { REGISTERS, resolveEntity } from "../config/mapping.js";
import type { Connection } from "../context.js";
import { InputError } from "../errors.js";
import type { ODataEntity } from "../types/odata.js";
import { readByRefs, resolveNames } from "./accounting.js";
import { namesOrGap } from "./gaps.js";
import { fetchAll } from "./pagination.js";
import { cmp } from "./query.js";

/**
 * Счета учёта групп финансового учёта номенклатуры (КА 2, ERP 2). Регистр периодический, без регистратора; ключ — дата,
 * организация, аналитика (группа), место учёта (склад…), вид счёта и «Долгосрочный». Пустая организация или место —
 * настройка «для всех»; уточнение важнее общей. Структура — с живой КА 2.6, 29.12.2026.
 */

const GROUPS = "Catalog_ГруппыФинансовогоУчетаНоменклатуры";
const ACCOUNTS = "ChartOfAccounts_Хозрасчетный";
const EMPTY_REF = "00000000-0000-0000-0000-000000000000";
const MAX_ROWS = 10_000;
const low = (v: unknown) => String(v ?? "").toLowerCase();
const isRef = (v: unknown) => !!v && v !== EMPTY_REF;
const typeOf = (v: unknown) => String(v ?? "").replace(/^StandardODATA\./, "");

export interface GroupAccount {
  /** Вид счёта, как в 1С: «НаСкладе»… */
  accountKind: string;
  account?: string;
  accountRef?: string;
  organization?: { ref: string; name?: string };
  /** Склад, подразделение или другое место, для которого счёт уточнён. */
  place?: { ref: string; type: string; name?: string };
  from: string;
  longTerm?: true;
}
export interface GroupAccounts {
  ref: string;
  name: string;
  accounts: GroupAccount[];
}

export async function readGroupAccounts(
  conn: Connection,
  options: { asOf: string; group?: string | undefined; orgRef?: string | undefined },
): Promise<{
  groups: GroupAccounts[];
  withoutAccounts: Array<{ ref: string; name: string }>;
  notes: string[];
}> {
  const available = await conn.available();
  const set = resolveEntity(REGISTERS.reflectionAccounts, available);
  if (!available.has(GROUPS))
    throw new InputError(
      `Справочник «Группы настроек фин. учета номенклатуры» (${GROUPS}) в этой базе не опубликован: он есть в КА 2, ERP 2 и ` +
        "Управлении торговлей. В Бухгалтерии счета номенклатуры задаются другим регистром.",
    );
  if (!set)
    throw new InputError(
      `Счета групп не прочитаны: регистр сведений «Порядок отражения на счетах учета» (${REGISTERS.reflectionAccounts[0]}) ` +
        "закрыт в OData. Это не значит, что счета не заданы. Откройте регистр в составе OData, затем вызовите " +
        "read.system.health_check. В Управлении торговлей регламентированного учёта нет.",
    );

  const { rows: catalog } = await fetchAll<ODataEntity>(
    conn.client,
    GROUPS,
    { filter: "DeletionMark eq false", select: ["Ref_Key", "Description", "IsFolder"] },
    MAX_ROWS,
    MAX_ROWS,
  );
  const groups = catalog.filter((g) => g["IsFolder"] !== true);
  const q = options.group?.trim().toLowerCase();
  const chosen = q
    ? groups.filter((g) => low(g["Ref_Key"]) === q || low(g["Description"]).includes(q))
    : groups;
  if (q && !chosen.length)
    throw new InputError(
      `Группа финансового учёта «${options.group}» не найдена. Есть: ${groups.map((g) => String(g["Description"])).join(", ")}.`,
    );

  // Весь регистр одним запросом: в нём десятки строк, а отбор по составному полю на части платформ молча даёт пусто.
  const { rows, truncated } = await fetchAll<ODataEntity>(
    conn.client,
    set,
    {
      filter: cmp("Period", "le", `datetime'${options.asOf}T23:59:59'`),
      select: [
        "Period",
        "Организация_Key",
        "АналитикаУчета",
        "АналитикаУчета_Type",
        "МестоУчета",
        "МестоУчета_Type",
        "ВидСчета",
        "Долгосрочный",
        "СчетУчета_Key",
      ],
      orderby: "Period desc",
    },
    MAX_ROWS,
    MAX_ROWS,
  );

  // Действует последняя запись каждого сочетания; пустой счёт в ней — настройка снята.
  const seen = new Set<string>();
  const current = rows.filter((r) => {
    if (typeOf(r["АналитикаУчета_Type"]) !== GROUPS) return false;
    if (options.orgRef && isRef(r["Организация_Key"]) && low(r["Организация_Key"]) !== low(options.orgRef))
      return false;
    const key = [
      "Организация_Key",
      "АналитикаУчета",
      "МестоУчета",
      "МестоУчета_Type",
      "ВидСчета",
      "Долгосрочный",
    ]
      .map((f) => low(r[f]))
      .join("|");
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
  const wanted = new Set(chosen.map((g) => low(g["Ref_Key"])));
  const mine = current.filter((r) => wanted.has(low(r["АналитикаУчета"])) && isRef(r["СчетУчета_Key"]));

  const accounts = await readByRefs(conn, ACCOUNTS, new Set(mine.map((r) => String(r["СчетУчета_Key"]))), [
    "Ref_Key",
    "Code",
  ]);
  const orgRefs = new Set(mine.map((r) => String(r["Организация_Key"])).filter(isRef));
  const orgNames = orgRefs.size
    ? await namesOrGap("организации", resolveNames(conn, "Catalog_Организации", orgRefs))
    : new Map<string, string>();
  const placeNames = new Map<string, string>();
  const placeTypes = new Set(
    mine.filter((r) => isRef(r["МестоУчета"])).map((r) => typeOf(r["МестоУчета_Type"])),
  );
  for (const type of placeTypes)
    if (available.has(type)) {
      const refs = mine
        .filter((r) => typeOf(r["МестоУчета_Type"]) === type)
        .map((r) => String(r["МестоУчета"]));
      for (const [k, v] of await namesOrGap("места учёта", resolveNames(conn, type, new Set(refs))))
        placeNames.set(k.toLowerCase(), v);
    }

  const describe = (r: ODataEntity): GroupAccount => {
    const org = String(r["Организация_Key"]);
    const place = String(r["МестоУчета"] ?? "");
    const code = accounts.get(String(r["СчетУчета_Key"]))?.["Code"];
    return {
      accountKind: String(r["ВидСчета"] ?? ""),
      ...(code ? { account: String(code).trim() } : {}),
      accountRef: String(r["СчетУчета_Key"]),
      ...(isRef(org)
        ? { organization: { ref: org, ...(orgNames.get(org) ? { name: orgNames.get(org)! } : {}) } }
        : {}),
      ...(isRef(place)
        ? {
            place: {
              ref: place,
              type: typeOf(r["МестоУчета_Type"]),
              ...(placeNames.get(low(place)) ? { name: placeNames.get(low(place))! } : {}),
            },
          }
        : {}),
      from: String(r["Period"]).slice(0, 10),
      ...(r["Долгосрочный"] === true ? { longTerm: true as const } : {}),
    };
  };
  const result = chosen.map((g) => ({
    ref: String(g["Ref_Key"]),
    name: String(g["Description"]),
    accounts: mine
      .filter((r) => low(r["АналитикаУчета"]) === low(g["Ref_Key"]))
      .map(describe)
      .sort((a, b) => a.accountKind.localeCompare(b.accountKind) || Number(!!a.place) - Number(!!b.place)),
  }));
  const bare = result.filter((g) => !g.accounts.length).map(({ ref, name }) => ({ ref, name }));
  const notes = [
    "Строка без organization и place — для всех организаций и мест; строка с ними уточняет общую.",
    ...(bare.length
      ? [
          `Счета не заданы у групп: ${bare.map((g) => g.name).join(", ")}. Задайте их в 1С: без счёта документы с этой ` +
            "номенклатурой могут не отразиться в регламентированном учёте.",
        ]
      : []),
    ...(truncated
      ? [`Прочитана только часть регистра (${MAX_ROWS} записей): ответ может быть неполным.`]
      : []),
  ];
  return { groups: result.filter((g) => g.accounts.length), withoutAccounts: bare, notes };
}
