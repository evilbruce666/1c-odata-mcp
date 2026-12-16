import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { accountingChart } from "../config/accounting.js";
import { accountsByCode, nomenclatureAccountsMany, resolveDefaultAccounts } from "./accounting.js";
import { buildQuery, odataGuid } from "./query.js";

/**
 * Строки «Услуги» поступления в Бухгалтерии: счёт затрат и его аналитика. На рабочих БП 3.0 (15.12.2026, ip и ooo,
 * 1643 документа с услугами) 1С заполняет строку так: счёт затрат (26, реже 97.21) и субконто по видам субконто этого
 * счёта (статья затрат), такой же счёт и субконто налогового учёта, подразделение затрат, счёт НДС 19.04, «Принимается
 * к вычету», «Принимаются» в УСН; вид операции документа — «Услуги», товаров и услуг в одном документе нет ни разу.
 * Регистр «Счета учёта номенклатуры» счёта затрат услуг не хранит, поэтому счёт задаёт пользователь (expenseAccount).
 * Субконто — по видам субконто счёта из плана счетов, а не по коду: обязательное без значения или вид, который
 * коннектор не заполняет, — отказ до записи (угаданная статья затрат дороже отказа).
 */

export interface ServiceAnalytics {
  /** Счёт затрат: код плана счетов («26», «44.01», «20.01») или Ref_Key. */
  expenseAccount: string;
  /** Статья затрат: название, код или Ref_Key (Catalog_СтатьиЗатрат). */
  costItem?: string | undefined;
  /** Номенклатурная группа: название, код или Ref_Key (Catalog_НоменклатурныеГруппы). */
  itemGroup?: string | undefined;
  /** Подразделение затрат: название, код или Ref_Key (Catalog_ПодразделенияОрганизаций). */
  department?: string | undefined;
}

export interface ServiceLineAccounts extends ServiceAnalytics {
  nomenclatureRef: string;
  vatRate: string;
}

/** Поиск элемента справочника по названию, коду или ссылке (write.ts: resolveCatalogItem). */
export type CatalogResolver = (
  sets: readonly string[],
  label: string,
  query: string,
) => Promise<{ ref: string }>;

/** Вид субконто (предопределённое имя) → аргумент строки и справочник. */
const KINDS: Readonly<
  Record<string, { arg: "costItem" | "itemGroup"; type: string; label: string; argName: string }>
> = {
  СтатьиЗатрат: {
    arg: "costItem",
    type: "Catalog_СтатьиЗатрат",
    label: "Статья затрат",
    argName: "costItem",
  },
  НоменклатурныеГруппы: {
    arg: "itemGroup",
    type: "Catalog_НоменклатурныеГруппы",
    label: "Номенклатурная группа",
    argName: "itemGroup",
  },
};
const DEPARTMENTS = ["Catalog_ПодразделенияОрганизаций"] as const;
const UNDEFINED_TYPE = "StandardODATA.Undefined";

interface AccountInfo {
  ref: string;
  code: string;
  /** Виды субконто по порядку: предопределённое имя и название. */
  kinds: Array<{ name: string; description: string }>;
}

async function readAccount(conn: Connection, value: string): Promise<AccountInfo> {
  const raw = value.trim();
  const isRef = /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/.test(
    raw,
  );
  const ref = isRef ? raw.replace(/[{}]/g, "") : (await accountsByCode(conn, [raw])).get(raw);
  if (!ref)
    throw new InputError(
      `Счёт затрат «${raw}» не найден в плане счетов. Укажите код как в 1С (26, 44.01, 20.01) или Ref_Key. Ничего не записано.`,
    );
  const chart = accountingChart(conn.cfg)[0]!;
  const acc = await conn.client.getEntity<ODataEntity>(
    `${chart}(${odataGuid(ref)})${buildQuery({ select: ["Ref_Key", "Code", "ЗапретитьИспользоватьВПроводках", "ExtDimensionTypes"] })}`,
  );
  const code = String(acc["Code"] ?? raw);
  if (acc["ЗапретитьИспользоватьВПроводках"] === true)
    throw new InputError(
      `Счёт «${code}» — группа: в проводках используются его субсчета. Укажите субсчёт. Ничего не записано.`,
    );
  const rows = ((acc["ExtDimensionTypes"] as ODataEntity[] | undefined) ?? [])
    .slice()
    .sort((x, y) => Number(x["LineNumber"]) - Number(y["LineNumber"]));
  const kinds: AccountInfo["kinds"] = [];
  for (const [i, k] of rows.slice(0, 3).entries()) {
    const kindRef = String(k["ExtDimensionType_Key"] ?? "");
    // Вид не прочитался — отказ: иначе субконто тихо осталось бы пустым.
    const kind = await conn.client
      .getEntity<ODataEntity>(
        `ChartOfCharacteristicTypes_ВидыСубконтоХозрасчетные(${odataGuid(kindRef)})${buildQuery({ select: ["PredefinedDataName", "Description"] })}`,
      )
      .catch((e: unknown) => {
        throw new InputError(
          `Не удалось прочитать вид субконто ${i + 1} счёта ${code} (${e instanceof Error ? e.message : String(e)}): без него субконто не заполнить. Проверьте, что в составе OData опубликован план видов характеристик «Виды субконто хозрасчётные». Ничего не записано.`,
        );
      });
    kinds.push({
      name: String(kind["PredefinedDataName"] ?? ""),
      description: String(kind["Description"] ?? kind["PredefinedDataName"] ?? ""),
    });
  }
  return { ref, code, kinds };
}

/**
 * Поля счетов и аналитики для каждой строки услуг, в порядке строк. Только поля, которые есть в схеме строки
 * (rowProps). Отказ: счёт не найден или группа; вид субконто, который коннектор не заполняет; субконто без значения;
 * значение, которому у счёта нет субконто (оно пропало бы молча).
 */
export async function serviceRowAccounts(
  conn: Connection,
  orgKey: string,
  lines: readonly ServiceLineAccounts[],
  rowProps: ReadonlySet<string>,
  resolve: CatalogResolver,
): Promise<Array<Record<string, unknown>>> {
  const accounts = new Map<string, AccountInfo>();
  for (const l of lines) {
    const key = l.expenseAccount.trim();
    if (!key)
      throw new InputError("services: у строки не задан expenseAccount (счёт затрат). Ничего не записано.");
    if (!accounts.has(key)) accounts.set(key, await readAccount(conn, key));
  }
  const cache = new Map<string, string>();
  const lookup = async (sets: readonly string[], label: string, query: string) => {
    const k = `${sets.join(",")}|${query.trim().toLowerCase()}`;
    const hit = cache.get(k);
    if (hit) return hit;
    const ref = (await resolve(sets, label, query)).ref;
    cache.set(k, ref);
    return ref;
  };
  const vatOf = await serviceVatAccounts(
    conn,
    orgKey,
    lines.map((l) => l.nomenclatureRef),
  );

  const out: Array<Record<string, unknown>> = [];
  for (const [n, l] of lines.entries()) {
    const acc = accounts.get(l.expenseAccount.trim())!;
    const row: Record<string, unknown> = { СчетЗатрат_Key: acc.ref };
    const missing: string[] = [];
    const used = new Set<string>();
    for (const [i, kind] of acc.kinds.entries()) {
      const src = KINDS[kind.name];
      if (!src)
        throw new InputError(
          `Строка услуг ${n + 1}: у счёта ${acc.code} субконто ${i + 1} — «${kind.description}», его коннектор не заполняет. Укажите счёт затрат со статьёй затрат (26, 44, 20, 25) или оформите поступление в 1С. Ничего не записано.`,
        );
      const value = l[src.arg]?.trim();
      if (!value) {
        missing.push(`${src.label.toLowerCase()} (${src.argName})`);
        continue;
      }
      used.add(src.arg);
      row[`Субконто${i + 1}`] = await lookup([src.type], src.label, value);
      row[`Субконто${i + 1}_Type`] = `StandardODATA.${src.type}`;
    }
    if (missing.length)
      throw new InputError(
        `Строка услуг ${n + 1}: счёт ${acc.code} требует ${missing.join(", ")}. Ничего не записано.`,
      );
    for (const src of Object.values(KINDS))
      if (l[src.arg]?.trim() && !used.has(src.arg))
        throw new InputError(
          `Строка услуг ${n + 1}: у счёта ${acc.code} нет субконто «${src.label}» — ${src.argName} не применится. Уберите его или укажите другой счёт. Ничего не записано.`,
        );
    for (let i = acc.kinds.length + 1; i <= 3; i++) row[`Субконто${i}_Type`] = UNDEFINED_TYPE;
    if (l.department?.trim())
      row["ПодразделениеЗатрат_Key"] = await lookup(DEPARTMENTS, "Подразделение", l.department);
    // Налоговый учёт — тот же счёт и те же субконто, как заполняет 1С.
    row["СчетЗатратНУ_Key"] = acc.ref;
    for (let i = 1; i <= 3; i++) {
      if (row[`Субконто${i}`] !== undefined) row[`СубконтоНУ${i}`] = row[`Субконто${i}`];
      row[`СубконтоНУ${i}_Type`] = row[`Субконто${i}_Type`];
    }
    row["СчетУчетаНДС_Key"] = vatOf(l.nomenclatureRef);
    row["СпособУчетаНДС"] = "ПринимаетсяКВычету";
    row["ОтражениеВУСН"] = "Принимаются";
    out.push(Object.fromEntries(Object.entries(row).filter(([f, v]) => v !== undefined && rowProps.has(f))));
  }
  return out;
}

/**
 * Счёт НДС строки услуг — один порядок при создании и при правке: регистр «Счета учёта номенклатуры» (НДС по
 * приобретённым ценностям), иначе группа incomingVatServices (19.04). 1С ставит его в каждую строку услуг, и при
 * «Без НДС» тоже (рабочие БП 3.0, 15.12.2026).
 */
export async function serviceVatAccounts(
  conn: Connection,
  orgKey: string,
  nomRefs: readonly string[],
): Promise<(nomRef: string) => string | undefined> {
  if (nomRefs.length === 0) return () => undefined;
  const reg = await nomenclatureAccountsMany(conn, orgKey, [...nomRefs], {});
  const fallback = (await resolveDefaultAccounts(conn, ["incomingVatServices"])).get("incomingVatServices");
  return (nomRef) => reg?.get(nomRef)?.incomingVat ?? fallback;
}

/** Поля строки услуг, которые описывают счёт затрат и аналитику: при правке строки переносятся из прежних строк. */
export const SERVICE_ANALYTIC_FIELDS = [
  "СчетЗатрат_Key",
  "ПодразделениеЗатрат_Key",
  "Субконто1",
  "Субконто1_Type",
  "Субконто2",
  "Субконто2_Type",
  "Субконто3",
  "Субконто3_Type",
  "СчетЗатратНУ_Key",
  "СубконтоНУ1",
  "СубконтоНУ1_Type",
  "СубконтоНУ2",
  "СубконтоНУ2_Type",
  "СубконтоНУ3",
  "СубконтоНУ3_Type",
  "СпособУчетаНДС",
  "ОтражениеВУСН",
] as const;
