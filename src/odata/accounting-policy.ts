import { REGISTERS, resolveEntity } from "../config/mapping.js";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { resolveNames } from "./accounting.js";
import { refusedRead } from "./errors.js";
import { namesOrGap } from "./gaps.js";
import type { Organization } from "./orgs.js";
import { fetchAll } from "./pagination.js";
import { and, cmp, odataGuid } from "./query.js";
import { readTaxRegime, type TaxRegime, type TaxRegimeResult } from "./tax-regime.js";

/**
 * Учётная политика и налоги организаций на дату (КА 2, ERP 2: каждая настройка — свой периодический регистр). Только
 * чтение. «Не прочитано» и «не задано» — разные ответы: закрытый регистр не значит, что настройки нет.
 */

export type PolicyStatus = "set" | "not_set" | "not_read";
export interface PolicySection {
  status: PolicyStatus;
  /** Дата начала действия записи. */
  from?: string;
  /** Почему не прочитано. */
  reason?: string;
  [field: string]: unknown;
}

/** Поле ответа → реквизит регистра. Значения перечислений отдаются как в 1С. */
const SECTIONS = {
  usn: {
    register: REGISTERS.usnSettings,
    label: "Настройки учета УСН",
    fields: { object: "ОбъектНалогообложенияУСН", rate: "СтавкаНалогаУСН" },
  },
  vat: {
    register: REGISTERS.vatSettings,
    label: "Настройки учета НДС (основные)",
    fields: {
      payer: "ПлательщикНДС",
      exempt: "ПрименяетсяОсвобождениеОтУплатыНДС",
      separateAccounting: "РаздельныйУчетТоваровПоНалогообложениюНДС",
    },
  },
  vatOnUsn: {
    register: REGISTERS.vatOnUsnSettings,
    label: "Настройки учета НДС при УСН",
    fields: { taxation: "ОсновноеНалогообложение", rate: "СтавкаНДС_Key" },
  },
  profitTax: {
    register: REGISTERS.profitTaxSettings,
    label: "Настройки учета налога на прибыль",
    fields: {
      advancePayments: "ПорядокУплатыАвансовПоНалогуНаПрибыль",
      depreciationMethod: "МетодНачисленияАмортизацииНУ",
    },
  },
  accounting: {
    register: REGISTERS.accountingPolicy,
    label: "Учетная политика бухгалтерского учета",
    fields: {
      pbu18: "ВедетсяУчетПостоянныхИВременныхРазниц",
      deferredTaxMethod: "ВариантУчетаОтложенногоНалога",
      account40: "ИспользоватьСчет40",
    },
  },
  inventory: {
    register: REGISTERS.financialPolicy,
    label: "Учетная политика финансового учета",
    fields: {
      valuationMethod: "МетодОценкиСтоимостиТоваров",
      outputAtPlannedCost: "УчетГотовойПродукцииПоПлановойСтоимости",
    },
  },
} as const;
export type SectionKey = keyof typeof SECTIONS;
export const SECTION_KEYS = Object.keys(SECTIONS) as SectionKey[];

export interface OrganizationPolicy {
  ref: string;
  name: string;
  taxRegime?: TaxRegime;
  taxRegimeNotes?: string[];
  sections: Record<SectionKey, PolicySection>;
}

const day = (v: unknown) => String(v ?? "").slice(0, 10);
const low = (v: unknown) => String(v ?? "").toLowerCase();
/** Записей настроек по всем организациям с запасом; больше — отказ от молчаливой обрезки. */
const MAX_ROWS = 5000;

type Read = { rows: ODataEntity[] } | { reason: string };

/** Записи регистра не позже даты, новые первыми. Отказ 1С — причина, а потеря связи — ошибка всего вызова. */
async function readRegister(
  conn: Connection,
  key: SectionKey,
  asOf: string,
  orgRef: string | undefined,
): Promise<Read> {
  const { register, label, fields } = SECTIONS[key];
  const set = resolveEntity(register, await conn.available());
  if (!set) return { reason: `регистр сведений «${label}» (${register[0]}) закрыт в OData` };
  const present = new Set((await conn.getMetadata()).entities.get(set)?.properties.map((p) => p.name));
  try {
    const { rows, truncated } = await fetchAll<ODataEntity>(
      conn.client,
      set,
      {
        filter: and(
          cmp("Period", "le", `datetime'${asOf}T23:59:59'`),
          orgRef && cmp("Организация_Key", "eq", odataGuid(orgRef)),
        ),
        select: ["Period", "Организация_Key", ...Object.values(fields).filter((f) => present.has(f))],
        orderby: "Period desc",
      },
      MAX_ROWS,
      MAX_ROWS,
    );
    if (truncated)
      return { reason: `в регистре «${label}» больше ${MAX_ROWS} записей: укажите organization` };
    return { rows };
  } catch (e) {
    if (!refusedRead(e)) throw e;
    return { reason: `регистр «${label}» не прочитан: ${e.message}` };
  }
}

/** Режим — одно из полей ответа: отказ 1С на его регистрах не должен лишать остальных разделов. */
async function regimeOrReason(conn: Connection, orgRef: string, asOf: string): Promise<TaxRegimeResult> {
  try {
    return await readTaxRegime(conn, orgRef, asOf);
  } catch (e) {
    if (!refusedRead(e)) throw e;
    return { notes: [`Режим налогообложения не прочитан: ${e.message}`] };
  }
}

const EMPTY_REF = "00000000-0000-0000-0000-000000000000";

export async function readAccountingPolicy(
  conn: Connection,
  orgs: readonly Organization[],
  asOf: string,
): Promise<{ organizations: OrganizationPolicy[]; notes: string[] }> {
  const only = orgs.length === 1 ? orgs[0]!.ref : undefined;
  const read = {} as Record<SectionKey, Read>;
  for (const key of SECTION_KEYS) read[key] = await readRegister(conn, key, asOf, only);

  const rates = "rows" in read.vatOnUsn ? read.vatOnUsn.rows.map((r) => String(r["СтавкаНДС_Key"])) : [];
  const wanted = [...new Set(rates)].filter((r) => r !== EMPTY_REF && r !== "undefined");
  const rateNames = wanted.length
    ? await namesOrGap("ставки НДС", resolveNames(conn, "Catalog_СтавкиНДС", wanted))
    : new Map<string, string>();

  // Без регистра режим в КА не выводится ниоткуда: молчание читалось бы как «режима нет».
  const regimeClosed = !resolveEntity(REGISTERS.taxSettings, await conn.available());
  const organizations: OrganizationPolicy[] = [];
  for (const org of orgs) {
    const sections = {} as Record<SectionKey, PolicySection>;
    for (const key of SECTION_KEYS) {
      const r = read[key];
      if ("reason" in r) {
        sections[key] = { status: "not_read", reason: r.reason };
        continue;
      }
      const row = r.rows.find((x) => low(x["Организация_Key"]) === low(org.ref));
      if (!row) {
        sections[key] = { status: "not_set" };
        continue;
      }
      const values = Object.entries(SECTIONS[key].fields).flatMap(([name, field]) => {
        const v = row[field];
        if (v === undefined || v === null || v === "" || v === EMPTY_REF) return [];
        return [[name, field.endsWith("_Key") ? (rateNames.get(String(v)) ?? String(v)) : v] as const];
      });
      sections[key] = { status: "set", from: day(row["Period"]), ...Object.fromEntries(values) };
    }
    const regime = await regimeOrReason(conn, org.ref, asOf);
    organizations.push({
      ref: org.ref,
      name: org.name,
      ...(regime.regime ? { taxRegime: regime.regime } : {}),
      ...(regime.notes.length
        ? { taxRegimeNotes: regime.notes }
        : regimeClosed
          ? {
              taxRegimeNotes: [
                `Режим налогообложения не прочитан: регистр сведений «Настройки системы налогообложения» (${REGISTERS.taxSettings[0]}) закрыт в OData.`,
              ],
            }
          : {}),
      sections,
    });
  }

  const notes: string[] = [];
  const all = SECTION_KEYS.filter((k) => "reason" in read[k]);
  if (all.length)
    notes.push(
      `Не прочитано: ${all.map((k) => `«${SECTIONS[k].label}»`).join(", ")}. Это не значит, что настройка не задана: ` +
        "откройте регистры в составе OData, затем вызовите read.system.health_check.",
    );
  const empty = SECTION_KEYS.filter(
    (k) => "rows" in read[k] && !(read[k] as { rows: unknown[] }).rows.length,
  );
  if (empty.length)
    notes.push(
      `Записей на ${asOf} нет: ${empty.map((k) => `«${SECTIONS[k].label}»`).join(", ")}. Если в 1С настройка заполнена, ` +
        "проверьте права пользователя OData: строки, закрытые правами, 1С может не показать без ошибки.",
    );
  return { organizations, notes };
}
