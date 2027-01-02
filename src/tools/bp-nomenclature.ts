import type { CallToolResult } from "@modelcontextprotocol/server";
import { KINDS } from "../odata/configuration.js";
import type { Connection } from "../context.js";
import { fail } from "./_shared.js";
import { one, resolveUnit } from "./trade-nomenclature.js";
import { VAT_KIND } from "./unf-catalogs.js";
import { createCore } from "./write-core.js";

/**
 * Номенклатура Бухгалтерии. Единица — из классификатора ОКЕИ, ставка — вид ставки НДС строкой («Общая», «Пониженная»…),
 * вид номенклатуры необязателен и задаёт признак услуги, как в форме 1С.
 */

const UNIT_SET = "Catalog_КлассификаторЕдиницИзмерения";

/** «НДС22», «22», «22 %», «Без НДС» — как пишут в документах; виды ставок УСН — только названием из 1С. */
function vatKind(vatRate: string): string | undefined {
  const key = vatRate.trim().toLowerCase().replace(/\s+/g, "");
  const usn = { общаяусн: "ОбщаяУСН", пониженнаяусн: "ПониженнаяУСН" }[key];
  const pct = /^(?:ндс)?(\d+)%?$/.exec(key)?.[1];
  return usn ?? VAT_KIND[pct ? `${pct}%` : key];
}

export interface BpNomenclatureInput {
  /** Поля, которые от справочников не зависят: наименование, артикул, папка. */
  base: Record<string, unknown>;
  isService: boolean;
  kind?: string | undefined;
  unit?: string | undefined;
  vatRate?: string | undefined;
}

export async function createBpNomenclature(
  conn: Connection,
  set: string,
  { base, isService, kind, unit, vatRate }: BpNomenclatureInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const meta = await conn.getMetadata();
  const props = new Set(meta.entities.get(set)?.properties.map((p) => p.name));
  const fields: Record<string, unknown> = {};
  const notes: string[] = [];
  const unused: string[] = [];
  let service = isService;

  if (kind) {
    if (!props.has("ВидНоменклатуры_Key") || !meta.entities.has(KINDS))
      unused.push("kind (нужен справочник «Виды номенклатуры»)");
    else {
      const row = await one(conn, KINDS, kind, "Вид номенклатуры", ["Услуга"]);
      if (typeof row === "string") return fail(row);
      const name = String(row["Description"]);
      if (isService && row["Услуга"] !== true)
        return fail(`isService=true, а вид «${name}» — не услуги: выберите вид услуг. Ничего не создано.`);
      service = row["Услуга"] === true;
      fields["ВидНоменклатуры_Key"] = String(row["Ref_Key"]);
      notes.push(`Вид номенклатуры — «${name}»${service && !isService ? ", поэтому позиция — услуга" : ""}.`);
    }
  }
  if (unit) {
    if (!props.has("ЕдиницаИзмерения_Key") || !meta.entities.has(UNIT_SET))
      unused.push("unit (нужен справочник «Классификатор единиц измерения»)");
    else {
      const row = await resolveUnit(conn, set, unit, notes, UNIT_SET);
      if (typeof row === "string") return fail(row);
      fields["ЕдиницаИзмерения_Key"] = String(row["Ref_Key"]);
      notes.push(`Единица — «${String(row["Description"])}».`);
    }
  }
  if (vatRate) {
    if (!props.has("ВидСтавкиНДС")) unused.push("vatRate (в номенклатуре этой базы нет вида ставки НДС)");
    else {
      const vat = vatKind(vatRate);
      if (!vat)
        return fail(
          `Ставка НДС «${vatRate}» не распознана: укажите «22%» (вид «Общая»), «10%» («Пониженная»), «0%», «Без НДС» или ` +
            "вид ставки для УСН — «ОбщаяУСН», «ПониженнаяУСН». Ничего не создано.",
        );
      fields["ВидСтавкиНДС"] = vat;
      notes.push(`Вид ставки НДС — «${vat}».`);
    }
  }
  if (unused.length)
    notes.push(`Не применены: ${unused.join(", ")}. Позиция запишется без них — укажите их в карточке в 1С.`);

  const payload = { ...base, ...(service ? { Услуга: true } : {}), ...fields };
  return createCore(conn, set, payload, confirm, notes, (created) => {
    const lost = Object.keys(fields).filter((f) => f in created && !same(created[f], fields[f]));
    return lost.length ? `1С записала другое значение: ${lost.join(", ")}. Проверьте карточку.` : undefined;
  });
}

const same = (a: unknown, b: unknown) => String(a).toLowerCase() === String(b).toLowerCase();
