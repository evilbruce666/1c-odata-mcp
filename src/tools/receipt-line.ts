import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { requireEntity } from "../odata/publication.js";
import { and, buildQuery, odataString } from "../odata/query.js";
import { findCatalogObject } from "./write-core.js";

/**
 * Номер ГТД и страна происхождения строки поступления — общие для Розницы и Бухгалтерии. Номер ГТД — только
 * существующий элемент «Номеров ГТД»: по коду (полный «рег. номер/№ товара») или регистрационному номеру; создание
 * номера внутри документа не делается («один вызов — один объект»). Ответ — Ref_Key или текст отказа.
 */
export async function findCustomsDeclaration(
  conn: Connection,
  number: string,
): Promise<string | { refusal: string }> {
  const n = number.trim();
  await requireEntity(conn, ["Catalog_НомераГТД"], "Справочник «Номера ГТД»");
  const { value } = await conn.client.getCollection<ODataEntity>(
    `Catalog_НомераГТД${buildQuery({
      filter: and(
        "DeletionMark eq false",
        `(Code eq ${odataString(n)} or РегистрационныйНомер eq ${odataString(n)})`,
      ),
      select: ["Ref_Key", "Code"],
      top: 6,
    })}`,
  );
  if (value.length === 1) return String(value[0]!["Ref_Key"]);
  return {
    refusal: value.length
      ? `под номер ГТД «${n}» подходит несколько: ${value.map((v) => String(v["Code"])).join(", ")} — укажите полный номер с номером товара`
      : `номера ГТД «${n}» нет в справочнике «Номера ГТД» — заведите его в 1С`,
  };
}

/** Страна происхождения — код (156) или название («Китай») в «Странах мира». */
export async function findCountry(conn: Connection, country: string): Promise<string | { refusal: string }> {
  await requireEntity(conn, ["Catalog_СтраныМира"], "Справочник «Страны мира»");
  const c = await findCatalogObject(conn, "Catalog_СтраныМира", country.trim(), "Страна происхождения", true);
  return c
    ? String(c["Ref_Key"])
    : { refusal: `страна «${country}» не найдена в «Странах мира» (код или название)` };
}
