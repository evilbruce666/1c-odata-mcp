import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { ODataError } from "../odata/errors.js";
import { requireEntity } from "../odata/publication.js";
import { buildQuery, cmp, odataString } from "../odata/query.js";

/**
 * Штрихкод номенклатуры — запись регистра сведений «Штрихкоды номенклатуры» (Розница и УТ; в Бухгалтерии регистр
 * в тестовой базе не опубликован — отказ «Состав OData»). Живая rtl, 17.12.2026: 1С принимает запись, только если
 * переданы все поля ключа (пустые ссылки — явно), иначе 500 без причины. Штрихкод у другой позиции — отказ; у этой же
 * — запись уже есть, повторно не пишется (повтор подтверждения безопасен).
 */

export const BARCODE_SET = "InformationRegister_ШтрихкодыНоменклатуры";
const EMPTY = "00000000-0000-0000-0000-000000000000";
/** Печатные символы без пробелов: EAN, Code 128 и внутренние коды. */
export const BARCODE_RE = /^[\x21-\x7E]{1,200}$/;

const low = (s: unknown) => String(s ?? "").toLowerCase();

/** Владельцы штрихкода (Ref_Key номенклатуры, в нижнем регистре). */
export async function barcodeOwners(conn: Connection, barcode: string): Promise<string[]> {
  const register = await requireEntity(conn, [BARCODE_SET], "Регистр сведений «Штрихкоды номенклатуры»");
  const props = new Set((await conn.getMetadata()).entities.get(register)?.properties.map((p) => p.name));
  if (!props.has("Номенклатура_Key"))
    throw new InputError(
      "В регистре «Штрихкоды номенклатуры» этой базы нет поля Номенклатура_Key: запись штрихкода в этой " +
        "конфигурации коннектор не делает. Ничего не записано.",
    );
  const { value } = await conn.client.getCollection<ODataEntity>(
    `${register}${buildQuery({ filter: cmp("Штрихкод", "eq", odataString(barcode)), select: ["Номенклатура_Key"], top: 50 })}`,
  );
  return [...new Set(value.map((r) => low(r["Номенклатура_Key"])))];
}

/** Отказ, если штрихкод уже у другой позиции (own — эта позиция или назначенная ей ссылка). */
export async function barcodeRefusal(
  conn: Connection,
  barcode: string,
  own?: string,
): Promise<string | undefined> {
  if (!BARCODE_RE.test(barcode))
    return `Штрихкод «${barcode}» — только печатные символы без пробелов, до 200. Ничего не записано.`;
  const owners = (await barcodeOwners(conn, barcode)).filter((o) => o !== low(own));
  return owners.length
    ? `Штрихкод ${barcode} уже у другой позиции номенклатуры (${owners.join(", ")}): один штрихкод — одна позиция. ` +
        "Ничего не записано."
    : undefined;
}

/** Запись штрихкода позиции; уже есть у неё — "exists". */
export async function writeBarcode(
  conn: Connection,
  barcode: string,
  item: string,
): Promise<"written" | "exists"> {
  const owners = await barcodeOwners(conn, barcode);
  if (owners.includes(low(item))) return "exists";
  if (owners.length)
    throw new InputError(`Штрихкод ${barcode} уже у другой позиции номенклатуры (${owners.join(", ")}).`);
  const meta = (await conn.getMetadata()).entities.get(BARCODE_SET);
  const record: Record<string, string> = { Штрихкод: barcode, Номенклатура_Key: item };
  for (const k of meta?.keys ?? []) if (!(k in record)) record[k] = EMPTY;
  // Мимо журнала операции: под тем же operationId журнал вернул бы созданную номенклатуру, а не запись регистра.
  // Повтор безопасен — сначала проверяется, что запись уже есть.
  await conn.client.request<ODataEntity>(`${BARCODE_SET}?$format=json`, "POST", record);
  if (!(await barcodeOwners(conn, barcode)).includes(low(item)))
    throw new ODataError({
      kind: "unknown",
      message: `1С приняла запись штрихкода ${barcode}, но в регистре её нет`,
    });
  return "written";
}
