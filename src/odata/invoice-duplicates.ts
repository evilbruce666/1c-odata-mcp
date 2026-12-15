import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { ODataError } from "./errors.js";
import { and, buildQuery, cmp, odataGuid, or } from "./query.js";

/**
 * Счета-фактуры (не помеченные на удаление), в которых этот документ уже указан основанием. Ищем по табличной части
 * «Документы основания»: она есть в счёте-фактуре и Бухгалтерии, и Управления торговлей и видит счета-фактуры на
 * несколько оснований. Ответ — предупреждение для предпросмотра, не отказ: бывают законные случаи, решает человек. Таблица не опубликована — проверки нет, предупреждения тоже.
 */
async function findOnBasis(
  conn: Connection,
  invoiceSet: string,
  basisSet: string,
  basisRef: string,
): Promise<string | undefined> {
  const rowsSet = `${invoiceSet}_ДокументыОснования`;
  if (!(await conn.available()).has(rowsSet)) return undefined;
  const type = basisSet.replace(/^StandardODATA\./, "").replace(/'/g, "");
  const rows = await conn.client.getCollection<ODataEntity>(
    `${rowsSet}${buildQuery({
      filter: cmp("ДокументОснование", "eq", `cast(${odataGuid(basisRef)}, '${type}')`),
      select: ["Ref_Key"],
      top: 20,
    })}`,
  );
  const refs = [...new Set(rows.value.map((r) => String(r["Ref_Key"]).toLowerCase()))];
  if (!refs.length) return undefined;
  const docs = (
    await conn.client.getCollection<ODataEntity>(
      `${invoiceSet}${buildQuery({
        filter: and(or(...refs.map((r) => cmp("Ref_Key", "eq", odataGuid(r)))), "DeletionMark eq false"),
        select: ["Ref_Key", "Number", "Date", "Posted"],
        top: 20,
      })}`,
    )
  ).value;
  if (!docs.length) return undefined;
  const list = docs
    .map((d) => {
      const day = String(d["Date"] ?? "")
        .slice(0, 10)
        .split("-")
        .reverse()
        .join(".");
      return `№ ${String(d["Number"] ?? "").trim()} от ${day}${d["Posted"] === true ? "" : " (не проведён)"}, ref ${String(d["Ref_Key"])}`;
    })
    .join("; ");
  return (
    `На этот документ уже есть счёт-фактура: ${list}. Второй на то же основание обычно не нужен — проверьте, не дубль ` +
    `ли это, прежде чем подтверждать.`
  );
}

/**
 * То же с защитой: проверка — только предупреждение, и её сбой (1С не приняла отбор, таймаут) не должен стоить
 * записи. Тогда в предпросмотре — заметка, что проверить не удалось.
 */
export async function invoicesOnBasisNote(
  conn: Connection,
  invoiceSet: string,
  basisSet: string,
  basisRef: string,
): Promise<string | undefined> {
  try {
    return await findOnBasis(conn, invoiceSet, basisSet, basisRef);
  } catch (e) {
    // Отмену вызова и его лимит не прячем: ответ уже никому не нужен.
    if (e instanceof ODataError && (e.kind === "cancelled" || e.kind === "deadline")) throw e;
    const why = e instanceof Error ? e.message.slice(0, 200) : String(e);
    return `Проверить, нет ли уже счёта-фактуры на это основание, не удалось (${why}): посмотрите в 1С перед подтверждением.`;
  }
}
