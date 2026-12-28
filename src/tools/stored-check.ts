import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { lostContacts } from "../odata/contact-info.js";
import { odataGuid, refGuid } from "../odata/query.js";
import { withContent } from "./_shared.js";
import { sameStoredValue } from "./write-core.js";

type Row = Record<string, unknown>;

export interface StoredCheck {
  /** Как назвать объект в ответе: «организация», «регистрация в налоговой». */
  what: string;
  set: string;
  ref: string;
  sent: Row;
}

/** Поля и контакты, которые в 1С сейчас не такие, как отправлены. Другие табличные части не сверяются. */
async function differing(conn: Connection, c: StoredCheck): Promise<string[]> {
  const stored = await conn.client.getEntity<ODataEntity>(
    `${c.set}(${odataGuid(refGuid(c.ref))})?$format=json`,
  );
  const props = (await conn.getMetadata()).entities.get(c.set)?.properties ?? [];
  const types = new Map(props.map((p) => [p.name, p.type]));
  const fields = Object.keys(c.sent).filter(
    (k) => types.has(k) && !Array.isArray(c.sent[k]) && !sameStoredValue(c.sent[k], stored[k], types.get(k)!),
  );
  const contacts = c.sent["КонтактнаяИнформация"];
  return [
    ...fields,
    ...(Array.isArray(contacts) ? lostContacts(stored, contacts as Row[]).map((v) => `контакт «${v}»`) : []),
  ];
}

/**
 * Итог записи по чтению, а не по ответу на запись: 1С может принять запрос и молча отбросить поле, а пропавший ИНН или
 * счёт всплывёт уже в платёжке. Расхождение — предупреждение, не отказ: объект создан, и отказ толкнул бы создать второй.
 */
export async function withStoredCheck(
  conn: Connection,
  result: CallToolResult,
  checks: readonly StoredCheck[],
): Promise<CallToolResult> {
  const problems: string[] = [];
  for (const c of checks) {
    try {
      const fields = await differing(conn, c);
      if (fields.length)
        problems.push(
          `${c.what}: не совпадает с отправленным ${fields.join(", ")} (1С не приняла или изменили позже)`,
        );
    } catch (e) {
      problems.push(`${c.what}: перечитать не удалось (${e instanceof Error ? e.message : String(e)})`);
    }
  }
  const sc = result.structuredContent as Row;
  if (!problems.length) return withContent(result, { ...sc, verified: sc["verified"] !== false });
  return withContent(result, {
    ...sc,
    verified: false,
    warning: `Записано, но сверка не сошлась. ${problems.join("; ")}. Проверьте в 1С; заново не создавайте.`,
  });
}

/** Сверка одного созданного объекта; предпросмотр, отказ и помеченный на удаление проходят как есть. */
export async function createdAndChecked(
  conn: Connection,
  what: string,
  set: string,
  sent: Row,
  create: () => Promise<CallToolResult>,
): Promise<CallToolResult> {
  const result = await create();
  const sc = result.structuredContent as Row | undefined;
  if (result.isError || !sc || sc["dryRun"] || !sc["ref"] || sc["deletionMark"] === true) return result;
  return withStoredCheck(conn, result, [{ what, set, ref: String(sc["ref"]), sent }]);
}
