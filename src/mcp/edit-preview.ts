import { randomUUID } from "node:crypto";
import type { CallToolResult } from "@modelcontextprotocol/server";
import type { ServerContext } from "../context.js";
import { withVersionCheck } from "../odata/version-context.js";
import type { JournalEntry } from "../odata/write-journal.js";
import { fingerprintWriteInput } from "../odata/write-operation-context.js";
import { fail, guard, withContent } from "../tools/_shared.js";
import { fitWritePreview, OPERATION_ID_CHARS } from "../tools/preview-fit.js";

type Args = Record<string, unknown>;
type Handler = (args: Args, extra: unknown) => Promise<CallToolResult>;

/** Отказ, если предпросмотр старше срока; операцию, которую уже подтверждали, срок не касается. */
export function staleRefusal(entry: JournalEntry | undefined, maxAgeMs: number): CallToolResult | undefined {
  if (maxAgeMs <= 0 || entry?.state !== "prepared" || entry.edit?.attempted) return undefined;
  // Нечитаемая или будущая дата предпросмотра (журнал правили, часы ушли назад) — как устаревшая.
  const created = Date.parse(entry.createdAt);
  const age = Number.isFinite(created) && created <= Date.now() + 60_000 ? Date.now() - created : Infinity;
  if (age <= maxAgeMs) return undefined;
  const when = Number.isFinite(age)
    ? `Предпросмотр сделан ${Math.floor(age / 60_000)} мин назад`
    : "Дата предпросмотра в журнале нечитаема или в будущем";
  return fail(
    `${when} — дольше срока ODATA_WRITE_PREVIEW_MAX_AGE (${Math.round(maxAgeMs / 60_000)} мин): данные в 1С могли ` +
      "измениться. Сделайте новый предпросмотр и подтвердите его operationId. Ничего не записано.",
  );
}

/**
 * Правка и проведение после предпросмотра: предпросмотр выдаёт operationId, подтверждение приходит с ним и с теми же
 * аргументами. Раньше confirm=true выполнялся первым же вызовом, а переданный operationId молча не действовал.
 *
 * Исход журнал не удерживает, в отличие от создания: значения пишутся целиком, повтор после таймаута приводит объект к
 * тому же состоянию, и блокировать его до ручной сверки незачем.
 */
export function previewedEdit(ctx: ServerContext, name: string, handler: Handler): Handler {
  const run = (args: Args, extra: unknown, after?: (call: { reached: boolean }) => void) =>
    withVersionCheck(
      typeof args.expectedDataVersion === "string" ? args.expectedDataVersion : undefined,
      async (call) => {
        const result = await handler(args, extra);
        after?.(call);
        return result;
      },
    );
  const fit = (result: CallToolResult, reserve: number) =>
    fitWritePreview(result, ctx.behavior.maxResponseChars, reserve);

  return async (args, extra) => {
    const operationId = typeof args.operationId === "string" ? args.operationId : undefined;
    // Версия — не часть согласованного изменения: её узнают из предпросмотра и добавляют при подтверждении.
    const { expectedDataVersion: _version, ...agreed } = args;
    const requestHash = fingerprintWriteInput(name, agreed);
    const connection = () => ctx.db(typeof args.database === "string" ? args.database : undefined);

    if (args.confirm !== true) {
      const result = await run(args, extra);
      if (result.isError || !result.structuredContent) return fit(result, 0);
      let id: string | undefined;
      const saved = await guard(name, async () => {
        const { client } = connection();
        if (!client.writesAllowed) return result;
        const fresh = randomUUID();
        try {
          await client.prepareEdit(
            fresh,
            typeof args.entitySet === "string" ? args.entitySet : name,
            requestHash,
          );
        } catch (e) {
          // Без обязательного предпросмотра operationId не нужен: показ не зависит от журнала.
          if (ctx.behavior.requirePreview === false) return result;
          return fail(
            `Предпросмотр не сохранён: каталог журнала недоступен для записи (${(e as Error).message}). Без него правку ` +
              "не подтвердить. Задайте доступный каталог в ODATA_WRITE_JOURNAL_DIR. Ничего не записано.",
          );
        }
        id = fresh;
        return result;
      });
      if (saved.isError || !id) return fit(saved, 0);
      const fitted = fit(result, OPERATION_ID_CHARS);
      return withContent(fitted, { operationId: id, ...(fitted.structuredContent as Args) });
    }

    let entry: JournalEntry | undefined;
    let refusal: CallToolResult | undefined;
    let release = (): void => {};
    let result: CallToolResult;
    try {
      const checked = await guard(name, async () => {
        const { client } = connection();
        // Запись выключена — об этом скажет сам инструмент; совет «сделайте предпросмотр» водил бы по кругу.
        if (!client.writesAllowed) return { content: [] };
        if (!operationId) {
          if (ctx.behavior.requirePreview !== false)
            refusal = fail(
              "Сначала предпросмотр: тот же вызов без confirm. Покажите его пользователю, а при confirm=true передайте " +
                "operationId из ответа и те же аргументы. Ничего не записано.",
            );
          return { content: [] };
        }
        release = client.claimEdit(operationId);
        entry = await client.editPreview(operationId, requestHash);
        refusal = staleRefusal(entry, ctx.behavior.previewMaxAgeMs ?? 0);
        if (!refusal) await client.markEdit(entry, false);
        return { content: [] };
      });
      if (checked.isError) return checked;
      if (refusal) return refusal;

      let reached = true;
      result = await run(args, extra, (call) => (reached = call.reached));
      if (entry && (!result.isError || (!reached && !entry.edit?.attempted))) {
        // Отказ до отправки или отказ самой 1С попыткой не считается: иначе срок предпросмотра перестал бы действовать.
        // Сбой журнала исхода не меняет: повтор и так безопасен.
        await connection()
          .client.markEdit(entry, !result.isError, !result.isError)
          .catch(() => undefined);
      }
    } finally {
      release();
    }
    if (!operationId || result.isError || !result.structuredContent) return fit(result, 0);
    const fitted = fit(result, OPERATION_ID_CHARS);
    return withContent(fitted, { operationId, ...(fitted.structuredContent as Args) });
  };
}
