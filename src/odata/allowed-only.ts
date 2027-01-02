import { AsyncLocalStorage } from "node:async_hooks";
import type { ConnectionConfig } from "../config/env.js";

/**
 * «Только разрешённые записи» (ODATA_ALLOWED_ONLY). Пользователю, которому доступ ограничен на уровне записей (RLS), 1С
 * на обычный запрос списка отвечает отказом целиком, а с allowedOnly=true — аналогом «РАЗРЕШЕННЫЕ» — отдаёт доступное ему.
 * Живая КА 2.6, 02.01.2027: при одной открытой организации без параметра — 401 «Доступ запрещен», с ним — её документы.
 *
 * Выключено по умолчанию: ответ без скрытых строк выглядит полным, поэтому каждый такой ответ это называет.
 */
const reading = new AsyncLocalStorage<true>();

/**
 * Инструмент чтения. Запись и служебный код читают без режима: дубль или чужой документ, незаметно пропущенный проверкой,
 * хуже отказа «нет прав».
 */
export const withRestrictedReads = <T>(fn: () => T): T => reading.run(true, fn);

export const allowedOnly = (conn: Pick<ConnectionConfig, "allowedOnly">): boolean =>
  conn.allowedOnly === true && reading.getStore() === true;

/** Прочитанное под RLS неполно: в проверки записи оно не попадает — у него свой ключ кэша. */
export const cacheKey = (owner: object, key: string): string =>
  allowedOnly((owner as { cfg?: Pick<ConnectionConfig, "allowedOnly"> }).cfg ?? {}) ? `allowed:${key}` : key;

/** Все ключи этой записи — для сброса. */
export const cacheKeys = (key: string): string[] => [key, `allowed:${key}`];

/**
 * Добавляет allowedOnly к запросу списка или виртуальной таблицы. Объект по ключу 1С проверяет и так. $inlinecount с этим
 * параметром 1С не исполняет (500: «РАЗРЕШЕННЫЕ доступно только у первого запроса»), поэтому число строк не запрашивается.
 */
export function withAllowedOnly(path: string): string {
  const [resource = "", query = ""] = path.split(/\?(.*)/s, 2);
  if (!resource || resource.startsWith("$") || (resource.endsWith(")") && !resource.includes("/")))
    return path;
  const params = query.split("&").filter((p) => p && !p.startsWith("$inlinecount="));
  return `${resource}?${[...params, "allowedOnly=true"].join("&")}`;
}

/** Логин не называется: по сети его не отдаёт и health_check. */
export const allowedOnlyNote = (conn: Pick<ConnectionConfig, "name">): string =>
  `Показаны только записи, доступные подключению «${conn.name}» по правам в 1С: итоги могут быть меньше, чем по всей базе, ` +
  "а «нет», «не найдено» и «всё в порядке» относятся только к ним.";

/** Имя настройки этой базы — для подсказок. */
export const allowedOnlyEnv = (conn: Pick<ConnectionConfig, "name" | "writableEnv">): string =>
  (conn.writableEnv ?? `ODATA_DB_${conn.name.toUpperCase()}_WRITABLE`).replace(/WRITABLE$/, "ALLOWED_ONLY");
