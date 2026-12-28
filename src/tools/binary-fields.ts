import { SECRET_FIELD } from "../odata/register-rows.js";

/**
 * Двоичные поля документа («…_Base64Data»: содержимое отчёта, хранилище значений, вложенные данные) модели не
 * прочитать, а контекст они занимают целиком — регламентированный отчёт весил около 70 тысяч знаков. Убираются только
 * из ответа чтения: запись (copy_document) читает сущность сама, целиком.
 */
const BINARY_SUFFIX = "_Base64Data";

/**
 * Копия без непустых полей с паролями и токенами и, если не попросили (binary), без двоичных; пути убранных
 * («Строки[].Файл_Base64Data»), без повторов.
 */
export function readableFields(
  entity: Record<string, unknown>,
  binary = false,
): { entity: Record<string, unknown>; omitted: string[]; secret: string[] } {
  const omitted = new Set<string>();
  const secret = new Set<string>();
  const walk = (value: unknown, path: string): unknown => {
    if (Array.isArray(value)) return value.map((v) => walk(v, `${path}[]`));
    if (!value || typeof value !== "object") return value;
    return Object.fromEntries(
      Object.entries(value).flatMap(([key, v]) => {
        const at = path ? `${path}.${key}` : key;
        if (SECRET_FIELD.test(key)) {
          if (v !== "" && v !== null) secret.add(at);
          return [];
        }
        if (!binary && key.endsWith(BINARY_SUFFIX) && typeof v === "string" && v !== "") {
          omitted.add(at);
          return [];
        }
        return [[key, walk(v, at)]];
      }),
    );
  };
  return { entity: walk(entity, "") as Record<string, unknown>, omitted: [...omitted], secret: [...secret] };
}
