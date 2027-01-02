import { isRightsRefusal } from "../odata/errors.js";

/** Подходит ли пароль: один GET корня OData. Тело не читается — на КА это сотни килобайт. */
export type Verify = (
  conn: { baseUrl: string; username: string },
  password: string,
) => Promise<"ok" | "wrong" | "unknown">;

export const basicAuth = (username: string, password: string): string =>
  `Basic ${Buffer.from(`${username}:${password}`).toString("base64")}`;

export const verifyPassword: Verify = async (conn, password) => {
  try {
    const res = await fetch(`${conn.baseUrl}?$format=json`, {
      headers: { Authorization: basicAuth(conn.username, password), Accept: "application/json" },
      signal: AbortSignal.timeout(30_000),
    });
    if (res.status === 401)
      return isRightsRefusal(401, await res.text().catch(() => undefined)) ? "ok" : "wrong";
    await res.body?.cancel().catch(() => undefined);
    return res.ok ? "ok" : "unknown";
  } catch {
    return "unknown";
  }
};
