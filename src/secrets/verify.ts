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
    await res.body?.cancel().catch(() => undefined);
    return res.ok ? "ok" : res.status === 401 ? "wrong" : "unknown";
  } catch {
    return "unknown";
  }
};
