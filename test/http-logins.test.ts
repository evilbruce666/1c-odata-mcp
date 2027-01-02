import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, StreamableHTTPClientTransport } from "@modelcontextprotocol/client";
import { parseConfig } from "../src/config/env.js";
import { ServerContext } from "../src/context.js";
import { startHttpServer } from "../src/http.js";
import { argsFor, manifest } from "./helpers/tool-args.js";

/** Одна база, разные логины 1С: у каждого свой токен, и чужого подключения для него не существует. */
const URL_1C = "http://1c.test/base/odata/standard.odata/";
const TOKEN = { sklad: "s".repeat(32), buh: "b".repeat(32), all: "a".repeat(32) };
const SCHEMA =
  '<?xml version="1.0"?><edmx:Edmx xmlns:edmx="x"><edmx:DataServices><Schema Namespace="StandardODATA" xmlns="y">' +
  '<EntityType Name="Catalog_Организации"><Key><PropertyRef Name="Ref_Key"/></Key>' +
  '<Property Name="Ref_Key" Type="Edm.Guid" Nullable="false"/><Property Name="Description" Type="Edm.String"/></EntityType>' +
  '<EntityContainer Name="C"><EntitySet Name="Catalog_Организации" EntityType="StandardODATA.Catalog_Организации"/></EntityContainer>' +
  "</Schema></edmx:DataServices></edmx:Edmx>";
const login = (name: string, extra: Record<string, string> = {}) => ({
  [`ODATA_DB_${name}_BASE_URL`]: URL_1C,
  [`ODATA_DB_${name}_USERNAME`]: name.toLowerCase(),
  [`ODATA_DB_${name}_PASSWORD`]: "p",
  ...Object.fromEntries(Object.entries(extra).map(([k, v]) => [`ODATA_DB_${name}_${k}`, v])),
});
const HTTP = { MCP_TRANSPORT: "http", ODATA_RETRIES: "0", ODATA_DEFAULT_DB: "buh" };
const TWO = {
  ...HTTP,
  ...login("SKLAD", { HTTP_TOKEN: TOKEN.sklad }),
  ...login("BUH", { HTTP_TOKEN: TOKEN.buh }),
};

const realFetch = globalThis.fetch;
afterEach(() => vi.unstubAllGlobals());

/** 1С помнит, кто и за чем пришёл; refuse — логины, которым отказано во входе. */
function onec(refuse: string[] = [], delayMs = 5) {
  const calls: Array<{ user: string; path: string }> = [];
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = decodeURIComponent(input instanceof Request ? input.url : String(input));
    if (!url.startsWith(URL_1C)) return realFetch(input, init);
    const header = (init!.headers as Record<string, string>)["Authorization"]!;
    const user = Buffer.from(header.slice(6), "base64").toString().split(":")[0]!;
    calls.push({ user, path: url.slice(URL_1C.length).split("?")[0]! });
    await new Promise((r) => setTimeout(r, delayMs));
    if (refuse.includes(user)) return new Response("", { status: 401 });
    if (url.endsWith("$metadata"))
      return new Response(SCHEMA, { headers: { "Content-Type": "application/xml" } });
    return Response.json({ value: [{ Ref_Key: "11111111-1111-1111-1111-111111111111", Description: user }] });
  });
  return calls;
}
async function connect(port: number, token: string) {
  const client = new Client({ name: "t", version: "1" });
  await client.connect(
    new StreamableHTTPClientTransport(new URL(`http://127.0.0.1:${port}/mcp`), {
      requestInit: { headers: { Authorization: `Bearer ${token}` } },
    }),
  );
  return client;
}
async function withServer(env: Record<string, string>, run: (port: number) => Promise<void>) {
  const cfg = parseConfig(env);
  const server = await startHttpServer(new ServerContext(cfg), { ...cfg.http!, port: 0 });
  try {
    await run(server.port);
  } finally {
    await server.close();
  }
}

describe("токен логина", () => {
  it("видит только своё подключение: в списке, по умолчанию и по имени", async () => {
    const calls = onec();
    await withServer(TWO, async (port) => {
      const sklad = await connect(port, TOKEN.sklad);
      const list = await sklad.callTool({ name: "read.system.list_databases", arguments: {} });
      expect(JSON.stringify(list)).toContain("sklad");
      expect(JSON.stringify(list)).not.toContain("buh");
      // Базу по умолчанию (buh) складской токен не получает.
      const own = await sklad.callTool({ name: "read.system.list_organizations", arguments: {} });
      expect(JSON.stringify(own)).toContain('"database":"sklad"');
      await sklad.close();
    });
    expect(new Set(calls.map((c) => c.user))).toEqual(new Set(["sklad"]));
  });

  it("чужое подключение не открывает ни один инструмент, а ответ не называет его", async () => {
    const calls = onec();
    await withServer(TWO, async (port) => {
      const sklad = await connect(port, TOKEN.sklad);
      const { tools } = await sklad.listTools();
      const known = manifest.tools.filter((t) => tools.some((x) => x.name === t.name));
      expect(known.length).toBeGreaterThan(40);
      for (const tool of known) {
        const r = await sklad.callTool({ name: tool.name, arguments: { ...argsFor(tool), database: "buh" } });
        const text = JSON.stringify(r);
        if (!("database" in (tool.inputSchema.properties ?? {}))) continue;
        expect(r.isError, `${tool.name}: ${text.slice(0, 200)}`).toBe(true);
        expect(text, tool.name).toContain("sklad");
      }
      await sklad.close();
    });
    expect(calls.filter((c) => c.user === "buh")).toEqual([]);
  }, 60_000);

  it("одновременные запросы двух токенов не смешиваются; общий токен видит обе базы", async () => {
    onec();
    await withServer({ ...TWO, MCP_HTTP_TOKEN: TOKEN.all }, async (port) => {
      const [sklad, buh, all] = await Promise.all(
        [TOKEN.sklad, TOKEN.buh, TOKEN.all].map((t) => connect(port, t)),
      );
      const ask = async (c: Client | undefined) =>
        JSON.stringify(await c!.callTool({ name: "read.system.list_organizations", arguments: {} }));
      const answers = await Promise.all(Array.from({ length: 20 }, (_, i) => ask(i % 2 ? buh : sklad)));
      answers.forEach((a, i) => {
        expect(a).toContain(`"name":"${i % 2 ? "buh" : "sklad"}"`);
        expect(a).not.toContain(`"name":"${i % 2 ? "sklad" : "buh"}"`);
      });
      const list = JSON.stringify(await all!.callTool({ name: "read.system.list_databases", arguments: {} }));
      expect(list).toContain("sklad");
      expect(list).toContain("buh");
      await Promise.all([sklad, buh, all].map((c) => c!.close()));
    });
  });

  it("без токена, с чужим и с общим, когда он не задан, — 401", async () => {
    onec();
    await withServer(TWO, async (port) => {
      for (const token of ["", TOKEN.all, TOKEN.sklad.slice(1), `${TOKEN.sklad}x`]) {
        const r = await realFetch(`http://127.0.0.1:${port}/mcp`, {
          method: "POST",
          headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
          body: "{}",
        });
        expect(r.status, token).toBe(401);
      }
    });
  });
});

describe("настройка токенов", () => {
  it.each([
    [
      "ни общего, ни своего",
      { ...HTTP, ...login("SKLAD", { HTTP_TOKEN: TOKEN.sklad }), ...login("BUH") },
      /ODATA_DB_BUH_HTTP_TOKEN/,
    ],
    [
      "одинаковые у двух логинов",
      { ...HTTP, ...login("SKLAD", { HTTP_TOKEN: TOKEN.buh }), ...login("BUH", { HTTP_TOKEN: TOKEN.buh }) },
      /совпадает/,
    ],
    ["такой же, как общий", { ...TWO, MCP_HTTP_TOKEN: TOKEN.buh }, /совпадает с MCP_HTTP_TOKEN/],
    ["короткий", { ...HTTP, ...login("SKLAD", { HTTP_TOKEN: "123" }) }, /не короче 32/],
    [
      "опечатка в имени базы, общего токена нет",
      { ...HTTP, ...login("SKLAD"), ODATA_DB_SKLD_HTTP_TOKEN: TOKEN.sklad },
      /MCP_HTTP_TOKEN обязателен/,
    ],
  ])("%s — отказ при старте, сам токен не назван", (_, env, message) => {
    expect(() => parseConfig(env)).toThrow(message);
    try {
      parseConfig(env);
    } catch (e) {
      for (const t of Object.values(TOKEN)) expect(String(e)).not.toContain(t);
    }
  });
});

describe("настройка, которая не действует, названа при старте", () => {
  const warnings = (env: Record<string, string>) => parseConfig(env).warnings.join("\n");

  it("опечатка в имени базы — без значения: там бывает пароль", () => {
    const text = warnings({
      ...TWO,
      MCP_HTTP_TOKEN: TOKEN.all,
      ODATA_DB_SKLD_HTTP_TOKEN: "r".repeat(32),
      ODATA_DB_SKLD_PASSWORD: "тайна",
      ODATA_DB_SKLD_PASSWORD_COMMAND: "cat /тайна",
    });
    for (const k of ["HTTP_TOKEN", "PASSWORD", "PASSWORD_COMMAND"])
      expect(text).toContain(`ODATA_DB_SKLD_${k}`);
    expect(text).toContain("нет ODATA_DB_SKLD_BASE_URL");
    expect(text.split("\n"), "одна база — одно предупреждение").toHaveLength(1);
    expect(text).not.toMatch(/тайна|rrrr/);
  });

  it("токен логина без HTTP", () => {
    const { MCP_TRANSPORT: _http, ...stdio } = TWO;
    expect(warnings(stdio)).toContain("действует только при MCP_TRANSPORT=http");
  });

  it("верная настройка и одиночная база с именем — предупреждений нет", () => {
    expect(warnings(TWO)).toBe("");
    const one = { ODATA_BASE_URL: URL_1C, ODATA_USERNAME: "u", ODATA_PASSWORD: "p" };
    expect(warnings({ ...one, ODATA_DB_NAME: "ip", ODATA_DB_LABEL: "ИП" })).toBe("");
  });
});

describe("описание базы — одно на все логины к ней", () => {
  const context = (env: Record<string, string> = {}) => new ServerContext(parseConfig({ ...TWO, ...env }));

  it("скачивается один раз, сколько бы логинов ни спросило", async () => {
    const calls = onec();
    const ctx = context(login("RUK", { HTTP_TOKEN: "r".repeat(32) }));
    const maps = await Promise.all(["sklad", "buh", "ruk"].map((n) => ctx.db(n).getMetadata()));
    await ctx.only("sklad").db().getMetadata();
    expect(calls.filter((c) => c.path === "$metadata")).toHaveLength(1);
    expect(new Set(maps).size).toBe(1);
  });

  it("другой адрес — своё описание", async () => {
    const calls: string[] = [];
    vi.stubGlobal("fetch", async (url: string) => (calls.push(url), new Response(SCHEMA)));
    const ctx = context({ ODATA_DB_BUH_BASE_URL: "http://1c.test/other/odata/standard.odata/" });
    await Promise.all([ctx.db("sklad").getMetadata(), ctx.db("buh").getMetadata()]);
    expect(calls).toHaveLength(2);
  });

  it("у первого логина не подошёл пароль — второй загружает под своим, а не получает чужой отказ", async () => {
    const calls = onec(["sklad"]);
    const ctx = context();
    const [bad, good] = await Promise.allSettled([
      ctx.db("sklad").getMetadata(),
      ctx.db("buh").getMetadata(),
    ]);
    expect(bad.status).toBe("rejected");
    expect(good.status).toBe("fulfilled");
    expect(calls.map((c) => c.user)).toEqual(["sklad", "buh"]);
  });

  it("health_check не отвечает «ok» логину с неверным паролем, даже если описание скачал другой", async () => {
    const calls = onec(["sklad"], 200);
    await withServer(TWO, async (port) => {
      const [sklad, buh] = await Promise.all([TOKEN.sklad, TOKEN.buh].map((t) => connect(port, t)));
      const check = (c: Client) => c.callTool({ name: "read.system.health_check", arguments: {} });
      const good = check(buh!);
      await vi.waitFor(() => expect(calls.map((c) => c.path)).toContain("$metadata"), { interval: 1 });
      const [ok, bad] = await Promise.all([good, check(sklad!)]);
      expect(calls.filter((c) => c.path === "$metadata")).toHaveLength(1);
      expect(ok.isError ?? false).toBe(false);
      expect(bad.isError, JSON.stringify(bad).slice(0, 300)).toBe(true);
      await Promise.all([sklad!.close(), buh!.close()]);
    });
  });

  it("чужая загрузка описания: логин проверяется отдельно, свой — без лишнего запроса", async () => {
    const calls = onec(["sklad"]);
    const ctx = context();
    const [buh, sklad] = await Promise.allSettled([
      ctx.db("buh").client.checkAccess(),
      ctx.db("sklad").client.checkAccess(),
    ]);
    expect(buh.status).toBe("fulfilled");
    expect(sklad).toMatchObject({ status: "rejected", reason: { kind: "auth" } });
    expect(calls).toEqual([
      { user: "buh", path: "$metadata" },
      { user: "sklad", path: "" },
    ]);
  });

  it("логин, который ждёт свой пароль, не держит остальных", async () => {
    onec();
    const env = { ...TWO, ODATA_DB_SKLAD_PASSWORD: "", ODATA_DB_SKLAD_PASSWORD_COMMAND: "secret" };
    let give!: () => void;
    const typed = new Promise<void>((r) => (give = r));
    const run = async () => (await typed, { code: 0, stdout: "p\n" });
    const ctx = new ServerContext(parseConfig(env), { run } as never);
    const sklad = ctx.db("sklad").getMetadata();
    const first = await Promise.race([
      ctx
        .db("buh")
        .getMetadata()
        .then(() => "buh"),
      new Promise((r) => setTimeout(() => r("ждёт чужой пароль"), 1000)),
    ]);
    expect(first).toBe("buh");
    give();
    expect((await sklad).entities.size).toBe(1);
  });

  it("предупреждения о настройках держателю токена логина не видны: в них имена чужих баз", () => {
    const cfg = parseConfig(TWO);
    const ctx = new ServerContext({ ...cfg, warnings: ["ODATA_DB_BUH_…"] });
    expect(ctx.configWarnings).toHaveLength(1);
    expect(ctx.only("sklad").configWarnings).toEqual([]);
  });

  it("описание общее, данные и кэш — нет: каждый логин читает справочники сам", async () => {
    onec();
    const ctx = context();
    const { cached } = await import("../src/odata/cache.js");
    const read = (n: string) =>
      cached(
        ctx.db(n),
        "orgs",
        async () => (await ctx.db(n).client.getCollection("Catalog_Организации")).value[0]!["Description"],
      );
    expect([await read("sklad"), await read("buh"), await read("sklad")]).toEqual(["sklad", "buh", "sklad"]);
  });
});
