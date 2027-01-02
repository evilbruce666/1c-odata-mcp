import { afterEach, describe, expect, it, vi } from "vitest";
import { callServer, type ToolResult } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";

/**
 * 200 без данных OData — пустое тело, null, чужой JSON (так отвечает сбойный промежуточный сервер). Раньше null давал
 * «Внутренняя ошибка … Cannot read properties of null», а JSON без value — ноль в отчёте: «долгов нет».
 */

const text = (r: ToolResult) => r.content?.[0]?.text ?? "";

/** Чтение данных отвечает body, описание базы — целое. */
function broken(body: string, env: Record<string, string> = { READ_ONLY: "true" }) {
  const fake = fake1C(env);
  const inner = globalThis.fetch;
  const sent: string[] = [];
  vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) => {
    const method = init?.method ?? "GET";
    sent.push(method);
    return method !== "GET" || String(url).includes("$metadata")
      ? inner(url, init)
      : new Response(body, { status: 200, headers: { "Content-Type": "application/json" } });
  });
  return { ctx: fake.ctx, conn: fake.conn, sent };
}

afterEach(() => vi.unstubAllGlobals());

describe("чтение: 200 не в формате OData — отказ, а не внутренняя ошибка и не ноль", () => {
  const bodies = ["", "null", "{}", "[]", '{"error":"upstream"}', '{"value":null}'];
  const tools: Array<[string, Record<string, unknown>]> = [
    ["read.analytics.get_cash_balance", {}],
    ["read.analytics.get_debtors", {}],
    ["read.counterparty.find_counterparty", { query: "Ромашка" }],
    ["read.analytics.get_sales", { from: "2026-09-01", to: "2026-09-30" }],
  ];
  it.each(tools.flatMap(([name, args]) => bodies.map((b) => [name, b, args] as const)))(
    "%s: тело «%s»",
    async (name, body, args) => {
      const r = await callServer(broken(body).ctx, name, args);
      expect(r.isError, text(r).slice(0, 200)).toBe(true);
      expect(text(r)).toContain("[parse] 1С ответила не в формате OData");
      expect(text(r)).not.toContain("Внутренняя ошибка");
    },
  );

  it.each(["", "null", "[]"])("объект по ссылке: тело «%s»", async (body) => {
    const e = (await broken(body)
      .conn.client.getEntity(`Catalog_Контрагенты(guid'${id}')`)
      .catch((x: unknown) => x)) as Error;
    expect(e.message).toContain("1С ответила не в формате OData: в ответе нет объекта");
  });
});

describe("что отказом не становится", () => {
  it("пустой список — это «данных нет»", async () => {
    const r = await callServer(broken('{"value":[]}').ctx, "read.analytics.get_debtors", {});
    expect(r.isError, text(r)).toBeFalsy();
    expect(r.structuredContent).toMatchObject({ totalReceivable: 0, count: 0 });
  });

  it("проведение: у действия Post пустое тело — верный ответ", async () => {
    const { conn, sent } = broken("", { READ_ONLY: "false", ODATA_WRITABLE: "true" });
    await expect(
      conn.client.action(`Document_РеализацияТоваровУслуг(guid'${id}')/Post`),
    ).resolves.toBeUndefined();
    expect(sent).toEqual(["POST"]);
  });
});

describe("создание: ответ 1С потерян, а сверка по ссылке вернула не объект", () => {
  const TOOL = "write.counterparty.create_counterparty";

  it.each(["", "null", "{}", '{"error":"upstream"}'])(
    "тело «%s» — исход неизвестен, второго POST нет, следующий повтор находит объект",
    async (body) => {
      const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_RETRIES: "0" });
      const inner = globalThis.fetch;
      let posts = 0;
      let garbage = true;
      vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) => {
        if (init?.method === "POST") {
          posts += 1;
          throw Object.assign(new Error("aborted"), { name: "AbortError" });
        }
        return posts && garbage && /\(guid'/.test(decodeURIComponent(String(url)))
          ? new Response(body, { status: 200 })
          : inner(url, init);
      });
      const args = { name: "Ромашка" };
      const preview = await callServer(fake.ctx, TOOL, args);
      const confirm = { ...args, confirm: true, operationId: preview.structuredContent?.["operationId"] };
      expect((await callServer(fake.ctx, TOOL, confirm)).isError).toBe(true);
      const repeat = await callServer(fake.ctx, TOOL, confirm);
      expect(repeat.isError, text(repeat)).toBe(true);
      expect(text(repeat)).toContain("Новый предпросмотр не делайте");
      expect(text(repeat)).toContain("тем же operationId");
      expect(posts).toBe(1);
      garbage = false;
      const found = await callServer(fake.ctx, TOOL, confirm);
      expect(found.isError, text(found)).toBeFalsy();
      expect(posts).toBe(1);
    },
  );
});

it("ответ потерян, а читать созданное нельзя (RLS) — совет не делать новый предпросмотр, второго POST нет", async () => {
  const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_RETRIES: "0" });
  const inner = globalThis.fetch;
  let posts = 0;
  vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) => {
    if (init?.method === "POST") {
      posts += 1;
      throw Object.assign(new Error("aborted"), { name: "AbortError" });
    }
    return posts && /\(guid'/.test(decodeURIComponent(String(url)))
      ? new Response('{"odata.error":{"code":"20","message":{"lang":"ru","value":"Доступ запрещен"}}}', {
          status: 401,
        })
      : inner(url, init);
  });
  const TOOL = "write.counterparty.create_counterparty";
  const preview = await callServer(fake.ctx, TOOL, { name: "Ромашка" });
  const confirm = { name: "Ромашка", confirm: true, operationId: preview.structuredContent?.["operationId"] };
  await callServer(fake.ctx, TOOL, confirm);
  const repeat = await callServer(fake.ctx, TOOL, confirm);
  expect(repeat.isError).toBe(true);
  expect(text(repeat)).toContain("Нет прав");
  expect(text(repeat)).toContain("Новый предпросмотр не делайте");
  expect(posts).toBe(1);
});

it("write.operation.status: ответ не тем объектом — не «найдено»; потом 404 — «нет», запись создаётся один раз", async () => {
  const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_RETRIES: "0" });
  const inner = globalThis.fetch;
  let answer: Response | undefined;
  let posts = 0;
  vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) => {
    if (init?.method === "POST") {
      posts += 1;
      if (posts === 1) throw Object.assign(new Error("aborted"), { name: "AbortError" });
      return inner(url, init);
    }
    return posts === 1 && /\(guid'/.test(decodeURIComponent(String(url)))
      ? answer!.clone()
      : inner(url, init);
  });
  const TOOL = "write.counterparty.create_counterparty";
  const preview = await callServer(fake.ctx, TOOL, { name: "Ромашка" });
  const operationId = preview.structuredContent?.["operationId"];
  const confirm = { name: "Ромашка", confirm: true, operationId };
  answer = new Response("{}", { status: 404 });
  expect((await callServer(fake.ctx, TOOL, confirm)).isError).toBe(true);
  for (const body of ["{}", '{"error":"upstream"}', `{"Ref_Key":"${id}"}`]) {
    answer = new Response(body, { status: 200 });
    const status = await callServer(fake.ctx, "write.operation.status", { operationId });
    expect(status.isError, text(status)).toBe(true);
    expect(text(status)).toContain("Новый предпросмотр не делайте");
  }
  answer = new Response(
    JSON.stringify({ "odata.error": { code: "9", message: { value: "Экземпляр сущности не найден" } } }),
    {
      status: 404,
    },
  );
  const absent = await callServer(fake.ctx, "write.operation.status", { operationId });
  expect(absent.structuredContent).toMatchObject({ status: "not_found", retrySafe: true });
  expect((await callServer(fake.ctx, TOOL, confirm)).structuredContent).toMatchObject({ created: true });
  expect(posts).toBe(2);
});

it("создание: ответ 200 без назначенной ссылки — исход неизвестен, а не «создано»", async () => {
  const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_RETRIES: "0" });
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) =>
    init?.method === "POST" ? new Response("{}", { status: 200 }) : inner(url, init),
  );
  const TOOL = "write.counterparty.create_counterparty";
  const preview = await callServer(fake.ctx, TOOL, { name: "Ромашка" });
  const r = await callServer(fake.ctx, TOOL, {
    name: "Ромашка",
    confirm: true,
    operationId: preview.structuredContent?.["operationId"],
  });
  expect(r.isError, text(r)).toBe(true);
  expect(text(r)).toMatch(/неизвестен/);
});
