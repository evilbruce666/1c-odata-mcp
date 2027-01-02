import { spawn } from "node:child_process";
import { existsSync, mkdtempSync } from "node:fs";
import { createServer, type RequestListener, type Server } from "node:http";
import type { AddressInfo } from "node:net";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { METADATA_TTL_MS, ODataClient } from "../src/odata/client.js";
import { SchemaCache } from "../src/odata/schema-cache.js";
import { logger } from "../src/logger.js";
import { withToolCall } from "../src/odata/call-context.js";

/** Описание из одного справочника: по имени видно, которое из них отдал коннектор. */
const schema = (catalog: string) =>
  '<?xml version="1.0"?><edmx:Edmx Version="1.0" xmlns:edmx="http://schemas.microsoft.com/ado/2007/06/edmx">' +
  '<edmx:DataServices><Schema Namespace="StandardODATA" xmlns="http://schemas.microsoft.com/ado/2009/11/edm">' +
  `<EntityType Name="${catalog}"><Key><PropertyRef Name="Ref_Key"/></Key>` +
  '<Property Name="Ref_Key" Type="Edm.Guid" Nullable="false"/></EntityType>' +
  `<EntityContainer Name="C"><EntitySet Name="${catalog}" EntityType="StandardODATA.${catalog}"/></EntityContainer>` +
  "</Schema></edmx:DataServices></edmx:Edmx>";

/** 1С, которая отвечает на $metadata, когда скажет тест. */
function manual1C() {
  const pending: Array<(r: Response) => void> = [];
  vi.stubGlobal(
    "fetch",
    vi.fn(
      (_url: string, init: RequestInit) =>
        new Promise<Response>((resolve, reject) => {
          pending.push(resolve);
          init.signal?.addEventListener("abort", () =>
            reject(Object.assign(new Error("aborted"), { name: "AbortError" })),
          );
        }),
    ),
  );
  const answer = async (i: number, r: Response) => {
    await vi.waitFor(() => expect(pending.length).toBeGreaterThan(i));
    pending[i]!(r);
  };
  return {
    requests: () => pending.length,
    ok: (i: number, catalog: string) => answer(i, new Response(schema(catalog), { status: 200 })),
    fail: (i: number) => answer(i, new Response("{}", { status: 503 })),
  };
}

const client = (behavior: object = {}, baseUrl = "http://localhost/odata/") =>
  new ODataClient(
    { name: "t", baseUrl, username: "u", password: "p", writable: true } as never,
    { readOnly: true, writeJournalDir: "/nonexistent", retries: 0, timeoutMs: 30_000, ...behavior } as never,
  );
const names = (m: { entities: ReadonlyMap<string, unknown> }) => [...m.entities.keys()];
const settle = () => new Promise((r) => setTimeout(r, 20));

let server: Server | undefined;
async function listen(handler: RequestListener): Promise<string> {
  server = createServer(handler);
  await new Promise<void>((r) => server!.listen(0, "127.0.0.1", r));
  return `http://127.0.0.1:${(server.address() as AddressInfo).port}/odata/standard.odata/`;
}

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  server?.closeAllConnections();
  server?.close();
  server = undefined;
});

describe("описание базы загружается одно на всех", () => {
  it("health_check во время загрузки ждёт её, второй запрос не уходит", async () => {
    const base = manual1C();
    // Предел в один запрос: вторая загрузка получила бы busy.
    const c = client({ maxConcurrentRequests: 1, queueTimeoutMs: 50 });
    const report = c.getMetadata();
    const check = c.refreshMetadata();
    await settle();
    expect(base.requests()).toBe(1);
    await base.ok(0, "Catalog_А");
    expect(names(await report)).toEqual(["Catalog_А"]);
    expect(await check).toBe(await report);
  });

  it("описание уже есть: health_check качает новое, отчёты тем временем работают на прежнем", async () => {
    const base = manual1C();
    const c = client();
    const first = c.getMetadata();
    await base.ok(0, "Catalog_А");
    await first;
    const check = c.refreshMetadata();
    expect(names(await c.getMetadata())).toEqual(["Catalog_А"]);
    await base.ok(1, "Catalog_Б");
    expect(names(await check)).toEqual(["Catalog_Б"]);
    expect(names(await c.getMetadata())).toEqual(["Catalog_Б"]);
    expect(base.requests()).toBe(2);
  });

  it("health_check не удался: он отвечает ошибкой, отчёты работают на прежнем описании", async () => {
    vi.spyOn(logger, "warn").mockImplementation(() => undefined);
    const base = manual1C();
    const c = client();
    const first = c.getMetadata();
    await base.ok(0, "Catalog_А");
    await first;
    const check = expect(c.refreshMetadata()).rejects.toMatchObject({ kind: "server" });
    await base.fail(1);
    await check;
    expect(names(await c.getMetadata())).toEqual(["Catalog_А"]);
    expect(base.requests()).toBe(2);
  });

  it("первая загрузка не удалась: следующий вызов начинает новую", async () => {
    const base = manual1C();
    const c = client();
    const failed = expect(c.getMetadata()).rejects.toMatchObject({ kind: "server" });
    await base.fail(0);
    await failed;
    const second = c.getMetadata();
    await base.ok(1, "Catalog_А");
    expect(names(await second)).toEqual(["Catalog_А"]);
  });

  it("фоновое обновление, health_check и проверка «не опубликован» — одна загрузка", async () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    const base = manual1C();
    const c = client();
    const first = c.getMetadata();
    await base.ok(0, "Catalog_А");
    await first;
    vi.setSystemTime(Date.now() + METADATA_TTL_MS + 1);
    expect(names(await c.getMetadata())).toEqual(["Catalog_А"]);
    const check = c.refreshMetadata();
    const recheck = c.refreshIfOlderThan(60_000);
    await settle();
    expect(base.requests()).toBe(2);
    await base.ok(1, "Catalog_Б");
    expect(await recheck).toBe(true);
    expect(names(await check)).toEqual(["Catalog_Б"]);
  });

  describe("два логина к одной базе", () => {
    const pair = (o: { password?: string; run?: () => Promise<unknown> } = {}) => {
      const schema = new SchemaCache();
      const conn = (name: string, password = "p") =>
        ({
          name,
          baseUrl: "http://localhost/odata/",
          username: name,
          password,
          passwordCommand: "x",
        }) as never;
      const behavior = {
        readOnly: true,
        writeJournalDir: "/nonexistent",
        retries: 0,
        timeoutMs: 30_000,
      } as never;
      return [
        new ODataClient(conn("a", o.password), behavior, { run: o.run } as never, schema),
        new ODataClient(conn("b"), behavior, {}, schema),
      ] as const;
    };

    it("1С сломалась: второй получает тот же ответ сразу, а не ждёт свою очередь", async () => {
      const base = manual1C();
      const [a, b] = pair();
      const both = Promise.allSettled([a.getMetadata(), b.getMetadata()]);
      await base.fail(0);
      expect((await both).map((r) => r.status)).toEqual(["rejected", "rejected"]);
      expect(base.requests()).toBe(1);
    });

    it("объект только что опубликован, схему перечитывает другой: ждём его", async () => {
      vi.useFakeTimers({ toFake: ["Date"] });
      const base = manual1C();
      const [a, b] = pair();
      const first = a.getMetadata();
      await base.ok(0, "Catalog_А");
      await first;
      vi.setSystemTime(Date.now() + 120_000);
      const both = Promise.all([a.refreshIfOlderThan(60_000), b.refreshIfOlderThan(60_000)]);
      await base.ok(1, "Catalog_Б");
      expect(await both).toEqual([true, true]);
      expect(names(await b.getMetadata())).toEqual(["Catalog_Б"]);
      expect(base.requests()).toBe(2);
    });

    it("перечитать не удалось: этот логин ждёт минуту, другой пробует сам", async () => {
      vi.useFakeTimers({ toFake: ["Date"] });
      const base = manual1C();
      const [a, b] = pair();
      const first = a.getMetadata();
      await base.ok(0, "Catalog_А");
      await first;
      vi.setSystemTime(Date.now() + 120_000);
      const failed = a.refreshIfOlderThan(60_000);
      await base.fail(1);
      expect(await failed).toBe(false);
      expect(await a.refreshIfOlderThan(60_000)).toBe(false);
      const second = b.refreshIfOlderThan(60_000);
      await base.ok(2, "Catalog_Б");
      expect(await second).toBe(true);
    });

    it("команда пароля не работает, схема устарела: команда запускается один раз, а не на каждый вызов", async () => {
      vi.useFakeTimers({ toFake: ["Date"] });
      const base = manual1C();
      const run = vi.fn(async () => ({ code: 1, stdout: "" }));
      const [a, b] = pair({ password: "", run });
      const first = b.getMetadata();
      await base.ok(0, "Catalog_А");
      await first;
      vi.setSystemTime(Date.now() + METADATA_TTL_MS + 1);
      for (let i = 0; i < 5; i++) {
        await a.getMetadata();
        await settle();
      }
      expect(run).toHaveBeenCalledTimes(1);
      void b.getMetadata();
      await settle();
      expect(base.requests(), "другой логин схему обновляет").toBe(2);
    });
  });

  it("отмена начавшего загрузку не отменяет её остальным", async () => {
    const base = manual1C();
    const c = client();
    const cancel = new AbortController();
    const started = withToolCall({ signal: cancel.signal, deadlineMs: 0 }, () => c.refreshMetadata());
    const cancelled = expect(started).rejects.toMatchObject({ kind: "cancelled" });
    const report = c.getMetadata();
    await settle();
    cancel.abort();
    await cancelled;
    await base.ok(0, "Catalog_А");
    expect(names(await report)).toEqual(["Catalog_А"]);
    expect(base.requests()).toBe(1);
  });
});

describe("обрыв и закрытие", () => {
  it("соединение оборвалось посреди описания — названо, сколько получено", async () => {
    const url = await listen((_req, res) => {
      res.writeHead(200, { "Content-Type": "application/xml", "Content-Length": 24_000_000 });
      res.write("x".repeat(3_000_000), () => setTimeout(() => res.destroy(), 100));
    });
    const e = (await client({}, url)
      .getText("$metadata")
      .catch((x: unknown) => x)) as { kind: string; message: string };
    expect(e.kind).toBe("network");
    expect(e.message).toContain("соединение оборвалось");
    expect(e.message).toMatch(/получено 3,0 МБ из 24,0 МБ/);
  });

  it("часы ушли вперёд, но данные шли: причина — скорость, а не обрыв связи", async () => {
    vi.useFakeTimers();
    vi.stubGlobal(
      "fetch",
      vi.fn((_url: string, init: RequestInit) => {
        const body = new ReadableStream({
          start(s) {
            const t = setInterval(() => s.enqueue(new Uint8Array(1_000_000)), 30_000);
            init.signal!.addEventListener("abort", () => {
              clearInterval(t);
              // Процесс был занят: ошибка разобрана через две минуты после последней части.
              vi.setSystemTime(Date.now() + 120_000);
              s.error(Object.assign(new Error("aborted"), { name: "AbortError" }));
            });
          },
        });
        return Promise.resolve(new Response(body, { status: 200 }));
      }),
    );
    const result = client()
      .getText("$metadata")
      .catch((x: Error) => x.message);
    await vi.advanceTimersByTimeAsync(15 * 60_000);
    expect(await result).toContain("связь с сервером медленная");
  });

  it("приложение закрылось: загрузка описания прекращается, отправленная запись — нет", async () => {
    let write: AbortSignal | null | undefined;
    vi.stubGlobal(
      "fetch",
      vi.fn(async (_url: string, init: RequestInit) => {
        if (init.method === "GET")
          return new Promise<Response>((_, reject) =>
            init.signal!.addEventListener("abort", () =>
              reject(Object.assign(new Error("aborted"), { name: "AbortError" })),
            ),
          );
        write = init.signal;
        await settle();
        return new Response('{"Ref_Key":"1"}', { status: 201 });
      }),
    );
    const c = client({ readOnly: false });
    const schemaLoad = expect(c.getMetadata()).rejects.toMatchObject({ kind: "cancelled" });
    const created = c.create("Catalog_А", {});
    await vi.waitFor(() => expect(write).toBeDefined());
    c.stopLoading();
    await schemaLoad;
    await expect(created).resolves.toEqual({ Ref_Key: "1" });
    expect(write!.aborted).toBe(false);
  });
});

const entry = join(process.cwd(), "dist", "index.js");

// Собранный сервер (в CI build идёт до test); без dist — пропуск.
describe.skipIf(!existsSync(entry))("закрытие приложения", () => {
  it("процесс не живёт до конца загрузки описания", async () => {
    let asked!: () => void;
    const downloading = new Promise<void>((r) => (asked = r));
    const url = await listen((_req, res) => {
      res.writeHead(200, { "Content-Type": "application/xml", "Content-Length": 24_000_000 });
      const t = setInterval(() => res.write("x".repeat(1_000)), 50);
      res.on("close", () => clearInterval(t));
      asked();
    });
    const child = spawn(process.execPath, [entry], {
      env: {
        PATH: process.env.PATH,
        TMPDIR: mkdtempSync(join(tmpdir(), "1c-close-")),
        ODATA_BASE_URL: url,
        ODATA_USERNAME: "u",
        ODATA_PASSWORD: "p",
      },
    });
    try {
      const send = (m: object) => child.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", ...m })}\n`);
      const initialized = new Promise<void>((r) => child.stdout.once("data", () => r()));
      send({
        id: 1,
        method: "initialize",
        params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "t", version: "1" } },
      });
      await initialized;
      send({ method: "notifications/initialized" });
      send({ id: 2, method: "tools/call", params: { name: "read.system.health_check", arguments: {} } });
      await downloading;
      const exited = new Promise<number | null>((r) => child.once("exit", r));
      child.stdin.end();
      const late = new Promise<string>((r) => setTimeout(() => r("не вышел за 5 с"), 5_000));
      expect(await Promise.race([exited, late])).toBe(0);
    } finally {
      child.kill("SIGKILL");
    }
  });
});
