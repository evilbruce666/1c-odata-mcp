import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../../src/mcp/server.js";
import { fake1C, type FakeSchema } from "./fake-1c.js";

export type Row = Record<string, unknown>;
export const g = (p: string, n: number) => `${p.repeat(8)}-0000-4000-8000-${String(n).padStart(12, "0")}`;
export const EMPTY = "00000000-0000-0000-0000-000000000000";

/**
 * Поддельная 1С с памятью: таблицы, отбор по «eq» (и, или), запись и движения документа. Схему запросов и тела записи
 * проверяет fake1C (violations). Для документов, где важно, что записано и что прочитано обратно.
 */
export function mini1C(
  schema: FakeSchema,
  db: Record<string, Row[]>,
  /** Движения: «Регистр|ссылка документа» → записи; остатки: «Регистр/Balance» → строки (на дату — «Регистр/Balance@Period»). */
  registers: Record<string, Row[]> = {},
  /** Что 1С меняет в записанном объекте (например, стирает принципала). */
  onSave: (set: string, body: Row) => Row = (_, b) => b,
) {
  const pick = (rows: Row[], filter: string) =>
    rows.filter((r) =>
      filter.split(" and ").every((part) =>
        part.split(" or ").some((c) => {
          const until = /([\wА-Яа-яЁё]+) le datetime'([^']+)'/.exec(c);
          if (until) return String(r[until[1]!]) <= until[2]!;
          const m = /([\wА-Яа-яЁё]+) eq (?:cast\()?(?:guid)?('?)([^')]*)\2/.exec(c);
          return !m || !(m[1]! in r) || String(r[m[1]!]).toLowerCase() === m[3]!.toLowerCase();
        }),
      ),
    );
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_RETRIES: "0",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-mini-")),
    },
    {
      schema,
      data: (q) => {
        if (q.fn)
          return (
            (q.args["Period"] && registers[`${q.base}/${q.fn}@Period`]) ||
            (registers[`${q.base}/${q.fn}`] ?? [])
          );
        return db[q.base] ? pick(db[q.base]!, q.params.get("$filter") ?? "") : [];
      },
    },
  );
  const writes: Array<{ method: string; set: string; body: Row }> = [];
  const inner = globalThis.fetch;
  const json = (status: number, body: unknown) =>
    new Response(JSON.stringify(body), { status, headers: { "Content-Type": "application/json" } });
  vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
    const method = init?.method ?? "GET";
    const path = decodeURIComponent(String(input)).replace(/^.*?standard\.odata\//, "");
    const set = /^[^(?/]+/.exec(path)![0];
    const recorder = /^[^(]+\(Recorder='([^']+)'/.exec(path)?.[1];
    if (recorder) {
      const rows = registers[`${set}|${recorder}`] ?? [];
      return rows.length ? json(200, { RecordSet: rows }) : json(404, {});
    }
    const ref = /^[^(]+\(guid'([^']+)'\)/.exec(path)?.[1];
    if (method === "GET" && ref) {
      const row = db[set]?.find((r) => r["Ref_Key"] === ref);
      return row ? json(200, row) : json(404, {});
    }
    const res = await inner(input, init);
    if (method === "GET" || !res.ok) return res;
    const body = JSON.parse(String(init?.body)) as Row;
    writes.push({ method, set, body });
    if (method === "POST") {
      const saved = onSave(set, { DeletionMark: false, Posted: false, ...body });
      (db[set] ??= []).push(saved);
      return json(201, saved);
    }
    return json(
      200,
      Object.assign(
        db[set]!.find((r) => r["Ref_Key"] === ref)!,
        body,
      ),
    );
  });
  const call = async (name: string, args: Row) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name, arguments: args })) as {
      isError?: boolean;
      structuredContent?: Row;
      content: { text: string }[];
    };
    const sc = r.structuredContent ?? {};
    return {
      isError: !!r.isError,
      sc,
      text: r.content.map((c) => c.text).join(""),
      payload: (sc["payload"] ?? {}) as Row & Record<string, Row[]>,
      notes: ((sc["notes"] as string[] | undefined) ?? []).join("\n"),
    };
  };
  /** Предпросмотр и подтверждение. */
  const run = async (name: string, args: Row) => {
    const p = await call(name, args);
    return p.isError ? p : call(name, { ...args, confirm: true, operationId: p.sc["operationId"] });
  };
  return { call, run, writes, db, fake };
}
