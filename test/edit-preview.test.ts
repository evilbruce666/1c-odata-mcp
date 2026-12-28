import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C } from "./helpers/fake-1c.js";
import { gateRow } from "./helpers/gate-matrix.js";

/**
 * Правка и проведение — только после предпросмотра (ODATA_REQUIRE_PREVIEW, по умолчанию включено). До 1.8 confirm=true
 * первым вызовом выполнялся сразу, а operationId у проведения без версии молча не действовал.
 */
const REF = "11111111-1111-4111-8111-111111111111";
const SET = "Catalog_Контрагенты";
type Row = Record<string, unknown>;

afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

function setup(env: Record<string, string> = {}, onPatch?: () => Response | undefined) {
  const row: Row = {
    Ref_Key: REF,
    Description: "Старое",
    Комментарий: "",
    DataVersion: "AAAAAAAAAAE=",
    Posted: false,
  };
  const fake = fake1C({
    READ_ONLY: "false",
    ODATA_WRITABLE: "true",
    ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-edit-")),
    ...env,
  });
  const writes: Row[] = [];
  const inner = globalThis.fetch;
  const json = (b: unknown) =>
    new Response(JSON.stringify(b), { status: 200, headers: { "Content-Type": "application/json" } });
  vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
    const url = decodeURIComponent(String(input));
    if (!url.includes(`guid'${REF}'`)) return inner(input, init);
    if (init?.method === "PATCH" || init?.method === "POST") {
      const body = init.body ? (JSON.parse(String(init.body)) as Row) : { url };
      writes.push(body);
      const broken = onPatch?.();
      if (broken) return broken;
      if (init.method === "PATCH") Object.assign(row, body);
      else row["Posted"] = url.includes("/Post?");
      row["DataVersion"] = `AAAAAAAAAA${writes.length}=`;
    }
    return json(row);
  });
  const call = async (name: string, args: Row) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = await client.callTool({ name, arguments: args });
    return {
      isError: r.isError === true,
      sc: (r.structuredContent ?? {}) as Row,
      text: (r.content as { text: string }[]).map((c) => c.text).join(""),
    };
  };
  return { call, writes, row, fake };
}
const EDIT = "write.entity.update_entity";
const args = { entitySet: SET, ref: REF, fields: { Description: "Новое" } };

describe("матрица: подтверждение без предпросмотра", () => {
  it.each(["bp30", "ut11", "rtl30", "ka26"] as const)(
    "%s: ни один инструмент записи не пишет",
    async (schema) => {
      const sets = ["Catalog_Контрагенты", "Document_РеализацияТоваровУслуг"];
      const row = await gateRow(schema, [], sets, undefined, true, true);
      expect(Object.keys(row).length).toBeGreaterThan(60);
      const wrote = Object.entries(row).filter(([, c]) => c.writes > 0 || !c.isError);
      expect(wrote.map(([k]) => k)).toEqual([]);
    },
  );
});

describe("подтверждение привязано к предпросмотру", () => {
  it("предпросмотр → подтверждение; operationId и dataVersion — в ответе", async () => {
    const s = setup();
    const p = await s.call(EDIT, args);
    expect(p.sc).toMatchObject({ dryRun: true, dataVersion: "AAAAAAAAAAE=" });
    const d = await s.call(EDIT, { ...args, confirm: true, operationId: p.sc["operationId"] });
    expect(d.isError, d.text).toBe(false);
    expect(d.sc).toMatchObject({ updated: true, operationId: p.sc["operationId"] });
    const status = await s.call("write.operation.status", { operationId: p.sc["operationId"] });
    expect(status.sc["status"]).toBe("succeeded");
  });

  it("другие аргументы, чужой и неизвестный operationId — отказ, в 1С ничего не ушло", async () => {
    const s = setup();
    const p = await s.call(EDIT, args);
    const operationId = p.sc["operationId"];
    for (const [name, a] of [
      [EDIT, { ...args, fields: { Description: "Подмена" }, operationId }],
      ["write.entity.mark_for_deletion", { entitySet: SET, ref: REF, operationId }],
      [EDIT, { ...args, operationId: "22222222-2222-4222-8222-222222222222" }],
      [EDIT, args],
    ] as const) {
      const r = await s.call(name, { ...a, confirm: true });
      expect(r.isError, r.text).toBe(true);
      expect(r.text).toMatch(/предпросмотр|dry-run/i);
    }
    expect(s.writes).toEqual([]);
  });

  it("проведение без версии: сначала предпросмотр, operationId действует", async () => {
    const s = setup();
    const post = { entitySet: "Document_РеализацияТоваровУслуг", ref: REF };
    const POST = "write.document.post_document";
    expect((await s.call(POST, { ...post, confirm: true })).isError).toBe(true);
    const p = await s.call(POST, post);
    const other = await s.call(POST, {
      ...post,
      post: false,
      confirm: true,
      operationId: p.sc["operationId"],
    });
    expect(other.isError).toBe(true);
    expect(s.writes).toEqual([]);
    const d = await s.call(POST, { ...post, confirm: true, operationId: p.sc["operationId"] });
    expect(d.isError, d.text).toBe(false);
    expect(s.writes).toHaveLength(1);
  });

  it("таймаут: повтор с тем же operationId не блокируется, статус честный", async () => {
    let fail = true;
    const s = setup({}, () => (fail ? new Response("", { status: 503 }) : undefined));
    const p = await s.call(EDIT, args);
    const confirm = { ...args, confirm: true, operationId: p.sc["operationId"] };
    expect((await s.call(EDIT, confirm)).isError).toBe(true);
    const status = await s.call("write.operation.status", { operationId: p.sc["operationId"] });
    expect(status.sc).toMatchObject({ status: "unverifiable", retrySafe: true });
    fail = false;
    expect((await s.call(EDIT, confirm)).isError).toBe(false);
    expect(s.row["Description"]).toBe("Новое");
  });

  it.each([
    [EDIT, args],
    ["write.document.post_document", { entitySet: "Document_РеализацияТоваровУслуг", ref: REF, post: true }],
  ])(
    "%s: одновременный повтор — «ещё выполняется», запись одна; после ответа повтор снова можно",
    async (tool, a) => {
      // Прежние тесты повторяли подтверждение только после ответа.
      const s = setup();
      const p = await s.call(tool, a);
      const confirm = { ...a, confirm: true, operationId: p.sc["operationId"] };
      const both = await Promise.all([s.call(tool, confirm), s.call(tool, confirm)]);
      expect(both.map((r) => r.isError).sort()).toEqual([false, true]);
      expect(both.find((r) => r.isError)!.text).toContain("ещё выполняется");
      expect(s.writes).toHaveLength(1);
      expect((await s.call(tool, confirm)).text).not.toContain("ещё выполняется");
    },
  );

  it("срок предпросмотра действует; повтора уже отправленной правки не касается", async () => {
    let fail = true;
    const s = setup({ ODATA_WRITE_PREVIEW_MAX_AGE: "5" }, () =>
      fail ? new Response("", { status: 503 }) : undefined,
    );
    const now = Date.now();
    const old = await s.call(EDIT, args);
    const sent = await s.call(EDIT, args);
    await s.call(EDIT, { ...args, confirm: true, operationId: sent.sc["operationId"] });
    fail = false;
    vi.spyOn(Date, "now").mockReturnValue(now + 6 * 60_000);
    const stale = await s.call(EDIT, { ...args, confirm: true, operationId: old.sc["operationId"] });
    expect(stale.isError).toBe(true);
    expect(stale.text).toContain("ODATA_WRITE_PREVIEW_MAX_AGE");
    const again = await s.call(EDIT, { ...args, confirm: true, operationId: sent.sc["operationId"] });
    vi.restoreAllMocks();
    expect(again.isError, again.text).toBe(false);
  });

  it.each([
    ["чужая версия, до 1С не дошло", {}, { expectedDataVersion: "AAAAAAAAAA9=" }],
    ["1С отклонила", { reject: true }, {}],
  ] as const)("отклонённое подтверждение срок предпросмотра не снимает: %s", async (_n, how, extra) => {
    let reject = "reject" in how;
    const s = setup({ ODATA_WRITE_PREVIEW_MAX_AGE: "5" }, () =>
      reject ? new Response("", { status: 400 }) : undefined,
    );
    const p = await s.call(EDIT, args);
    const confirm = { ...args, confirm: true, operationId: p.sc["operationId"] };
    expect((await s.call(EDIT, { ...confirm, ...extra })).isError).toBe(true);
    reject = false;
    const sent = s.writes.length;
    vi.spyOn(Date, "now").mockReturnValue(Date.now() + 6 * 60_000);
    const late = await s.call(EDIT, confirm);
    vi.restoreAllMocks();
    expect(late.isError).toBe(true);
    expect(late.text).toContain("ODATA_WRITE_PREVIEW_MAX_AGE");
    expect(s.writes).toHaveLength(sent);
  });

  it("каталог журнала недоступен: причина названа; без обязательного предпросмотра показ работает", async () => {
    const file = join(mkdtempSync(join(tmpdir(), "1c-edit-")), "file");
    writeFileSync(file, "");
    const env = { ODATA_WRITE_JOURNAL_DIR: join(file, "journal") };
    const refused = await setup(env).call(EDIT, args);
    expect(refused.isError).toBe(true);
    expect(refused.text).toContain("ODATA_WRITE_JOURNAL_DIR");
    vi.unstubAllGlobals();
    const free = await setup({ ...env, ODATA_REQUIRE_PREVIEW: "false" }).call(EDIT, args);
    expect(free.isError, free.text).toBe(false);
    expect(free.sc).not.toHaveProperty("operationId");
  });

  it("ODATA_REQUIRE_PREVIEW=false — запись первым вызовом, как раньше; неверный operationId и тогда отказ", async () => {
    const s = setup({ ODATA_REQUIRE_PREVIEW: "false" });
    const wrong = await s.call(EDIT, {
      ...args,
      confirm: true,
      operationId: "22222222-2222-4222-8222-222222222222",
    });
    expect(wrong.isError).toBe(true);
    expect(s.writes).toEqual([]);
    expect((await s.call(EDIT, { ...args, confirm: true })).isError).toBe(false);
  });

  it("запись выключена: предпросмотр работает, подтверждение называет причину, а не просит предпросмотр", async () => {
    const s = setup({ READ_ONLY: "true" });
    const p = await s.call(EDIT, args);
    expect(p.isError, p.text).toBe(false);
    expect(p.sc).not.toHaveProperty("operationId");
    const d = await s.call(EDIT, { ...args, confirm: true });
    expect(d.text).toContain("только-чтение");
  });
});

describe("expectedDataVersion", () => {
  it("объект изменили после предпросмотра — отказ до записи; версию можно добавить при подтверждении", async () => {
    const s = setup();
    const p = await s.call(EDIT, args);
    const confirm = {
      ...args,
      confirm: true,
      operationId: p.sc["operationId"],
      expectedDataVersion: p.sc["dataVersion"],
    };
    s.row["DataVersion"] = "AAAAAAAAAAI=";
    const r = await s.call(EDIT, confirm);
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Объект изменили после предпросмотра");
    expect(s.writes).toEqual([]);
    s.row["DataVersion"] = "AAAAAAAAAAE=";
    expect((await s.call(EDIT, confirm)).isError).toBe(false);
  });

  it("предпросмотр с устаревшей версией — тоже отказ", async () => {
    const s = setup();
    const r = await s.call(EDIT, { ...args, expectedDataVersion: "AAAAAAAAAAI=" });
    expect(r.isError).toBe(true);
  });
});
