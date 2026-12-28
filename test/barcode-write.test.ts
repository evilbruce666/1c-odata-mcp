import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Штрихкод в create_nomenclature и update_nomenclature, дубль артикула по uniqueArticle (живые rtl и utm,
 * 17.12.2026). Запись регистра — со всеми полями ключа (иначе 1С отвечает 500); штрихкод у другой позиции — отказ до
 * записи; сбой записи штрихкода после создания позиции — ошибка с советом повторить подтверждение, и повтор не
 * создаёт вторую позицию, а дописывает штрихкод. Без новых параметров вызовы прежние (нормы запросов не менялись).
 */

const ITEM = "aaaaaaaa-0000-4000-8000-000000000f01";
const OTHER = "aaaaaaaa-0000-4000-8000-000000000f02";
const EMPTY = "00000000-0000-0000-0000-000000000000";
const BC = "2000009990017";
const REG = "InformationRegister_ШтрихкодыНоменклатуры";

const dirs: string[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

function setup(
  schema: FakeSchema,
  o: {
    barcodes?: Array<Record<string, unknown>>;
    articles?: Array<Record<string, unknown>>;
    failRegister?: number;
  } = {},
) {
  const dir = mkdtempSync(join(tmpdir(), "1c-odata-barcode-"));
  dirs.push(dir);
  const barcodes = [...(o.barcodes ?? [])];
  let failures = o.failRegister ?? 0;
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_REQUIRE_PREVIEW: "false",
      ODATA_WRITE_JOURNAL_DIR: dir,
    },
    {
      schema,
      data: (q) => {
        if (q.fn) return undefined;
        const f = q.params.get("$filter") ?? "";
        if (q.base === REG) return barcodes.filter((b) => f.includes(String(b["Штрихкод"])));
        if (q.base === "Catalog_Номенклатура" && f.includes("Артикул")) return o.articles ?? [];
        return undefined;
      },
    },
  );
  const posts: Array<{ set: string; body: Record<string, unknown> }> = [];
  const patches: Array<Record<string, unknown>> = [];
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = decodeURIComponent(
      typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
    );
    const method = (init?.method ?? "GET").toUpperCase();
    const set = /odata\/standard\.odata\/([^?(]+)/.exec(url)?.[1] ?? "";
    if (method === "PATCH") patches.push(JSON.parse(String(init?.body)) as Record<string, unknown>);
    if (method === "POST") {
      const body = JSON.parse(String(init?.body)) as Record<string, unknown>;
      if (set === REG && failures > 0) {
        failures--;
        return new Response(JSON.stringify({ "odata.error": { message: { value: "сбой" } } }), {
          status: 500,
        });
      }
      posts.push({ set, body });
      if (set === REG) barcodes.push(body);
    }
    return inner(input, init);
  });
  const call = async (name: string, args: Record<string, unknown>) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name, arguments: args })) as {
      isError?: boolean;
      structuredContent?: Record<string, unknown>;
      content: { text: string }[];
    };
    return { ...r, sc: r.structuredContent ?? {}, text: r.content.map((c) => c.text).join("") };
  };
  return { call, posts, patches, fake, barcodes };
}

const CREATE = "write.catalog.create_nomenclature";
const UPDATE = "write.catalog.update_nomenclature";
const retailItem = { name: "Туфли", accountsFromRef: OTHER };

describe("штрихкод при создании позиции", () => {
  it("Розница: позиция, затем запись регистра со всеми полями ключа; в предпросмотре — заметка", async () => {
    const s = setup("rtl30");
    const preview = await s.call(CREATE, { ...retailItem, barcode: BC });
    expect(preview.isError, preview.text.slice(0, 400)).toBeFalsy();
    expect(JSON.stringify(preview.sc["notes"])).toContain(BC);
    const done = await s.call(CREATE, {
      ...retailItem,
      barcode: BC,
      confirm: true,
      operationId: preview.sc["operationId"],
    });
    expect(done.isError, done.text.slice(0, 400)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Catalog_Номенклатура", REG]);
    expect(s.posts[1]!.body).toEqual({
      Штрихкод: BC,
      Номенклатура_Key: preview.sc["ref"],
      Характеристика_Key: EMPTY,
      Партия_Key: EMPTY,
      ЕдиницаИзмерения_Key: EMPTY,
    });
    expect(JSON.parse(done.text)).toEqual(done.sc);
    expect(s.fake.violations).toEqual([]);
  });

  it("штрихкод у другой позиции, дубль артикула по uniqueArticle — отказ без записи", async () => {
    const s = setup("rtl30", {
      barcodes: [{ Штрихкод: BC, Номенклатура_Key: OTHER }],
      articles: [{ Ref_Key: OTHER, Description: "Сапоги" }],
    });
    const bc = await s.call(CREATE, { ...retailItem, barcode: BC });
    expect(bc.isError).toBe(true);
    expect(bc.text).toContain(OTHER);
    const art = await s.call(CREATE, { ...retailItem, article: "A-1", uniqueArticle: true });
    expect(art.isError).toBe(true);
    expect(art.text).toContain("Сапоги");
    // Без uniqueArticle дубль артикула не проверяется — прежнее поведение.
    const plain = await s.call(CREATE, { ...retailItem, article: "A-1" });
    expect(plain.isError, plain.text.slice(0, 300)).toBeFalsy();
    expect(s.posts).toEqual([]);
  });

  it("сбой записи штрихкода: ошибка с советом повторить; повтор не создаёт вторую позицию и дописывает штрихкод", async () => {
    const s = setup("rtl30", { failRegister: 1 });
    const preview = await s.call(CREATE, { ...retailItem, barcode: BC });
    const args = { ...retailItem, barcode: BC, confirm: true, operationId: preview.sc["operationId"] };
    const first = await s.call(CREATE, args);
    expect(first.isError).toBe(true);
    expect(first.text).toContain("Записано: номенклатура");
    expect(first.text).toContain("тем же operationId");
    const second = await s.call(CREATE, args);
    expect(second.isError, second.text.slice(0, 400)).toBeFalsy();
    expect(s.posts.filter((p) => p.set === "Catalog_Номенклатура")).toHaveLength(1);
    expect(s.barcodes).toEqual([
      expect.objectContaining({ Штрихкод: BC, Номенклатура_Key: preview.sc["ref"] }),
    ]);
  });

  it("Бухгалтерия без опубликованного регистра — отказ до создания позиции", async () => {
    const s = setup("bp30");
    const r = await s.call(CREATE, { name: "Товар", barcode: BC });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Штрихкоды номенклатуры");
    expect(s.posts).toEqual([]);
  });
});

describe("штрихкод при правке позиции", () => {
  it("УТ: только штрихкод — запись регистра без PATCH позиции; повтор — уже есть, не пишется", async () => {
    const s = setup("ut11");
    const r = await s.call(UPDATE, { ref: ITEM, barcode: BC, confirm: true });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(s.patches).toEqual([]);
    expect(s.posts).toEqual([
      {
        set: REG,
        body: {
          Штрихкод: BC,
          Номенклатура_Key: ITEM,
          Характеристика_Key: EMPTY,
          Серия_Key: EMPTY,
          Упаковка_Key: EMPTY,
        },
      },
    ]);
    const again = await s.call(UPDATE, { ref: ITEM, barcode: BC, confirm: true });
    expect(again.isError).toBeFalsy();
    expect(again.text).toContain("уже есть");
    expect(s.posts).toHaveLength(1);
  });

  it("штрихкод у другой позиции — отказ; предпросмотр ничего не пишет", async () => {
    const s = setup("ut11", { barcodes: [{ Штрихкод: BC, Номенклатура_Key: OTHER }] });
    const r = await s.call(UPDATE, { ref: ITEM, barcode: BC });
    expect(r.isError).toBe(true);
    const free = setup("ut11");
    const preview = await free.call(UPDATE, { ref: ITEM, barcode: BC });
    expect(preview.isError).toBeFalsy();
    expect(preview.text).toContain("запишется");
    expect([...s.posts, ...free.posts, ...free.patches]).toEqual([]);
  });
});
