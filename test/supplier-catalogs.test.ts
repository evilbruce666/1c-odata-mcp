import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Номер ГТД и характеристика (живые rtl, ip, utm — 17.12.2026). Номер: Розница и Бухгалтерия — только код, части
 * 1С выделяет сама; УТ — регистрационный номер, номер товара, тип и страна задаются явно. Двойник — отказ со
 * ссылкой. Характеристика — только Розница и УНФ: владелец составной, флаг учёта выключен — отказ с подсказкой.
 */

const ITEM = "aaaaaaaa-0000-4000-8000-000000000e01";
const OFF = "aaaaaaaa-0000-4000-8000-000000000e02";
const TWIN = "aaaaaaaa-0000-4000-8000-000000000e03";
const CN = "aaaaaaaa-0000-4000-8000-000000000e04";
const NUMBER = "10702070/171226/0000001/001";

const dirs: string[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

function setup(
  schema: FakeSchema,
  o: { gtd?: Array<Record<string, unknown>>; chars?: Array<Record<string, unknown>> } = {},
) {
  const dir = mkdtempSync(join(tmpdir(), "1c-odata-supplier-"));
  dirs.push(dir);
  const fake = fake1C(
    { READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_WRITE_JOURNAL_DIR: dir },
    {
      schema,
      data: (q) => {
        if (q.fn) return undefined;
        if (q.base === "Catalog_НомераГТД") return o.gtd ?? [];
        if (q.base === "Catalog_ХарактеристикиНоменклатуры") return o.chars ?? [];
        if (q.base === "Catalog_СтраныМира") return [{ Ref_Key: CN, Code: "156", Description: "КИТАЙ" }];
        if (q.base === "Catalog_Номенклатура")
          return [
            {
              Ref_Key: ITEM,
              Description: "Туфли",
              IsFolder: false,
              DeletionMark: false,
              ИспользоватьХарактеристики: true,
            },
            {
              Ref_Key: OFF,
              Description: "Сумка",
              IsFolder: false,
              DeletionMark: false,
              ИспользоватьХарактеристики: false,
            },
          ];
        return undefined;
      },
    },
  );
  const posts: Array<{ set: string; body: Record<string, unknown> }> = [];
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = decodeURIComponent(
      typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
    );
    if ((init?.method ?? "GET").toUpperCase() === "POST")
      posts.push({
        set: /odata\/standard\.odata\/([^?(]+)/.exec(url)?.[1] ?? "",
        body: JSON.parse(String(init?.body)) as Record<string, unknown>,
      });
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
  const run = async (name: string, args: Record<string, unknown>) => {
    const preview = await call(name, args);
    if (preview.isError) return preview;
    return call(name, { ...args, confirm: true, operationId: preview.sc["operationId"] });
  };
  return { call, run, posts, fake };
}

const GTD = "write.catalog.create_customs_declaration";
const CHAR = "write.catalog.create_characteristic";

describe("номер ГТД по конфигурациям", () => {
  it("Розница: только код и комментарий-описание — части номера 1С выделяет сама", async () => {
    const s = setup("rtl30");
    const r = await s.run(GTD, { number: NUMBER, comment: "партия" });
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Catalog_НомераГТД"]);
    expect(s.posts[0]!.body).toMatchObject({ Code: NUMBER, Описание: "партия" });
    expect(s.posts[0]!.body).not.toHaveProperty("РегистрационныйНомер");
    expect(s.fake.violations).toEqual([]);
  });

  it("Бухгалтерия: код и комментарий; страна — отказ (она в строке поступления)", async () => {
    const s = setup("bp30");
    const r = await s.call(GTD, { number: NUMBER, comment: "ZZ" });
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({ Code: NUMBER, Комментарий: "ZZ" });
    const country = await s.call(GTD, { number: NUMBER, country: "156" });
    expect(country.isError).toBe(true);
    expect(country.text).toContain("country");
  });

  it("УТ: регистрационный номер, номер товара, тип и страна — явно; комментарий — отказ", async () => {
    const s = setup("ut11");
    const r = await s.run(GTD, { number: NUMBER, country: "156" });
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect(s.posts[0]!.body).toMatchObject({
      Code: NUMBER,
      РегистрационныйНомер: "10702070/171226/0000001",
      ПорядковыйНомерТовара: "001",
      ТипНомераГТД: "НомерГТД",
      СтранаПроисхождения_Key: CN,
    });
    const comment = await s.call(GTD, { number: NUMBER, comment: "x" });
    expect(comment.isError).toBe(true);
    expect(s.fake.violations).toEqual([]);
  });

  it("двойник (код в УТ дополнен пробелами) и не номер декларации — отказ без записи", async () => {
    const s = setup("ut11", { gtd: [{ Ref_Key: TWIN, Code: `${NUMBER}   ` }] });
    const twin = await s.call(GTD, { number: NUMBER });
    expect(twin.isError).toBe(true);
    expect(twin.text).toContain(TWIN);
    // Буква в порядковом номере — настоящий формат (23% номеров 2025 года в копии УТ).
    const letter = await s.call(GTD, { number: "10005030/060625/В501446" });
    expect(letter.isError, letter.text.slice(0, 300)).toBeFalsy();
    expect(letter.sc["payload"]).toMatchObject({ РегистрационныйНомер: "10005030/060625/В501446" });
    const junk = await s.call(GTD, { number: "ГТД-1" });
    expect(junk.isError).toBe(true);
    expect(s.posts).toEqual([]);
  });
});

describe("характеристика номенклатуры", () => {
  it("Розница: владелец — номенклатура (составное поле), наименование и артикул", async () => {
    const s = setup("rtl30");
    const r = await s.run(CHAR, { nomenclatureRef: ITEM, name: "42", article: "T-42" });
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect(s.posts[0]!.body).toMatchObject({
      Description: "42",
      Owner: ITEM,
      Owner_Type: "StandardODATA.Catalog_Номенклатура",
      Артикул: "T-42",
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("Розница: учёт по характеристикам выключен, такая уже есть — отказ без записи", async () => {
    const off = setup("rtl30");
    const r = await off.call(CHAR, { nomenclatureRef: OFF, name: "42" });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("ИспользоватьХарактеристики");
    const twin = setup("rtl30", { chars: [{ Ref_Key: TWIN, Description: "42" }] });
    const t = await twin.call(CHAR, { nomenclatureRef: ITEM, name: "42" });
    expect(t.isError).toBe(true);
    expect(t.text).toContain(TWIN);
    expect([...off.posts, ...twin.posts]).toEqual([]);
  });

  it("Бухгалтерия и УТ — отказ без записи", async () => {
    for (const schema of ["bp30", "ut11"] as const) {
      const s = setup(schema);
      const r = await s.call(CHAR, { nomenclatureRef: ITEM, name: "42" });
      expect(r.isError, schema).toBe(true);
      expect(s.posts).toEqual([]);
    }
  });
});
