import { describe, expect, it } from "vitest";
import { z } from "zod";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { McpServer } from "@modelcontextprotocol/server";
import { createServer } from "../src/mcp/server.js";
import { keepRawArguments, reportIgnoredArguments, unknownArguments } from "../src/mcp/ignored-args.js";
import { fake1C } from "./helpers/fake-1c.js";

/**
 * Нераспознанные аргументы: схема их отбрасывает, ответ называет. Проверка на всех инструментах — в
 * test/fake-1c.test.ts; здесь — разбор схемы, подсказка имени, отказ, подтверждение и чтение.
 */

const ID = "11111111-1111-4111-8111-111111111111";

describe("unknownArguments — по схеме", () => {
  const schema = z.object({
    organization: z.string().optional(),
    vatRate: z.enum(["БезНДС", "НДС20"]).default("БезНДС"),
    lines: z
      .array(z.object({ nomenclatureRef: z.string(), quantity: z.number(), vatRate: z.string().optional() }))
      .min(1),
    fields: z.record(z.string(), z.unknown()).optional(),
    party: z.union([z.object({ ref: z.string() }), z.object({ inn: z.string() })]).optional(),
  });

  it("корень и строки; похожее имя — подсказкой; строки сводятся в один путь", () => {
    expect(
      unknownArguments(schema, {
        vat: 20,
        organisation: "ТЕСТ",
        zz: 1,
        lines: [
          { nomenclatureRef: ID, quantity: 1, vatrate: "НДС20" },
          { nomenclatureRef: ID, quantity: 2, vatrate: "НДС20" },
        ],
      }),
    ).toEqual([
      "vat (возможно, vatRate)",
      "organisation (возможно, organization)",
      "zz",
      "lines[].vatrate (возможно, vatRate)",
    ]);
  });

  it("запись (record) и известные поля union не считаются лишними; лишнее в union — да", () => {
    expect(unknownArguments(schema, { fields: { Любое: 1 }, party: { inn: "77" }, lines: [] })).toEqual([]);
    expect(unknownArguments(schema, { party: { kpp: "77" } })).toEqual(["party.kpp"]);
  });
});

describe("ответ инструмента записи", () => {
  const call = async (fake: ReturnType<typeof fake1C>, name: string, args: Record<string, unknown>) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name, arguments: args })) as {
      isError?: boolean;
      structuredContent?: Record<string, unknown>;
      content: { text?: string }[];
    };
    await client.close();
    return { r, text: r.content.map((c) => c.text ?? "").join("\n") };
  };
  const counterparty = { name: "Ромашка" };

  it("предпросмотр: ignoredArguments и пояснение; текст ответа — тот же JSON", async () => {
    const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true" });
    const { r, text } = await call(fake, "write.counterparty.create_counterparty", {
      ...counterparty,
      kpp_: "1",
    });
    expect(r.isError, text).toBeFalsy();
    expect(r.structuredContent).toMatchObject({
      ignoredArguments: ["kpp_ (возможно, kpp)"],
      ignoredArgumentsNote: expect.stringContaining("Не распознаны и не применены: kpp_"),
    });
    expect(JSON.parse(r.content[0]!.text!)).toEqual(r.structuredContent);
  });

  it("подтверждение с тем же лишним ключом проходит по operationId предпросмотра", async () => {
    const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true" });
    const preview = await call(fake, "write.counterparty.create_counterparty", counterparty);
    const op = preview.r.structuredContent?.["operationId"];
    const done = await call(fake, "write.counterparty.create_counterparty", {
      ...counterparty,
      zz: 1,
      confirm: true,
      operationId: op,
    });
    expect(done.r.isError, done.text).toBeFalsy();
    expect(done.r.structuredContent).toMatchObject({ created: true, ignoredArguments: ["zz"] });
  });

  it("отказ: строка о нераспознанных — в конце текста", async () => {
    const fake = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true" });
    const { r, text } = await call(fake, "write.money.create_payment", {
      counterpartyRef: ID,
      amount: 10,
      confirm: true,
      purpos: "x",
    });
    expect(r.isError).toBe(true);
    expect(text).toContain("Не распознаны и не применены: purpos (возможно, purposeText)");
    // Ревью 16.12.2026: при отказе не «запись идёт без них» и не склеено с текстом отказа.
    expect(text).not.toContain("Запись идёт без них");
    expect(text).toMatch(/\nНе распознаны и не применены/);
  });

  it("чтение: опечатка в отборе названа — иначе ответ по всем организациям сошёл бы за ответ по одной", async () => {
    const fake = fake1C();
    const args = { from: "2026-01-01", to: "2026-01-31" };
    const { r, text } = await call(fake, "read.analytics.get_sales", { ...args, organisation: "Ромашка" });
    expect(r.isError, text).toBeFalsy();
    expect(r.structuredContent).toMatchObject({
      ignoredArguments: ["organisation (возможно, organization)"],
    });
    expect(text).toContain("может быть шире вопроса");
    expect(text).not.toContain("Запись идёт");
    // Заметка — в начале: длинный ответ клиент может обрезать.
    expect(r.content[0]!.text!.indexOf("Не распознаны")).toBeLessThan(200);
    const clean = await call(fake, "read.analytics.get_sales", args);
    expect(clean.r.structuredContent).not.toHaveProperty("ignoredArguments");
  });

  it("служебные имена JavaScript, длинные и многочисленные ключи", async () => {
    const odd = await call(fake1C(), "read.system.list_databases", {
      constructor: { a: 1 },
      ["я".repeat(5_000)]: 1,
    });
    expect(odd.r.isError, odd.text).toBeFalsy();
    expect(odd.r.structuredContent?.["ignoredArguments"]).toEqual(["constructor", `${"я".repeat(60)}…`]);
    const many = Object.fromEntries(Array.from({ length: 30 }, (_, i) => [`zz${i}`, 1]));
    const r = await call(fake1C(), "read.system.list_databases", many);
    expect(r.r.structuredContent?.["ignoredArguments"]).toHaveLength(10);
    expect(r.text).toContain("и ещё 20");
  });

  it("инструмент без параметров тоже называет лишний", async () => {
    const { r } = await call(fake1C(), "read.system.list_databases", { zz: 1 });
    expect(r.structuredContent).toMatchObject({ ignoredArguments: ["zz"] });
  });
});

describe("текст ответа, подогнанный под предел", () => {
  it("не совпадает с JSON — заметка отдельной строкой", async () => {
    const schema = z.object({ name: z.string() });
    const server = {
      validateToolInput: async (_t: unknown, a: Record<string, unknown>) => ({ name: a["name"] }),
    };
    keepRawArguments(server);
    const parsed = (await server.validateToolInput(undefined, { name: "x", nmae: "y" })) as Record<
      string,
      unknown
    >;
    const handler = reportIgnoredArguments(schema, async () => ({
      content: [{ type: "text" as const, text: '{"payload":"…обрезано"}' }],
      structuredContent: { payload: "x" },
    }));
    const r = await handler(parsed, {});
    expect(r.structuredContent).toMatchObject({ ignoredArguments: ["nmae"] });
    expect(r.content.map((c) => (c.type === "text" ? c.text : ""))).toEqual([
      '{"payload":"…обрезано"}',
      expect.stringContaining("Не распознаны и не применены: nmae"),
    ]);
  });
});

describe("версия SDK", () => {
  it("у McpServer есть validateToolInput — иначе предупреждение о лишних ключах тихо пропадёт", () => {
    const server = new McpServer({ name: "t", version: "1" });
    expect(keepRawArguments(server)).toBe(true);
    expect(keepRawArguments({})).toBe(false);
  });
});
