import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { parseConfig } from "../src/config/env.js";
import { createServer } from "../src/mcp/server.js";
import {
  CONFIGURATIONS,
  TABLED_TOOLS,
  uselessFor,
  type Configuration,
} from "../src/mcp/tool-configurations.js";
import { callServer, callTool } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";
import { gateRow } from "./helpers/gate-matrix.js";

const REF = "abcdef01-0000-4000-8000-000000000001";
const manifest = JSON.parse(readFileSync("manifest.json", "utf8")) as {
  tools: Array<{ name: string; inputSchema: unknown }>;
};
const READS = manifest.tools.filter((t) => t.name.startsWith("read."));

/** Отказ из-за конфигурации или из-за объекта, которого в ней нет, — а не из-за аргументов. */
const BY_CONFIGURATION =
  /поддерживается только для Бухгалтерии|для неё не поддержан|не поддержан для объекта|пока не поддержан|В Рознице и УНФ|В Управлении торговлей|в этой базе (его|их) нет|есть в (Управлении|КА|Комплексной)|поддержано? в У|ведёт в Управлении|В Бухгалтерии|отсутствуют в доступной OData-схеме|Управление торговл|1С:Розница|Комплексная автоматизация|не опубликован/i;

function argsOf(tool: (typeof READS)[number]): Record<string, unknown> {
  const { properties = {}, required = [] } = tool.inputSchema as {
    properties?: Record<string, { enum?: unknown[]; default?: unknown; type?: string }>;
    required?: string[];
  };
  const known: Record<string, unknown> = {
    from: "2026-09-01",
    to: "2026-09-30",
    month: "2026-09",
    account: "62",
    items: [REF],
    groupBy: ["item"],
    entitySet: "Document_РеализацияТоваровУслуг",
    documentEntity: "Document_РеализацияТоваровУслуг",
  };
  const names = [...new Set([...required, ...["from", "to"].filter((k) => k in properties)])];
  return Object.fromEntries(
    names.map((k) => [
      k,
      known[k] ?? properties[k]?.enum?.[0] ?? properties[k]?.default ?? (/ref$/i.test(k) ? REF : "Тест"),
    ]),
  );
}

describe("скрыто только то, что в конфигурации всегда отказывает", () => {
  it.each([
    ["bp30", ["bp"]],
    ["ut11", ["ut"]],
    ["ka26", ["ka", "erp"]],
    ["rtl30", ["rtl", "unf"]],
  ] as Array<["bp30" | "ut11" | "ka26" | "rtl30", Configuration[]]>)(
    "%s",
    async (schema, configurations) => {
      const answers: Record<string, { isError?: boolean | undefined; text: string }> = {
        ...(await gateRow(schema, [], ["Document_РеализацияТоваровУслуг"])),
      };
      // Дату эта проверка разбирает раньше конфигурации, а матрица подставляет вместо неё ссылку.
      const responsible = "write.organization.set_responsible_person";
      const { ctx } = fake1C({ READ_ONLY: "false", ODATA_WRITABLE: "true" }, { schema });
      const r = await callServer(ctx, responsible, {
        organization: "Synthetic",
        role: "director",
        personRef: REF,
        from: "2026-01-01",
      });
      answers[responsible] = { isError: r.isError, text: (r.content ?? []).map((c) => c.text).join("\n") };
      for (const t of READS) {
        const { result } = await callTool(t.name, argsOf(t), undefined, schema);
        answers[t.name] = {
          isError: result.isError,
          text: (result.content ?? []).map((c) => c.text).join("\n"),
        };
      }
      for (const c of configurations) {
        const works = TABLED_TOOLS.filter((n) => uselessFor(n, [c])).filter((n) => {
          const key = answers[n] ? n : Object.keys(answers).find((k) => k.startsWith(`${n} `));
          const a = key ? answers[key] : undefined;
          return !a?.isError || !BY_CONFIGURATION.test(a.text);
        });
        expect(works, `${c}: скрыты, но не отказывают из-за конфигурации`).toEqual([]);
      }
    },
    300_000,
  );
});

async function connect(env: Record<string, string>) {
  const fake = fake1C(env);
  const [a, b] = InMemoryTransport.createLinkedPair();
  await createServer(fake.ctx).connect(a);
  const client = new Client({ name: "t", version: "1" });
  await client.connect(b);
  return { names: (await client.listTools()).tools.map((t) => t.name), client };
}

describe("настройка TOOLS_CONFIGURATIONS", () => {
  it("без неё видны все; одна конфигурация — без лишних; несколько — всё, что годится хотя бы одной", async () => {
    const all = (await connect({})).names;
    expect(all).toHaveLength(manifest.tools.length);
    const bp = await connect({ TOOLS_CONFIGURATIONS: "bp" });
    expect(bp.names).toContain("read.analytics.get_debtors");
    expect(bp.names).not.toContain("read.analytics.get_warehouse_stock");
    expect(bp.client.getInstructions()).toContain("TOOLS_CONFIGURATIONS");
    const ut = await connect({ TOOLS_CONFIGURATIONS: "UT" });
    expect(ut.names).not.toContain("read.analytics.get_debtors");
    const both = await connect({ TOOLS_CONFIGURATIONS: "bp, ut" });
    expect(new Set(both.names)).toEqual(new Set([...bp.names, ...ut.names]));
    expect(ut.names.length).toBeLessThan(both.names.length);
  });

  it("вместе с TOOLS_PROFILE=read — только чтение", async () => {
    const { names } = await connect({ TOOLS_CONFIGURATIONS: "bp", TOOLS_PROFILE: "read" });
    expect(names.every((n) => n.startsWith("read."))).toBe(true);
    expect(names).not.toContain("read.crm.get_deals");
  });

  it("опечатка и вместе с TOOLS_ALLOW — отказ при запуске", () => {
    const env = {
      ODATA_BASE_URL: "https://h/b/odata/standard.odata/",
      ODATA_USERNAME: "u",
      ODATA_PASSWORD: "p",
    };
    expect(() => parseConfig({ ...env, TOOLS_CONFIGURATIONS: "bp,утка" })).toThrow(/утка/);
    expect(() =>
      parseConfig({ ...env, TOOLS_CONFIGURATIONS: "bp", TOOLS_ALLOW: "read.system.health_check" }),
    ).toThrow(/вместе не задаются/);
  });

  it("имена таблицы существуют, и у каждого есть конфигурация, где он работает", () => {
    const names = new Set(manifest.tools.map((t) => t.name));
    expect(TABLED_TOOLS.filter((n) => !names.has(n))).toEqual([]);
    expect(TABLED_TOOLS.filter((n) => uselessFor(n, CONFIGURATIONS))).toEqual([]);
  });
});
