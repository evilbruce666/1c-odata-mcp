import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { vi } from "vitest";
import { createServer } from "../../src/mcp/server.js";
import { fake1C, type FakeSchema } from "./fake-1c.js";
import { SNAPSHOT_REF } from "./metadata-snapshot.js";

/**
 * Матрица защиты записи: схема базы × объект, которого нет в «Составе OData» × инструмент записи. Аргументы собираются по
 * схеме инструмента, поэтому новый инструмент попадает в проверку сам.
 */
interface Issue {
  code: string;
  path: PropertyKey[];
  expected?: string;
  values?: unknown[];
}
interface Tool {
  inputSchema: {
    safeParse: (v: unknown) => { success: boolean; data?: unknown; error?: { issues: Issue[] } };
  };
  handler: (a: unknown, e: unknown) => Promise<{ isError?: boolean; content?: Array<{ text: string }> }>;
}

function put(target: Record<PropertyKey, unknown>, path: PropertyKey[], value: unknown) {
  let at = target;
  for (const k of path.slice(0, -1)) at = at[k] as Record<PropertyKey, unknown>;
  at[path.at(-1)!] = value;
}

/** Наименьшие аргументы, которые принимает схема инструмента; seed — то, что задаёт проверка. */
export function minimalArgs(tool: Tool, seed: Record<string, unknown>): unknown {
  const args = structuredClone(seed);
  const tried = new Map<string, number>();
  for (let i = 0; i < 40; i++) {
    const r = tool.inputSchema.safeParse(args);
    if (r.success) return r.data;
    const issue = r.error!.issues[0]!;
    if (!issue.path.length) return args;
    const id = issue.path.join(".");
    const n = tried.get(id) ?? 0;
    tried.set(id, n + 1);
    const byType: Record<string, unknown> = { number: 1, boolean: true, array: [{}], object: {}, record: {} };
    const strings = [SNAPSHOT_REF, "2026-12-01", "2026-12", "7707083893"];
    const value =
      issue.code === "invalid_value"
        ? issue.values?.[0]
        : issue.code === "too_small"
          ? [{}]
          : issue.expected && issue.expected in byType
            ? structuredClone(byType[issue.expected])
            : strings[n % strings.length];
    put(args, issue.path, value);
  }
  return args;
}

export interface Cell {
  text: string;
  isError: boolean;
  writes: number;
}

/** Ответы всех инструментов записи: ключ — «инструмент» или «инструмент объект» у общих инструментов. */
export async function gateRow(
  schema: FakeSchema,
  hidden: readonly string[],
  sets: readonly string[],
  strip?: { set: string; fields: readonly string[] },
  confirm = false,
  /** По умолчанию без предпросмотра: проверяется сама защита конфигурации, а не то, что до неё не дошло. */
  requirePreview = false,
): Promise<Record<string, Cell>> {
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_REQUIRE_PREVIEW: String(requirePreview),
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-matrix-")),
    },
    { schema, hidden },
  );
  if (strip) {
    const meta = await fake.conn.getMetadata();
    const entities = new Map(meta.entities);
    const e = entities.get(strip.set);
    if (e)
      entities.set(strip.set, {
        ...e,
        properties: e.properties.filter((p) => !strip.fields.includes(p.name)),
      });
    const changed = { ...meta, entities };
    vi.spyOn(fake.conn, "getMetadata").mockImplementation(async () => changed);
  }
  const tools = (createServer(fake.ctx) as unknown as { _registeredTools: Record<string, Tool> })
    ._registeredTools;
  const out: Record<string, Cell> = {};
  for (const [name, tool] of Object.entries(tools)) {
    if (!name.startsWith("write.") || name === "write.operation.status") continue;
    const shaped = (tool.inputSchema as unknown as { shape?: Record<string, unknown> }).shape;
    // Поля для правки называем сами: с пустыми инструмент отказывает раньше защиты, и её дыра не видна.
    const common = {
      ...(shaped && "fields" in shaped ? { fields: { Description: "Тест", ИНН: "1" } } : {}),
      ...(confirm ? { confirm } : {}),
    };
    const seeds =
      shaped && "entitySet" in shaped ? sets.map((entitySet) => ({ entitySet, ...common })) : [common];
    for (const seed of seeds) {
      const before = fake.requests.length;
      const r = await tool.handler(minimalArgs(tool, seed), {});
      const key = "entitySet" in seed ? `${name} ${seed.entitySet}` : name;
      out[key] = {
        text: (r.content ?? []).map((c) => c.text).join("\n"),
        isError: r.isError === true,
        writes: fake.requests.slice(before).filter((q) => q.method !== "GET").length,
      };
    }
  }
  return out;
}
