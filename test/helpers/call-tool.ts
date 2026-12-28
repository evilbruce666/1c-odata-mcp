import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../../src/mcp/server.js";
import type { ServerContext } from "../../src/context.js";
import { fake1C, type FakeOptions, type FakeQuery } from "./fake-1c.js";

export interface ToolResult {
  isError?: boolean;
  content?: Array<{ text: string }>;
  structuredContent?: Record<string, unknown>;
}

/** Вызов настоящим клиентом MCP: вход проверяет схема инструмента, ответ — его outputSchema. */
export async function callServer(
  ctx: ServerContext,
  name: string,
  args: Record<string, unknown>,
): Promise<ToolResult> {
  const [a, b] = InMemoryTransport.createLinkedPair();
  await createServer(ctx).connect(a);
  const client = new Client({ name: "test", version: "1" });
  await client.connect(b);
  try {
    return (await client.callTool({ name, arguments: args })) as ToolResult;
  } finally {
    await client.close();
  }
}

/**
 * Один вызов инструмента против поддельной 1С. data — свои строки объекта; queries — GET-запросы коллекций, дошедшие
 * до данных.
 */
export async function callTool(
  name: string,
  raw: Record<string, unknown>,
  data?: FakeOptions["data"],
  schema?: FakeOptions["schema"],
  /** Объекты, которых нет в «Составе OData»: схема их знает, публикация — нет. */
  hidden: readonly string[] = [],
) {
  const queries: FakeQuery[] = [];
  const fake = fake1C(
    { READ_ONLY: "true" },
    {
      ...(schema ? { schema } : {}),
      data: (q) => {
        queries.push(q);
        return data?.(q);
      },
    },
  );
  if (hidden.length) {
    const published = fake.conn.available.bind(fake.conn);
    fake.conn.available = async () => new Set([...(await published())].filter((n) => !hidden.includes(n)));
  }
  const result = await callServer(fake.ctx, name, raw);
  return { result, queries, fake, violations: fake.violations };
}
