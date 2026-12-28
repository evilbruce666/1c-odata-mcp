import { readFileSync, readdirSync } from "node:fs";
import { dirname, join, normalize } from "node:path";
import { describe, expect, it } from "vitest";

/**
 * Циклы импортов времени выполнения. До 1.8 через write.ts был цикл из 21 модуля: он работал только потому, что
 * импортированное использовалось внутри функций, — первая константа верхнего уровня уронила бы запуск.
 */
const files = readdirSync("src", { recursive: true })
  .map((f) => join("src", String(f)))
  .filter((f) => f.endsWith(".ts"));

/** Импорты, которые остаются в собранном коде: не type целиком и не из одних type-имён. */
function runtimeImports(file: string): string[] {
  const text = readFileSync(file, "utf8");
  return [...text.matchAll(/^import\s+(type\s)?([^;]*?)from\s+"(\.[^"]+)";/gms)]
    .filter(([, typeOnly, names]) => {
      const list = /\{([^}]*)\}/.exec(names!)?.[1];
      return !typeOnly && !(list && list.split(",").every((n) => !n.trim() || n.trim().startsWith("type ")));
    })
    .map(([, , , path]) => normalize(join(dirname(file), path!)).replace(/\.js$/, ".ts"));
}

const graph = new Map(files.map((f) => [f, runtimeImports(f)]));

/** Цикл через модуль, если он есть: путь от модуля до него самого. */
function cycleThrough(start: string): string[] | undefined {
  const queue = graph.get(start)!.map((f) => [start, f]);
  const seen = new Set<string>();
  for (let path = queue.shift(); path; path = queue.shift()) {
    const at = path.at(-1)!;
    if (at === start) return path;
    if (seen.has(at)) continue;
    seen.add(at);
    for (const next of graph.get(at) ?? []) queue.push([...path, next]);
  }
  return undefined;
}

describe("импорты", () => {
  it("циклов времени выполнения нет", () => {
    expect(files.length).toBeGreaterThan(100);
    expect(files.flatMap((f) => cycleThrough(f)?.join(" → ") ?? [])).toEqual([]);
  });

  it("слой odata не зависит от инструментов и протокола, ядро записи — от модулей конфигураций", () => {
    const wrong = files.flatMap((f) =>
      graph
        .get(f)!
        .filter(
          (to) =>
            (f.startsWith("src/odata/") && /^src\/(tools|mcp)\//.test(to)) ||
            (f === "src/tools/write-core.ts" && /^src\/tools\/(trade|unf|write)/.test(to)),
        )
        .map((to) => `${f} → ${to}`),
    );
    expect(wrong).toEqual([]);
  });
});
