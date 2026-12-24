import { readFileSync, realpathSync, renameSync, rmSync, statSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { extname, join } from "node:path";
import { isDeepStrictEqual, parseEnv } from "node:util";

/**
 * Настройки коннектора в файлах приложений: JSON (Claude Desktop, Cursor, VS Code, LM Studio), TOML (Codex) и .env.
 * Тексты ошибок содержимого не цитируют: в файле пароль.
 */
type Env = Record<string, string | undefined>;
export interface ConfigEntry {
  name: string;
  env: Env;
}

const PASSWORD_KEY = /^ODATA_(DB_.+_)?PASSWORD$/;
const JSON_SECTIONS = ["mcpServers", "servers"] as const;

/** Значение подставляет приложение («${input:пароль}», «${env:…}») — открытого пароля в файле нет. */
const isLiteral = (value: string | undefined): value is string => !!value && !value.includes("${");

/** Переменные с паролем, записанным открытым текстом. */
export const plainPasswords = (env: Env): string[] =>
  // Серверу по HTTP хранилище недоступно, без пароля в настройках он не запустится: его пароль не переносим.
  env.MCP_TRANSPORT?.trim() === "http"
    ? []
    : Object.keys(env).filter((key) => PASSWORD_KEY.test(key) && isLiteral(env[key]));

const expandHome = (path: string) => (/^~(?=$|[/\\])/.test(path) ? join(homedir(), path.slice(1)) : path);

const kindOf = (path: string): "json" | "toml" | "env" =>
  extname(path) === ".toml" ? "toml" : /(^|[/\\])[^/\\]*\.env(\.[^/\\]*)?$/.test(path) ? "env" : "json";

function read(path: string): string {
  try {
    return readFileSync(path, "utf8");
  } catch (e) {
    const code = (e as NodeJS.ErrnoException).code;
    throw new Error(`не удалось открыть файл ${path}${code ? ` (${code})` : ""}`, { cause: e });
  }
}

function parseJson(text: string, path: string): unknown {
  try {
    return JSON.parse(text.replace(/^\uFEFF/, ""));
  } catch {
    throw new Error(
      `файл ${path} не разбирается как JSON (частая причина — лишняя запятая или комментарий). Содержимое не показано: в нём пароль.`,
    );
  }
}

interface TomlLine {
  server: string;
  key: string;
  value: string;
  line: number;
}
/** Строки раздела [mcp_servers.<имя>.env]. Весь TOML не разбирается: нужны только простые «КЛЮЧ = "значение"». */
function tomlEnv(text: string): TomlLine[] {
  const out: TomlLine[] = [];
  let server: string | undefined;
  text.split("\n").forEach((raw, line) => {
    const header = /^\s*\[+\s*(.+?)\s*\]+\s*(#.*)?$/.exec(raw);
    if (header) {
      server = /^mcp_servers\.(.+)\.env$/.exec(header[1]!)?.[1]?.replace(/^(["'])(.*)\1$/, "$2");
      return;
    }
    const m = /^\s*([A-Za-z0-9_]+)\s*=\s*("(?:[^"\\]|\\.)*"|'[^']*')\s*(?:#.*)?\r?$/.exec(raw);
    if (!server || !m) return;
    let value = m[2]!.slice(1, -1);
    if (m[2]!.startsWith('"')) {
      try {
        value = JSON.parse(m[2]!) as string;
      } catch {
        return; // экранирование, которого нет в JSON (\U…): значение не угадываем
      }
    }
    out.push({ server, key: m[1]!, value, line });
  });
  return out;
}

/** Записи файла, которые запускают этот коннектор. */
export function readClientConfig(given: string): ConfigEntry[] {
  // В кавычках (в пути есть пробел) оболочка «~» не раскрывает — раскрываем здесь.
  const path = expandHome(given);
  const text = read(path);
  const kind = kindOf(path);
  if (kind === "env") return [{ name: ".env", env: { ...parseEnv(text) } }];
  if (kind === "toml") {
    const byServer = new Map<string, Env>();
    for (const l of tomlEnv(text)) byServer.set(l.server, { ...byServer.get(l.server), [l.key]: l.value });
    const found = [...byServer]
      .filter(
        ([name, env]) => name.startsWith("1c-odata") || Object.keys(env).some((k) => k.startsWith("ODATA_")),
      )
      .map(([name, env]) => ({ name, env }));
    if (!found.length)
      throw new Error(`в файле ${path} нет раздела [mcp_servers.<имя>.env] с настройками 1c-odata-mcp`);
    return found;
  }
  const root = (parseJson(text, path) ?? {}) as Record<string, unknown>;
  const servers = JSON_SECTIONS.map((s) => root[s]).find((s) => s !== undefined && s !== null) as
    Record<string, unknown> | undefined;
  if (!servers || typeof servers !== "object")
    throw new Error(`в файле ${path} нет раздела mcpServers (или servers, как в VS Code)`);
  const found: ConfigEntry[] = [];
  for (const [name, raw] of Object.entries(servers)) {
    const s = (raw ?? {}) as { command?: unknown; args?: unknown; env?: unknown };
    const call = [s.command, ...(Array.isArray(s.args) ? s.args : [])].map(String).join(" ");
    if (!call.includes("1c-odata-mcp") && name !== "1c-odata" && name !== "1c-odata-mcp") continue;
    const env: Env = {};
    for (const [k, v] of Object.entries((s.env ?? {}) as Record<string, unknown>)) {
      if (typeof v === "string" || typeof v === "number" || typeof v === "boolean") env[k] = String(v);
    }
    found.push({ name, env });
  }
  if (!found.length)
    throw new Error(
      `в файле ${path} нет записи, запускающей 1c-odata-mcp. Записи в нём: ${Object.keys(servers).join(", ") || "нет"}`,
    );
  return found;
}

const cannotEdit = (path: string) =>
  new Error(
    `файл ${path} не изменён: убрать из него пароль, не задев остальное, не получилось. Удалите строку вручную.`,
  );

/** Вырезает один ключ JSON, сохраняя отступы и порядок; undefined — без потерь не получилось. */
function cutJsonKey(text: string, entry: string, key: string): string | undefined {
  const bom = text.startsWith("\uFEFF") ? 1 : 0;
  const expected = JSON.parse(text.slice(bom)) as Record<string, Record<string, { env?: Env }>>;
  const section = JSON_SECTIONS.find((s) => expected[s]);
  const env = section && expected[section]?.[entry]?.env;
  if (!env || !(key in env)) return undefined;
  delete env[key];
  const pair = new RegExp(`"${key}"\\s*:\\s*"(?:[^"\\\\]|\\\\.)*"`, "g");
  for (const m of text.matchAll(pair)) {
    let from = m.index;
    let to = from + m[0].length;
    const comma = /^\s*,/.exec(text.slice(to));
    if (comma) {
      to += comma[0].length;
      // Ключ на своей строке убирается вместе с ней.
      const indent = /\r?\n[ \t]*$/.exec(text.slice(0, from));
      if (indent && /^[ \t]*\r?\n/.test(text.slice(to))) from = indent.index;
    } else {
      from = text.slice(0, from).replace(/,\s*$/, "").length;
    }
    const cut = text.slice(0, from) + text.slice(to);
    try {
      // Один и тот же ключ бывает у нескольких записей: подходит то вхождение, после которого ушёл только наш.
      if (isDeepStrictEqual(JSON.parse(cut.slice(bom)), expected)) return cut;
    } catch {
      // не то вхождение
    }
  }
  return undefined;
}

function cutLines(text: string, lines: ReadonlySet<number>): string {
  return text
    .split("\n")
    .filter((_, i) => !lines.has(i))
    .join("\n");
}

function cut(text: string, kind: "json" | "toml" | "env", entry: string, key: string): string | undefined {
  if (kind === "json") return cutJsonKey(text, entry, key);
  if (kind === "toml") {
    const at = tomlEnv(text).filter((l) => l.server === entry && l.key === key);
    return at.length === 1 ? cutLines(text, new Set([at[0]!.line])) : undefined;
  }
  const expected = { ...parseEnv(text) };
  delete expected[key];
  const lines = text
    .split("\n")
    .flatMap((l, i) => (new RegExp(`^\\s*(export\\s+)?${key}\\s*=`).test(l) ? [i] : []));
  const result = cutLines(text, new Set(lines));
  return isDeepStrictEqual({ ...parseEnv(result) }, expected) ? result : undefined;
}

/**
 * Убирает пароли из файла настроек; остальное содержимое, отступы и права файла не меняются. Копия файла не
 * оставляется: в ней остался бы пароль. Не получилось без потерь — файл не тронут, ошибка.
 */
export function removePasswords(given: string, entry: string, keys: readonly string[]): void {
  // Файл настроек бывает ссылкой (dotfiles): меняем сам файл, а не подменяем ссылку.
  const path = realpathSync(expandHome(given));
  const kind = kindOf(path);
  const original = read(path);
  // Файл не в UTF-8 (комментарий в cp1251) при записи испортился бы необратимо.
  if (!Buffer.from(original, "utf8").equals(readFileSync(path))) throw cannotEdit(path);
  let text: string | undefined = original;
  for (const key of keys) {
    text = cut(text, kind, entry, key);
    if (text === undefined) throw cannotEdit(path);
  }
  const temporary = `${path}.${process.pid}.tmp`;
  try {
    writeFileSync(temporary, text, { mode: statSync(path).mode & 0o777, flag: "wx" });
    if (read(path) !== original) throw cannotEdit(path); // приложение успело записать своё
    renameSync(temporary, path);
  } finally {
    rmSync(temporary, { force: true });
  }
}

/** Где приложения держат настройки MCP. Файла может не быть. */
export function knownConfigs(
  platform = process.platform,
  home = homedir(),
  env: Env = process.env,
): string[] {
  const data =
    platform === "darwin"
      ? join(home, "Library", "Application Support")
      : platform === "win32"
        ? (env.APPDATA ?? join(home, "AppData", "Roaming"))
        : join(home, ".config");
  return [
    join(data, "Claude", "claude_desktop_config.json"),
    join(data, "Code", "User", "mcp.json"),
    join(home, ".cursor", "mcp.json"),
    join(home, ".lmstudio", "mcp.json"),
    join(home, ".codex", "config.toml"),
  ];
}

export interface PlainEntry extends ConfigEntry {
  path: string;
  keys: string[];
}
/** Файлы, где пароль, похоже, есть, а разобрать их не вышло: молчать о них нельзя. */
export function unreadablePasswords(paths: readonly string[] = knownConfigs()): string[] {
  return paths.filter((path) => {
    let text: string;
    try {
      text = read(expandHome(path));
      // Закомментированный пример (как в .env.example) — не пароль.
      if (kindOf(path) !== "json") text = text.replace(/^\s*#.*$/gm, "");
    } catch {
      return false;
    }
    const mentioned = new Set(text.match(/ODATA_(?:DB_\w+_)?PASSWORD(?!\w)/g) ?? []);
    try {
      const seen = readClientConfig(path).flatMap((e) => Object.keys(e.env));
      return [...mentioned].some((key) => !seen.includes(key));
    } catch {
      return mentioned.size > 0;
    }
  });
}

/** Записи с паролем открытым текстом. Файлы, которых нет или которые не разбираются, пропускаются. */
export function findPlainPasswords(paths: readonly string[] = knownConfigs()): PlainEntry[] {
  return paths.flatMap((path) => {
    try {
      return readClientConfig(path)
        .map((e) => ({ ...e, path, keys: plainPasswords(e.env) }))
        .filter((e) => e.keys.length > 0);
    } catch {
      return [];
    }
  });
}
