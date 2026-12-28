/**
 * Проверка npm-пакета таким, каким его получит пользователь: состав архива, установка в пустой каталог, запуск по
 * stdio и HTTP. Тесты гоняют исходники, и лишний файл или забытая зависимость ими не видны.
 *
 *   npm run build && npm run package:check
 */
import { spawn, spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import process from "node:process";

const root = new URL("..", import.meta.url).pathname;
const pkg = JSON.parse(readFileSync(join(root, "package.json"), "utf8"));
const toolCount = JSON.parse(readFileSync(join(root, "manifest.json"), "utf8")).tools.length;
const dir = mkdtempSync(join(tmpdir(), "1c-odata-package-"));
const problems = [];
const check = (ok, text) => {
  console.log(`${ok ? "ok " : "НЕТ"} ${text}`);
  if (!ok) problems.push(text);
};
const npm = (args, cwd) => {
  const r = spawnSync("npm", args, { cwd, encoding: "utf8", maxBuffer: 1 << 26 });
  if (r.status !== 0) throw new Error(`npm ${args.join(" ")}: ${r.stderr || r.stdout}`);
  return r.stdout;
};
/** Настройки без настоящей базы: порт 9 никто не слушает, для списка инструментов 1С не нужна. */
const env = {
  PATH: process.env.PATH,
  HOME: dir,
  ODATA_BASE_URL: "http://127.0.0.1:9/base/odata/standard.odata/",
  ODATA_USERNAME: "package-check",
  ODATA_PASSWORD: "package-check",
};

function listTools(entry) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, [entry], { env, stdio: ["pipe", "pipe", "inherit"] });
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error("сервер не ответил на tools/list за 30 с"));
    }, 30_000);
    const send = (m) => child.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", ...m })}\n`);
    let buffer = "";
    child.on("error", reject);
    child.stdout.on("data", (chunk) => {
      buffer += chunk;
      const lines = buffer.split("\n");
      buffer = lines.pop();
      for (const line of lines.filter(Boolean)) {
        const m = JSON.parse(line);
        if (m.id === 1) {
          send({ method: "notifications/initialized" });
          send({ id: 2, method: "tools/list" });
        }
        if (m.id === 2) {
          clearTimeout(timer);
          child.kill();
          resolve(m.result?.tools?.length ?? 0);
        }
      }
    });
    send({
      id: 1,
      method: "initialize",
      params: {
        protocolVersion: "2025-11-25",
        capabilities: {},
        clientInfo: { name: "package-check", version: "1" },
      },
    });
  });
}

async function http(entry) {
  const port = 20_000 + Math.floor(Math.random() * 20_000);
  const child = spawn(process.execPath, [entry], {
    env: { ...env, MCP_TRANSPORT: "http", MCP_HTTP_PORT: String(port), MCP_HTTP_TOKEN: "t".repeat(32) },
    stdio: ["ignore", "ignore", "ignore"],
  });
  try {
    for (let i = 0; i < 60; i++) {
      await new Promise((r) => setTimeout(r, 250));
      const health = await fetch(`http://127.0.0.1:${port}/healthz`).catch(() => undefined);
      if (!health) continue;
      const denied = await fetch(`http://127.0.0.1:${port}/mcp`, { method: "POST", body: "{}" });
      return [health.status, denied.status];
    }
    return [];
  } finally {
    child.kill();
  }
}

try {
  const [packed] = JSON.parse(npm(["pack", "--json", "--pack-destination", dir], root));
  const files = packed.files.map((f) => f.path);
  const extra = files.filter((f) =>
    /\.map$|^dist\/scripts\/|(^|\/)\.env$|^(src|test|docs|scripts|coverage)\/|\.(ovpn|pem|key)$/.test(f),
  );
  check(!extra.length, `в архиве нет лишнего${extra.length ? `: ${extra.slice(0, 5).join(", ")}` : ""}`);
  const wanted = ["dist/index.js", "dist/serve.js", "dist/http.js", "README.md", "LICENSE", "CHANGELOG.md"];
  const missing = [...wanted, ".env.example", "personal-data.json", "tax-calendar.json"].filter(
    (f) => !files.includes(f),
  );
  check(!missing.length, `всё нужное в архиве${missing.length ? `, кроме: ${missing.join(", ")}` : ""}`);

  writeFileSync(join(dir, "package.json"), JSON.stringify({ private: true }));
  npm(["install", "--no-audit", "--no-fund", join(dir, packed.filename)], dir);
  const entry = join(dir, "node_modules", pkg.name, pkg.bin[pkg.name]);
  const version = spawnSync(process.execPath, [entry, "--version"], { env, encoding: "utf8" }).stdout.trim();
  check(version === pkg.version, `--version: ${version}`);
  const listed = await listTools(entry);
  check(listed === toolCount, `stdio: инструментов ${listed} из ${toolCount}`);
  const [health, denied] = await http(entry);
  check(health === 200, `HTTP: /healthz ${health}`);
  check(denied === 401, `HTTP: без токена ${denied}`);
} finally {
  rmSync(dir, { recursive: true, force: true });
}
console.log(`Node.js ${process.version}: ${problems.length ? "пакет не готов" : "пакет в порядке"}`);
process.exitCode = problems.length ? 1 : 0;
