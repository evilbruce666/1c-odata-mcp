/**
 * Команды для пароля 1С: login — ввести и сохранить в хранилище ОС, logout — удалить оттуда, migrate — перенести из файла
 * настроек приложения без повторного ввода. Пароль не печатается и не принимается аргументом: он остался бы в истории.
 */
import { createInterface } from "node:readline/promises";
import { parseConfig, type ConnectionConfig } from "../config/env.js";
import {
  findPlainPasswords,
  knownConfigs,
  readClientConfig,
  unreadablePasswords,
} from "../secrets/client-config.js";
import { systemDialogs } from "../secrets/dialog.js";
import { moveEntry, plainConnections } from "../secrets/migrate.js";
import { accountOf, systemStore, type SecretStore } from "../secrets/store.js";
import { verifyPassword, type Verify } from "../secrets/verify.js";

type Env = Record<string, string | undefined>;
export interface PasswordCliIo {
  print: (line: string) => void;
  secret: (question: string) => Promise<string | undefined>;
  confirm: (question: string) => Promise<boolean>;
  store: SecretStore | undefined;
  verify: Verify;
  configs: readonly string[];
}

/** Ввод без показа символов. Без терминала — окно, если оно есть в этой ОС. */
async function terminalSecret(question: string): Promise<string | undefined> {
  const { stdin, stdout } = process;
  if (!stdin.isTTY) return systemDialogs()?.password(question);
  stdout.write(`${question}: `);
  stdin.setRawMode(true);
  stdin.setEncoding("utf8");
  stdin.resume();
  try {
    return await new Promise((resolve) => {
      let typed = "";
      const onData = (chunk: string) => {
        for (const char of chunk) {
          if (char === "\r" || char === "\n" || char === "\u0004") return finish(typed || undefined);
          if (char === "\u0003") return finish(undefined);
          if (char === "\u007f" || char === "\b") typed = [...typed].slice(0, -1).join("");
          else if (char >= " ") typed += char;
        }
      };
      const finish = (value: string | undefined) => {
        stdin.off("data", onData);
        resolve(value);
      };
      stdin.on("data", onData);
    });
  } finally {
    stdin.setRawMode(false);
    stdin.pause();
    stdout.write("\n");
  }
}

async function terminalConfirm(question: string): Promise<boolean> {
  if (!process.stdin.isTTY) return false;
  const rl = createInterface({ input: process.stdin, output: process.stdout });
  try {
    return /^(д|да|y|yes)$/i.test((await rl.question(`${question} [да/нет] `)).trim());
  } finally {
    rl.close();
  }
}

const systemIo = (print: (line: string) => void): PasswordCliIo => ({
  print,
  secret: terminalSecret,
  confirm: terminalConfirm,
  store: systemStore(),
  verify: verifyPassword,
  configs: knownConfigs(),
});

function option(args: readonly string[], name: string): string | undefined {
  const at = args.indexOf(name);
  if (at < 0) return undefined;
  const value = args[at + 1];
  if (!value || value.startsWith("--")) throw new Error(`после ${name} нужно значение`);
  return value;
}

/** Базы из --config или переменных окружения; одинаковые адрес и логин — один раз. */
function connections(args: readonly string[], env: Env): ConnectionConfig[] {
  const path = option(args, "--config");
  const hasEnv = Object.keys(env).some((k) => /^ODATA_(DB_.+_)?BASE_URL$/.test(k));
  if (!path && !hasEnv)
    throw new Error(
      'укажите файл настроек приложения: --config "<путь>" — из него берутся адрес базы и логин',
    );
  const all = (path ? readClientConfig(path).map((e) => e.env) : [env]).flatMap(
    (e) => parseConfig(e).connections,
  );
  const db = option(args, "--db")?.toLowerCase();
  const chosen = [...new Map(all.map((c) => [accountOf(c), c])).values()].filter((c) => !db || c.name === db);
  if (!chosen.length) throw new Error(`базы «${db}» в настройках нет`);
  return chosen;
}

async function login(args: readonly string[], env: Env, io: PasswordCliIo, store: SecretStore) {
  let ok = true;
  for (const conn of connections(args, env)) {
    io.print(`База «${conn.label ?? conn.name}»: ${conn.baseUrl}`);
    const password = await io.secret(`Пароль пользователя 1С ${conn.username}`);
    if (!password) {
      io.print("  пароль не введён, пропущено");
      ok = false;
      continue;
    }
    const verdict = await io.verify(conn, password);
    if (verdict !== "ok") {
      io.print(
        verdict === "wrong"
          ? "  1С не приняла пароль, он не сохранён"
          : "  база не отвечает, проверить пароль нельзя — он не сохранён",
      );
      ok = false;
      continue;
    }
    await store.set(accountOf(conn), password);
    io.print(`  подошёл, записан в ${store.title}`);
    if (conn.password)
      io.print(
        `  В настройках ещё есть ${conn.passwordEnv} — действует он. Убрать его оттуда: команда migrate.`,
      );
  }
  return ok;
}

async function logout(args: readonly string[], env: Env, io: PasswordCliIo, store: SecretStore) {
  for (const conn of connections(args, env)) {
    const removed = await store.delete(accountOf(conn));
    io.print(
      `База «${conn.label ?? conn.name}»: ${removed ? "пароль удалён" : "сохранённого пароля не было"}`,
    );
  }
  return true;
}

async function migrate(args: readonly string[], io: PasswordCliIo, store: SecretStore) {
  const path = option(args, "--config");
  // Указанный файл читаем строго: опечатка в пути должна быть ошибкой, а не «паролей нет».
  if (path) {
    if (readClientConfig(path).some((e) => e.env.MCP_TRANSPORT?.trim() === "http"))
      io.print(
        "Запись с MCP_TRANSPORT=http пропущена: серверу по сети хранилище недоступно, пароль ему нужен в настройках.",
      );
  }
  const unread = unreadablePasswords(path ? [path] : io.configs);
  for (const file of unread)
    io.print(
      `Не разобрано: ${file}. Пароль там, похоже, есть, но перенести его можно только вручную: login, затем удалить строку.`,
    );
  const entries = findPlainPasswords(path ? [path] : io.configs).filter((e) => {
    try {
      return plainConnections(e).length > 0;
    } catch (error) {
      // Одна запись с ошибкой в настройках не мешает перенести остальные.
      io.print(
        `Пропущено: ${e.path}, запись «${e.name}»: ${error instanceof Error ? error.message : String(error)}`,
      );
      return false;
    }
  });
  if (!entries.length) {
    if (unread.length) return false;
    io.print("Паролей 1С открытым текстом в настройках приложений не найдено, переносить нечего.");
    if (!path) io.print("Если настройки лежат в другом файле, укажите его: --config <путь>");
    return true;
  }
  io.print(`Пароли будут перенесены в ${store.title}, из файлов уйдёт только строка с паролем:`);
  for (const e of entries)
    io.print(
      `  ${e.path}, запись «${e.name}»: ${plainConnections(e)
        .map((c) => c.label ?? c.name)
        .join(", ")}`,
    );
  if (!args.includes("--yes") && !(await io.confirm("Перенести?"))) {
    io.print("Ничего не изменено. Без вопроса: --yes");
    return false;
  }
  let ok = true;
  for (const e of entries) {
    try {
      await moveEntry(e, store, io.verify, io.print);
      io.print(`Готово: ${e.path}, запись «${e.name}»`);
    } catch (error) {
      ok = false;
      io.print(
        `Не перенесено: ${e.path}, запись «${e.name}»: ${error instanceof Error ? error.message : String(error)}`,
      );
    }
  }
  if (ok) io.print("Полностью перезапустите приложение.");
  return ok;
}

export async function runPasswords(
  args: readonly string[],
  env: Env,
  print: (line: string) => void,
  io: PasswordCliIo = systemIo(print),
): Promise<number> {
  try {
    if (!io.store)
      throw new Error("в этой системе нет поддержанного хранилища паролей: задайте ODATA_PASSWORD");
    const [command, ...rest] = args;
    const ok =
      command === "login"
        ? await login(rest, env, io, io.store)
        : command === "logout"
          ? await logout(rest, env, io, io.store)
          : await migrate(rest, io, io.store);
    return ok ? 0 : 1;
  } catch (e) {
    print(e instanceof Error ? e.message : String(e));
    return 1;
  }
}
