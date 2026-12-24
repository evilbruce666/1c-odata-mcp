import { mkdir, readFile, rename, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { dirname, join } from "node:path";
import { InputError } from "../errors.js";
import { run as realRun, type Run } from "./run.js";

/**
 * Хранилище паролей операционной системы: связка ключей macOS, DPAPI в Windows, Secret Service в Linux. Без зависимостей:
 * системными программами. Значение хранится в base64: `security` отдаёт не-ASCII шестнадцатеричной строкой, а у
 * PowerShell своя кодировка ввода.
 */
export interface SecretStore {
  /** Название для человека, в винительном падеже: «перенести в …». */
  readonly title: string;
  /** undefined — записи нет. Хранилище недоступно (заблокировано, нет программы) — InputError. */
  get(account: string): Promise<string | undefined>;
  /** Записывает и читает обратно: успех — только если прочитано то же самое. */
  set(account: string, password: string): Promise<void>;
  /** false — записи не было. */
  delete(account: string): Promise<boolean>;
}

const SERVICE = "1c-odata-mcp";

/**
 * Ключ записи — логин и адрес базы, а не её имя в настройках: если адрес в конфиге поменяли, пароль на новый сервер
 * не уйдёт, а будет запрошен заново.
 */
export function accountOf(conn: { baseUrl: string; username: string }): string {
  return `${conn.username} @ ${new URL(conn.baseUrl).href}`;
}

const encode = (password: string) => Buffer.from(password, "utf8").toString("base64");
const decode = (text: string) => Buffer.from(text.trim(), "base64").toString("utf8");

interface Backend {
  title: string;
  read(account: string): Promise<string | undefined>;
  write(account: string, encoded: string): Promise<boolean>;
  remove(account: string): Promise<boolean>;
}

const unavailable = (title: string, reason = "хранилище заблокировано или недоступно в этом сеансе") =>
  new InputError(
    `Не удалось обратиться в ${title}: ${reason}. ` +
      "Исправьте это или задайте пароль переменной ODATA_PASSWORD.",
  );

function keychain(run: Run, service: string): Backend {
  const title = "связку ключей macOS";
  const tool = "/usr/bin/security";
  const NOT_FOUND = 44;
  const quote = (value: string) => `"${value.replace(/[\\"]/g, "\\$&")}"`;
  return {
    title,
    async read(account) {
      const r = await run(tool, ["find-generic-password", "-s", service, "-a", account, "-w"]);
      if (r.code === NOT_FOUND) return undefined;
      if (r.code !== 0) throw unavailable(title);
      return r.stdout;
    },
    async write(account, encoded) {
      // Команда — через stdin (`security -i`): в аргументах пароль был бы виден в списке процессов.
      const input = `add-generic-password -U -s ${quote(service)} -a ${quote(account)} -l ${quote("1c-odata-mcp: пароль 1С")} -w ${quote(encoded)}\n`;
      return (await run(tool, ["-i"], { input })).code === 0;
    },
    async remove(account) {
      return (await run(tool, ["delete-generic-password", "-s", service, "-a", account])).code === 0;
    },
  };
}

function secretService(run: Run, service: string): Backend {
  const title = "хранилище Secret Service (libsecret)";
  const attributes = (account: string) => ["service", service, "account", account];
  return {
    title,
    async read(account) {
      const r = await run("secret-tool", ["lookup", ...attributes(account)]);
      if (r.code === 0) return r.stdout;
      // secret-tool отвечает 1 и когда записи нет, и когда нет самого хранилища; null — программа не установлена.
      if (r.code === 1) return undefined;
      throw unavailable(title, "не установлена программа secret-tool (пакет libsecret-tools)");
    },
    async write(account, encoded) {
      const args = ["store", "--label=1c-odata-mcp: пароль 1С", ...attributes(account)];
      return (await run("secret-tool", args, { input: encoded })).code === 0;
    },
    async remove(account) {
      return (await run("secret-tool", ["clear", ...attributes(account)])).code === 0;
    },
  };
}

function dpapi(run: Run, file: string): Backend {
  const title = "хранилище Windows (DPAPI)";
  const convert = async (action: "Protect" | "Unprotect", text: string) => {
    const script =
      "$ErrorActionPreference='Stop';Add-Type -AssemblyName System.Security;" +
      "$b=[Convert]::FromBase64String([Console]::In.ReadToEnd().Trim());" +
      `$r=[Security.Cryptography.ProtectedData]::${action}($b,$null,'CurrentUser');` +
      "[Console]::Out.Write([Convert]::ToBase64String($r))";
    const r = await run("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command", script], {
      input: text,
    });
    if (r.code !== 0 || !r.stdout.trim()) throw unavailable(title);
    return r.stdout.trim();
  };
  const load = async (): Promise<Record<string, string>> => {
    let text: string;
    try {
      text = await readFile(file, "utf8");
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === "ENOENT") return {};
      throw unavailable(title);
    }
    try {
      return JSON.parse(text) as Record<string, string>;
    } catch {
      throw unavailable(title);
    }
  };
  const save = async (all: Record<string, string>) => {
    await mkdir(dirname(file), { recursive: true, mode: 0o700 });
    const temporary = `${file}.${process.pid}.tmp`;
    await writeFile(temporary, JSON.stringify(all, null, 2), { mode: 0o600 });
    await rename(temporary, file);
  };
  return {
    title,
    async read(account) {
      const all = await load();
      return Object.hasOwn(all, account) ? convert("Unprotect", all[account]!) : undefined;
    },
    async write(account, encoded) {
      const sealed = await convert("Protect", encoded);
      await save({ ...(await load()), [account]: sealed });
      return true;
    },
    async remove(account) {
      const all = await load();
      if (!Object.hasOwn(all, account)) return false;
      delete all[account];
      await save(all);
      return true;
    },
  };
}

export interface StoreOptions {
  platform?: NodeJS.Platform;
  run?: Run;
  /** Имя службы — своё у тестов, чтобы не задеть настоящие записи. */
  service?: string;
  /** Файл с зашифрованными паролями (Windows). */
  file?: string;
}

/** undefined — для этой ОС хранилища нет. */
export function systemStore({
  platform = process.platform,
  run = realRun,
  service = SERVICE,
  file = join(process.env.APPDATA ?? homedir(), "1c-odata-mcp", "passwords.json"),
}: StoreOptions = {}): SecretStore | undefined {
  const backend =
    platform === "darwin"
      ? keychain(run, service)
      : platform === "win32"
        ? dpapi(run, file)
        : platform === "linux"
          ? secretService(run, service)
          : undefined;
  if (!backend) return undefined;
  const get = async (account: string) => {
    const text = await backend.read(account);
    return text?.trim() ? decode(text) : undefined;
  };
  return {
    title: backend.title,
    get,
    async set(account, password) {
      const written = await backend.write(account, encode(password));
      if (!written || (await get(account)) !== password) throw unavailable(backend.title);
    },
    delete: (account) => backend.remove(account),
  };
}
