import {
  mkdtempSync,
  readFileSync,
  rmSync,
  statSync,
  symlinkSync,
  writeFileSync,
  lstatSync,
  readdirSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { runPasswords, type PasswordCliIo } from "../src/cli/passwords.js";
import { runCheck } from "../src/cli/check.js";
import { parseConfig } from "../src/config/env.js";
import { ServerContext } from "../src/context.js";
import type { ClientTools } from "../src/odata/client.js";
import { findPlainPasswords, readClientConfig, removePasswords } from "../src/secrets/client-config.js";
import type { Dialogs } from "../src/secrets/dialog.js";
import { systemDialogs } from "../src/secrets/dialog.js";
import { MigrationOffer } from "../src/secrets/migrate.js";
import { run as realRun, type Run } from "../src/secrets/run.js";
import { accountOf, systemStore, type SecretStore } from "../src/secrets/store.js";

const URL_1C = "https://host.invalid/db/odata/standard.odata/";
const GOOD = 'пароль "секрет" \\ 987 ';
const BASE = { ODATA_BASE_URL: URL_1C, ODATA_USERNAME: "Иванов" };
const ACCOUNT = `Иванов @ ${URL_1C}`;
const basic = (password: string) => `Basic ${Buffer.from(`Иванов:${password}`).toString("base64")}`;

let dir: string;
let sent: string[];
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), "1c-pass-"));
  sent = [];
  // 1С: свой пароль — 200, другой — 401.
  vi.stubGlobal("fetch", async (_: string, init: { headers: Record<string, string> }) => {
    sent.push(init.headers.Authorization!);
    return init.headers.Authorization === basic(GOOD)
      ? new Response('{"value":[]}', { status: 200, headers: { "Content-Type": "application/json" } })
      : new Response("", { status: 401 });
  });
});
afterEach(() => {
  vi.unstubAllGlobals();
  rmSync(dir, { recursive: true, force: true });
});

function memoryStore(initial: Record<string, string> = {}) {
  const data = new Map(Object.entries(initial));
  const store: SecretStore = {
    title: "связку ключей",
    get: async (a) => data.get(a),
    set: async (a, p) => void data.set(a, p),
    delete: async (a) => data.delete(a),
  };
  return { data, store };
}
/** Окно, в котором по очереди вводят эти пароли; undefined — «Отмена». */
function typed(...answers: Array<string | undefined>) {
  const texts: string[] = [];
  const dialogs: Dialogs = {
    password: async (text) => {
      texts.push(text);
      return answers[texts.length - 1];
    },
    choose: async () => undefined,
  };
  return { dialogs, texts };
}
const connect = (tools: ClientTools, env: Record<string, string> = BASE) =>
  new ServerContext(parseConfig({ ...env, ODATA_RETRIES: "0" }), tools).db().client;
const read = (client: ReturnType<typeof connect>) => client.getCollection("Catalog_Контрагенты");

describe("прежние настройки работают как раньше", () => {
  it("пароль из настроек: тот же заголовок, ни хранилище, ни окно не нужны", async () => {
    const store = { title: "x", get: vi.fn(), set: vi.fn(), delete: vi.fn() };
    const w = typed("другой");
    await read(connect({ store, dialogs: w.dialogs }, { ...BASE, ODATA_PASSWORD: GOOD }));
    expect(sent).toEqual([basic(GOOD)]);
    expect(store.get).not.toHaveBeenCalled();
    expect(w.texts).toEqual([]);
  });

  it("неверный пароль из настроек: прежняя ошибка, окно не открывается", async () => {
    const w = typed(GOOD);
    const client = connect({ ...memoryStore(), dialogs: w.dialogs }, { ...BASE, ODATA_PASSWORD: "не тот" });
    await expect(read(client)).rejects.toThrow(/Ошибка авторизации \(401\)/);
    expect(w.texts).toEqual([]);
  });

  it("пароль и команда вместе — отказ; HTTP без пароля — отказ при старте", () => {
    expect(() => parseConfig({ ...BASE, ODATA_PASSWORD: "p", ODATA_PASSWORD_COMMAND: "c" })).toThrow(
      /вместе не задаются/,
    );
    const http = { ...BASE, MCP_TRANSPORT: "http", MCP_HTTP_TOKEN: "x".repeat(32) };
    expect(() => parseConfig(http)).toThrow(/не задан ODATA_PASSWORD/);
    expect(() => parseConfig({ ...http, ODATA_PASSWORD_COMMAND: "c" })).not.toThrow();
  });
});

describe("пароль не в настройках", () => {
  it("берётся из хранилища один раз", async () => {
    const { store } = memoryStore({ [ACCOUNT]: GOOD });
    const get = vi.spyOn(store, "get");
    const client = connect({ store });
    await Promise.all([read(client), read(client)]);
    await read(client);
    expect(get).toHaveBeenCalledTimes(1);
    expect(sent).toEqual([basic(GOOD), basic(GOOD), basic(GOOD)]);
  });

  it("на другой адрес сохранённый пароль не уходит", async () => {
    const { store } = memoryStore({ [ACCOUNT]: GOOD });
    const client = connect({ store }, { ...BASE, ODATA_BASE_URL: "https://chuzhoy.invalid/odata/" });
    await expect(read(client)).rejects.toThrow(/Не задан пароль 1С/);
    expect(sent).toEqual([]);
  });

  it("окно: одно на параллельные вызовы, подошедший пароль сохраняется", async () => {
    const { store, data } = memoryStore();
    const w = typed(GOOD);
    const client = connect({ store, dialogs: w.dialogs });
    await Promise.all([read(client), read(client), read(client)]);
    expect(w.texts).toHaveLength(1);
    expect(w.texts[0]).toContain(URL_1C);
    expect(data.get(ACCOUNT)).toBe(GOOD);
  });

  it("неподошедший не сохраняется; окон, а значит и попыток, не больше трёх", async () => {
    const { store, data } = memoryStore();
    const w = typed("мимо", "мимо", undefined, GOOD);
    const client = connect({ store, dialogs: w.dialogs });
    await expect(read(client)).rejects.toThrow(/не приняла введённый пароль/);
    await expect(read(client)).rejects.toThrow(/не приняла введённый пароль/);
    await expect(read(client)).rejects.toThrow(/не введён/);
    await expect(read(client)).rejects.toThrow(/1c-odata-mcp login/);
    expect(w.texts).toHaveLength(3);
    expect(sent).toEqual([basic("мимо"), basic("мимо")]);
    expect(data.size).toBe(0);
  });

  it("пароль в 1С сменили: старый отправлен один раз, новый спрашивает окно и заменяет его", async () => {
    const { store, data } = memoryStore({ [ACCOUNT]: "старый" });
    const w = typed(GOOD);
    const client = connect({ store, dialogs: w.dialogs });
    await expect(read(client)).rejects.toThrow(/401/);
    await read(client);
    expect(w.texts[0]).toContain("Прежний пароль 1С не подошёл");
    expect(sent.filter((h) => h === basic("старый"))).toHaveLength(1);
    expect(data.get(ACCOUNT)).toBe(GOOD);
  });

  it("сменили без окна: новый пароль из login подхватывается без перезапуска", async () => {
    const { store, data } = memoryStore({ [ACCOUNT]: "старый" });
    const client = connect({ store });
    await expect(read(client)).rejects.toThrow(/401/);
    await expect(read(client)).rejects.toThrow(/повторно он не отправляется/);
    data.set(ACCOUNT, GOOD);
    await read(client);
    expect(sent).toEqual([basic("старый"), basic(GOOD)]);
  });

  it("запросы в очереди не отправляют пароль, отвергнутый, пока они ждали", async () => {
    const { store } = memoryStore({ [ACCOUNT]: "старый" });
    const client = connect({ store }, { ...BASE, ODATA_MAX_CONCURRENT_REQUESTS: "1" });
    const results = await Promise.allSettled(Array.from({ length: 8 }, () => read(client)));
    expect(results.every((r) => r.status === "rejected")).toBe(true);
    expect(sent).toEqual([basic("старый")]);
  });

  it("вызов не дождался окна: подсказка, а введённое позже достаётся следующему вызову", async () => {
    let answer!: (p: string) => void;
    let opened = 0;
    const dialogs: Dialogs = {
      password: () => (opened++, new Promise((r) => (answer = r))),
      choose: async () => undefined,
    };
    const client = connect({ ...memoryStore(), dialogs, waitMs: 20 });
    await expect(read(client)).rejects.toThrow(/открыто окно/);
    await expect(read(client)).rejects.toThrow(/открыто окно/);
    const next = read(client);
    answer(GOOD);
    await next;
    expect(opened).toBe(1);
  });

  it("проверить сразу не вышло: пароль сохраняется после первого успешного ответа", async () => {
    const { store, data } = memoryStore();
    const client = connect({ store, dialogs: typed(GOOD).dialogs, verify: async () => "unknown" });
    await read(client);
    await vi.waitFor(() => expect(data.get(ACCOUNT)).toBe(GOOD));
  });
});

describe("команда вместо пароля", () => {
  const env = { ...BASE, ODATA_PASSWORD_COMMAND: "pass show 1c" };
  it("вывод без перевода строки — пароль; команда выполняется один раз", async () => {
    const run = vi.fn<Run>(async () => ({ code: 0, stdout: `${GOOD}\n` }));
    const client = connect({ run }, env);
    await read(client);
    await read(client);
    expect(run).toHaveBeenCalledTimes(1);
    expect(sent[0]).toBe(basic(GOOD));
  });
  it("отказ команды: код без вывода; неподошедший повторно не уходит", async () => {
    const bad = connect({ run: async () => ({ code: 1, stdout: "тайна" }) }, env);
    const error = await read(bad).catch((e: Error) => e);
    expect((error as Error).message).toMatch(/ODATA_PASSWORD_COMMAND.*код 1/);
    expect((error as Error).message).not.toContain("тайна");
    const wrong = connect({ run: async () => ({ code: 0, stdout: "мимо" }) }, env);
    await expect(read(wrong)).rejects.toThrow(/401/);
    await expect(read(wrong)).rejects.toThrow(/повторно он не отправляется/);
    expect(sent).toEqual([basic("мимо")]);
  });
  it.skipIf(process.platform === "win32")("настоящая оболочка", async () => {
    expect(await realRun("printf %s a | tr a b", [], { shell: true })).toEqual({ code: 0, stdout: "b" });
    expect((await realRun("нет-такой-программы", [])).code).toBeNull();
  });
});

/* ─── файлы настроек ─────────────────────────────────────────────────────────────────────────────────────────────── */

const json = (password: string | undefined, extra = "") => `{
  "theme": "dark",
  "mcpServers": {
    "другой": { "command": "x", "env": { "ODATA_PASSWORD": "чужой" } },
    "1c-odata": {
      "command": "npx",
      "args": ["-y", "1c-odata-mcp"],
      "env": {
        "ODATA_BASE_URL": "${URL_1C}",
        "ODATA_USERNAME": "Иванов"${password === undefined ? "" : `,\n        "ODATA_PASSWORD": ${JSON.stringify(password)}`}${extra}
      }
    }
  }
}
`;
const file = (name: string, text: string) => {
  const path = join(dir, name);
  writeFileSync(path, text, { mode: 0o600 });
  return path;
};

describe("пароль уходит из файла, остальное не меняется", () => {
  it("JSON: ключ последний, в середине, у чужой записи тот же ключ", () => {
    const last = file("a.json", json(GOOD));
    removePasswords(last, "1c-odata", ["ODATA_PASSWORD"]);
    expect(readFileSync(last, "utf8")).toBe(json(undefined));
    const profile = ',\n        "TOOLS_PROFILE": "read"';
    const middle = file("b.json", json(GOOD, profile));
    removePasswords(middle, "1c-odata", ["ODATA_PASSWORD"]);
    expect(readFileSync(middle, "utf8")).toBe(json(undefined, profile));
    if (process.platform !== "win32") expect(statSync(middle).mode & 0o777).toBe(0o600);
    expect(readdirSync(dir).filter((f) => f.endsWith(".tmp"))).toEqual([]);
  });

  it("JSON в одну строку, с BOM и CRLF", () => {
    const one = file(
      "c.json",
      '{"servers":{"1c-odata":{"env":{"ODATA_PASSWORD":"p","ODATA_USERNAME":"u"}}}}',
    );
    removePasswords(one, "1c-odata", ["ODATA_PASSWORD"]);
    expect(readFileSync(one, "utf8")).toBe('{"servers":{"1c-odata":{"env":{"ODATA_USERNAME":"u"}}}}');
    const crlf = (p?: string) =>
      `\uFEFF${json(p, ',\n        "READ_ONLY": "true"')}`.replaceAll("\n", "\r\n");
    const win = file("d.json", crlf("p"));
    removePasswords(win, "1c-odata", ["ODATA_PASSWORD"]);
    expect(readFileSync(win, "utf8")).toBe(crlf());
  });

  it("Codex (TOML) и .env", () => {
    const toml = (line: string) =>
      `model = "x"\n[mcp_servers.1c-odata]\ncommand = "npx"\n\n[mcp_servers.1c-odata.env]\nODATA_BASE_URL = "${URL_1C}"\nODATA_USERNAME = "Иванов"\n${line}TOOLS_PROFILE = "read"\n\n[mcp_servers.two.env]\nODATA_PASSWORD = "чужой"\n`;
    const t = file("config.toml", toml('ODATA_PASSWORD = "a\\"b" # мой\n'));
    expect(readClientConfig(t)[0]!.env.ODATA_PASSWORD).toBe('a"b');
    removePasswords(t, "1c-odata", ["ODATA_PASSWORD"]);
    expect(readFileSync(t, "utf8")).toBe(toml(""));
    const e = file("my.env", 'A=1\nODATA_DB_IP_PASSWORD="p"\nB=2\n');
    removePasswords(e, ".env", ["ODATA_DB_IP_PASSWORD"]);
    expect(readFileSync(e, "utf8")).toBe("A=1\nB=2\n");
  });

  it("файл-ссылка остаётся ссылкой", () => {
    const real = file("real.json", json(GOOD));
    const link = join(dir, "link.json");
    symlinkSync(real, link);
    removePasswords(link, "1c-odata", ["ODATA_PASSWORD"]);
    expect(lstatSync(link).isSymbolicLink()).toBe(true);
    expect(readFileSync(real, "utf8")).toBe(json(undefined));
  });

  it("без потерь не получается — файл не тронут", () => {
    const text = 'A="x\nODATA_PASSWORD=внутри значения\n"\nODATA_PASSWORD=p\n';
    const e = file(".env", text);
    expect(() => removePasswords(e, ".env", ["ODATA_PASSWORD"])).toThrow(/не изменён/);
    expect(readFileSync(e, "utf8")).toBe(text);
  });

  it("файл не в UTF-8 не переписывается", () => {
    const path = join(dir, "cp.env");
    const bytes = Buffer.concat([Buffer.from([0x23, 0xef, 0xf0, 0x0a]), Buffer.from("ODATA_PASSWORD=p\n")]);
    writeFileSync(path, bytes);
    expect(() => removePasswords(path, ".env", ["ODATA_PASSWORD"])).toThrow(/не изменён/);
    expect(readFileSync(path).equals(bytes)).toBe(true);
  });

  it("подстановка приложения — не открытый пароль; битый файл пропускается", () => {
    const paths = [file("s.json", json("${input:pass}")), file("x.json", "{ битый"), join(dir, "нет.json")];
    expect(findPlainPasswords(paths)).toEqual([]);
  });
});

/* ─── перенос ────────────────────────────────────────────────────────────────────────────────────────────────────── */

const verify = async (_: unknown, p: string) => (p === GOOD ? "ok" : "wrong") as "ok" | "wrong";

describe("переход со старого способа одним окном", () => {
  function offer(
    path: string,
    answers: Array<number | undefined>,
    store = memoryStore().store,
    password = GOOD,
  ) {
    const texts: string[] = [];
    const dialogs: Dialogs = {
      password: async () => undefined,
      choose: async (text) => (texts.push(text), answers[texts.length - 1]),
    };
    const { connections } = parseConfig({ ...BASE, ODATA_PASSWORD: password });
    const make = (now = 0) =>
      new MigrationOffer(connections, {
        store,
        dialogs,
        verify,
        configs: [path],
        state: join(dir, "state.json"),
        now: () => now,
      });
    return { texts, make };
  }

  it("согласие: пароль в хранилище, из файла убран, следующий запуск работает без него", async () => {
    const { store, data } = memoryStore();
    const path = file("a.json", json(GOOD));
    const o = offer(path, [2, 0], store);
    const m = o.make();
    expect(m.notice()).toContain(path);
    expect(m.notice()).not.toContain(GOOD.trim());
    await Promise.all([m.offer(), m.offer()]);
    expect(o.texts).toHaveLength(2);
    expect(o.texts[1]).toContain("Готово");
    expect(data.get(ACCOUNT)).toBe(GOOD);
    expect(m.notice()).toBeUndefined();
    const env = readClientConfig(path)[0]!.env as Record<string, string>;
    expect(env.ODATA_PASSWORD).toBeUndefined();
    await read(connect({ store }, env));
    expect(sent).toEqual([basic(GOOD)]);
  });

  it("отказ: файл прежний; «не сейчас» — месяц тишины, «больше не спрашивать» — навсегда", async () => {
    const path = file("a.json", json(GOOD));
    const o = offer(path, [1, 0]);
    const DAY = 86_400_000;
    await o.make(0).offer();
    await o.make(29 * DAY).offer();
    expect(o.texts).toHaveLength(1);
    await o.make(31 * DAY).offer();
    await o.make(9999 * DAY).offer();
    expect(o.texts).toHaveLength(2);
    expect(readFileSync(path, "utf8")).toBe(json(GOOD));
  });

  it("хранилище подвело: файл не тронут, человеку сказано", async () => {
    const path = file("a.json", json(GOOD));
    const store: SecretStore = {
      ...memoryStore().store,
      set: async () => Promise.reject(new Error("заперто")),
    };
    const o = offer(path, [2, 0], store);
    await o.make().offer();
    expect(o.texts[1]).toMatch(/Перенести не получилось[\s\S]*заперто/);
    expect(readFileSync(path, "utf8")).toBe(json(GOOD));
  });

  it("в файле другой пароль или пароля нет — не спрашивает", async () => {
    const other = offer(file("a.json", json("другой")), [2]);
    expect(other.make().notice()).toBeUndefined();
    await other.make().offer();
    const none = offer(file("b.json", json(undefined)), [2]);
    await none.make().offer();
    expect([...other.texts, ...none.texts]).toEqual([]);
  });

  it("предложение приходит после первого успешного ответа 1С, один раз", async () => {
    const onConnected = vi.fn();
    const client = connect({ onConnected }, { ...BASE, ODATA_PASSWORD: GOOD });
    await read(client);
    await read(client);
    expect(onConnected).toHaveBeenCalledTimes(1);
    const refused = connect({ onConnected }, { ...BASE, ODATA_PASSWORD: "мимо" });
    await read(refused).catch(() => undefined);
    expect(onConnected).toHaveBeenCalledTimes(1);
  });
});

describe("команды login, logout, migrate", () => {
  function cli(over: Partial<PasswordCliIo> = {}) {
    const out: string[] = [];
    const print = (l: string) => void out.push(l);
    const io: PasswordCliIo = {
      print,
      secret: async () => GOOD,
      confirm: async () => true,
      store: memoryStore().store,
      verify,
      configs: [],
      ...over,
    };
    return {
      run: (args: string[], env = {}) => runPasswords(args, env, print, io),
      text: () => out.join("\n"),
    };
  }

  it("login из файла без пароля, потом logout", async () => {
    const { store, data } = memoryStore();
    const path = file("a.json", json(undefined));
    const c = cli({ store });
    expect(await c.run(["login", "--config", path])).toBe(0);
    expect(data.get(ACCOUNT)).toBe(GOOD);
    expect(c.text()).not.toContain(GOOD.trim());
    expect(await c.run(["logout", "--config", path])).toBe(0);
    expect(data.size).toBe(0);
  });

  it("login: неподошедший и непроверенный не сохраняются", async () => {
    for (const verdict of ["wrong", "unknown"] as const) {
      const { store, data } = memoryStore();
      expect(await cli({ store, verify: async () => verdict }).run(["login"], BASE)).toBe(1);
      expect(data.size).toBe(0);
    }
    const c = cli();
    expect(await c.run(["login"])).toBe(1);
    expect(c.text()).toContain("--config");
  });

  it("migrate: переносит все найденные файлы; без согласия и при отказе 1С файл цел", async () => {
    const { store, data } = memoryStore();
    const good = file("a.json", json(GOOD));
    const stale = file("b.json", json("старый"));
    const broken = file("c.json", json(GOOD).replace(URL_1C, "не адрес"));
    const no = cli({ store, configs: [good], confirm: async () => false });
    expect(await no.run(["migrate"])).toBe(1);
    expect(readFileSync(good, "utf8")).toBe(json(GOOD));
    const c = cli({ store, configs: [good, stale, broken] });
    expect(await c.run(["migrate", "--yes"])).toBe(1);
    expect(readFileSync(good, "utf8")).toBe(json(undefined));
    expect(readFileSync(stale, "utf8")).toBe(json("старый"));
    expect(c.text()).toContain("проверяю пароль в 1С: default…");
    expect(c.text()).toContain("не приняла пароль");
    expect(c.text()).toContain("Пропущено");
    expect(c.text()).not.toMatch(/старый|секрет/);
    expect(data.get(ACCOUNT)).toBe(GOOD);
  });

  // Ревью 24.12: HTTP-сервер без пароля в настройках не запускается, а --check сам советовал перенос.
  it("migrate и --check: запись HTTP-сервера не трогают и переноса не советуют", async () => {
    const text = `MCP_TRANSPORT=http\nMCP_HTTP_TOKEN=${"x".repeat(32)}\nODATA_BASE_URL=${URL_1C}\nODATA_USERNAME=u\nODATA_PASSWORD=p\n`;
    const path = file(".env", text);
    const c = cli();
    await c.run(["migrate", "--yes", "--config", path]);
    expect(c.text()).toContain("MCP_TRANSPORT=http пропущена");
    expect(readFileSync(path, "utf8")).toBe(text);
    const out: string[] = [];
    await runCheck(["--check", "--config", path], {}, (l) => out.push(l));
    expect(out.join("\n")).not.toContain("migrate");
  });

  it("migrate: пароль есть, а файл не разобран — сказано и код 1, а не «паролей нет»", async () => {
    const inline = file(
      "config.toml",
      '[mcp_servers.1c-odata]\ncommand = "npx"\nenv = { ODATA_PASSWORD = "p" }\n',
    );
    const commented = file("mcp.json", `// мой\n${json(GOOD)}`);
    const c = cli({ configs: [inline, commented] });
    expect(await c.run(["migrate", "--yes"])).toBe(1);
    expect(c.text()).toContain(`Не разобрано: ${inline}`);
    expect(c.text()).toContain(`Не разобрано: ${commented}`);
    expect(c.text()).not.toContain("не найдено");
  });

  it("migrate: .env из шаблона — примеры в комментариях не считаются паролем", async () => {
    const example = readFileSync(".env.example", "utf8");
    const path = file(".env", example.replace(/^ODATA_PASSWORD=.*$/m, ""));
    const c = cli();
    expect(await c.run(["migrate", "--config", path])).toBe(0);
    expect(c.text()).not.toContain("Не разобрано");
  });

  it("migrate: нечего переносить — 0, опечатка в пути — ошибка", async () => {
    expect(await cli().run(["migrate"])).toBe(0);
    expect(await cli().run(["migrate", "--config", join(dir, "нет.json")])).toBe(1);
  });

  it("--check --config подсказывает перенос и не печатает пароль", async () => {
    const out: string[] = [];
    await runCheck(["--check", "--config", file("a.json", json(GOOD))], {}, (l) => out.push(l));
    expect(out.join("\n")).toContain("migrate --config");
    expect(out.join("\n")).not.toContain("секрет");
  });
});

/* ─── системные программы ────────────────────────────────────────────────────────────────────────────────────────── */

describe("секрет не попадает в аргументы процессов", () => {
  it.each(["darwin", "linux", "win32"] as const)("%s", async (platform) => {
    const calls: string[] = [];
    let kept = "";
    const run: Run = async (command, args, options) => {
      calls.push([command, ...args].join(" "));
      const input = options?.input ?? "";
      if (platform === "win32") return { code: 0, stdout: input };
      if (input) kept = platform === "darwin" ? /-w "([^"]+)"/.exec(input)![1]! : input;
      return { code: 0, stdout: input ? "" : kept };
    };
    const store = systemStore({ platform, run, file: join(dir, "p.json") })!;
    await store.set(ACCOUNT, GOOD);
    expect(await store.get(ACCOUNT)).toBe(GOOD);
    expect(calls.join("\n")).not.toContain(Buffer.from(GOOD).toString("base64"));
    expect(calls.join("\n")).not.toContain("секрет");
  });

  it("запись «удалась», а прочиталось другое — ошибка", async () => {
    const store = systemStore({ platform: "darwin", run: async () => ({ code: 0, stdout: "" }) })!;
    await expect(store.set(ACCOUNT, GOOD)).rejects.toThrow(/связку ключей/);
  });

  it("окно: тексты — аргументами, пробел в конце пароля сохраняется", async () => {
    const run = vi.fn<Run>(async () => ({ code: 0, stdout: `${GOOD}\n` }));
    const d = systemDialogs("darwin", run)!;
    expect(await d.password('база "x" & (do shell script "y")')).toBe(GOOD);
    expect(run.mock.calls[0]![1][1]).not.toContain("do shell");
    expect(
      await systemDialogs("darwin", async () => ({ code: 1, stdout: "" }))!.password("x"),
    ).toBeUndefined();
    expect(systemDialogs("win32")).toBeUndefined();
  });
});

// Настоящее хранилище ОС: macOS и Windows — всегда, Linux — где есть Secret Service (SECRET_SERVICE=1).
describe.skipIf(process.platform === "linux" && !process.env.SECRET_SERVICE)(
  "настоящее хранилище системы",
  () => {
    it("записать, заменить, прочитать, удалить", { timeout: 60_000 }, async () => {
      const service = `1c-odata-mcp-test-${process.pid}`;
      const store = systemStore({ service, file: join(dir, "passwords.json") })!;
      const account = accountOf({ username: 'Иванов "И" \\ к', baseUrl: "https://host.invalid/база/odata/" });
      try {
        expect(await store.get(account)).toBeUndefined();
        await store.set(account, "первый");
        await store.set(account, GOOD);
        expect(await store.get(account)).toBe(GOOD);
        expect(await store.get(`${account}x`)).toBeUndefined();
      } finally {
        expect(await store.delete(account)).toBe(true);
      }
      expect(await store.get(account)).toBeUndefined();
    });
  },
);

describe("верный пароль, но нет прав", () => {
  it("отказ на чтении текста ($count) — тоже не повод отвергать пароль", async () => {
    vi.stubGlobal("fetch", async (url: string, init: { headers: Record<string, string> }) => {
      sent.push(init.headers.Authorization!);
      if (!url.includes("$count")) return new Response('{"value":[]}', { status: 200 });
      expect(init.headers["Accept"]).toBe("application/json");
      return new Response("<m:error><m:message>Доступ запрещен</m:message></m:error>", { status: 401 });
    });
    const client = connect({ store: memoryStore({ [ACCOUNT]: GOOD }).store });
    await expect(client.getText("Catalog_Х/$count")).rejects.toThrow(/Нет прав в 1С/);
    await read(client);
    expect(sent).toHaveLength(2);
  });

  it("проверка введённого пароля: нет прав на корень — пароль верный", async () => {
    vi.stubGlobal("fetch", async () => new Response(DENIED, { status: 401 }));
    const { verifyPassword } = await import("../src/secrets/verify.js");
    expect(await verifyPassword({ baseUrl: URL_1C, username: "u" }, "p")).toBe("ok");
    vi.stubGlobal("fetch", async () => new Response("", { status: 401 }));
    expect(await verifyPassword({ baseUrl: URL_1C, username: "u" }, "p")).toBe("wrong");
  });

  const DENIED = '{"odata.error":{"code":"20","message":{"lang":"ru","value":"Доступ запрещен"}}}';

  it("401 с отказом в правах не отвергает пароль: следующие запросы идут с ним", async () => {
    const { store } = memoryStore({ [ACCOUNT]: GOOD });
    vi.stubGlobal("fetch", async (url: string, init: { headers: Record<string, string> }) => {
      sent.push(init.headers.Authorization!);
      return decodeURIComponent(url).includes("Catalog_Закрыто")
        ? new Response(DENIED, { status: 401 })
        : new Response('{"value":[]}', { status: 200 });
    });
    const client = connect({ store });
    await expect(client.getCollection("Catalog_Закрыто")).rejects.toThrow(/Нет прав в 1С/);
    await read(client);
    expect(sent).toEqual([basic(GOOD), basic(GOOD)]);
  });

  it("вход запретили, потом разрешили: тот же пароль в новом окне принимается", async () => {
    let open = false;
    vi.stubGlobal("fetch", async () =>
      open ? new Response('{"value":[]}', { status: 200 }) : new Response("", { status: 401 }),
    );
    const { store, data } = memoryStore();
    const w = typed(GOOD, GOOD);
    const client = connect({ store, dialogs: w.dialogs });
    await expect(read(client)).rejects.toThrow(/Вход в приложение разрешён/);
    open = true;
    await read(client);
    expect(data.get(ACCOUNT)).toBe(GOOD);
    // Пароль снова в работе: следующий запрос окна не открывает.
    await read(client);
    expect(w.texts).toHaveLength(2);
  });
});
