import type { ConnectionConfig } from "../config/env.js";
import { logger } from "../logger.js";
import { ODataError } from "../odata/errors.js";
import type { Dialogs } from "./dialog.js";
import { run as realRun, type Run } from "./run.js";
import { accountOf, systemStore, type SecretStore } from "./store.js";
import { basicAuth, verifyPassword, type Verify } from "./verify.js";

export interface PasswordTools {
  store?: SecretStore | undefined;
  /** Окно ввода; без него (HTTP, --check, скрипты) пароль не спрашивают. */
  dialogs?: Dialogs | undefined;
  run?: Run;
  verify?: Verify;
  /** Сколько вызов инструмента ждёт ответа в окне: клиенты обрывают вызов примерно через минуту. */
  waitMs?: number;
}

/** Окон на базу за время работы процесса: забытый пароль не должен превращаться в бесконечные вопросы. */
const MAX_WINDOWS = 3;
const COMMAND_TIMEOUT_MS = 60_000;

/** На запрет входа 1С отвечает тем же 401, что и на неверный пароль, причину не называет. */
const LOGIN_HELP =
  "Если пароль верный, проверьте карточку этого пользователя в 1С: «Вход в приложение разрешён», нет предупреждения " +
  "«Нет прав на запуск», карточка записана после смены пароля.";

const authError = (message: string) => new ODataError({ kind: "auth", message });

/**
 * Пароль одной базы, если его нет в настройках: команда (ODATA_PASSWORD_COMMAND), хранилище ОС, окно. Находится при
 * первом обращении к 1С. Отвергнутый 1С пароль второй раз не отправляется: 1С блокирует пользователя за перебор.
 */
export class PasswordSource {
  private current: string | undefined;
  private readonly rejected = new Set<string>();
  private pending: Promise<string> | undefined;
  /** Открытое окно: вызовы ждут его, а не открывают второе. */
  private typed: Promise<string> | undefined;
  private windows = 0;
  /** Введён в окне, но 1С ещё не ответила успехом: в хранилище его пока нет. */
  private unsaved = false;
  private readonly store: SecretStore | undefined;

  constructor(
    private readonly conn: ConnectionConfig,
    private readonly tools: PasswordTools = {},
  ) {
    this.store = "store" in tools ? tools.store : systemStore();
  }

  async header(): Promise<string> {
    let password = this.current;
    if (password === undefined) {
      this.pending ??= this.find().finally(() => (this.pending = undefined));
      password = await this.pending;
      // Пока ждали, другой запрос мог узнать, что пароль не подходит: отвергнутый не запоминаем.
      if (!this.rejected.has(password)) this.current = password;
    }
    return basicAuth(this.conn.username, password);
  }

  /** 1С ответила 401 на этот пароль. */
  reject(header: string): void {
    if (this.current === undefined || basicAuth(this.conn.username, this.current) !== header) return;
    this.rejected.add(this.current);
    this.current = undefined;
    this.unsaved = false;
  }

  /** 1С приняла пароль: введённый в окне теперь можно сохранить. */
  accept(): void {
    if (this.unsaved && this.current !== undefined) void this.save(this.current);
  }

  private get who(): string {
    return `«${this.conn.label ?? this.conn.name}», пользователь ${this.conn.username}`;
  }

  private async find(): Promise<string> {
    if (this.conn.passwordCommand) return this.fromCommand(this.conn.passwordCommand);
    const stored = await this.store?.get(accountOf(this.conn));
    if (stored !== undefined && !this.rejected.has(stored)) return stored;
    if (this.tools.dialogs && (this.typed || this.windows < MAX_WINDOWS)) return this.ask(this.tools.dialogs);
    throw authError(
      (this.rejected.size
        ? `1С не приняла сохранённый пароль (${this.who}), повторно он не отправляется. ${LOGIN_HELP} `
        : `Не задан пароль 1С (${this.who}). `) + this.howTo(),
    );
  }

  private howTo(): string {
    const variable = this.conn.passwordEnv ?? "ODATA_PASSWORD";
    return this.store
      ? `Пользователю: выполните в терминале «npx -y 1c-odata-mcp login --config "<файл настроек приложения>"» — пароль будет записан в ${this.store.title}. Или задайте ${variable}. Пароль в чат не присылайте.`
      : `Задайте ${variable} в настройках.`;
  }

  private async fromCommand(command: string): Promise<string> {
    const variable = `${this.conn.passwordEnv ?? "ODATA_PASSWORD"}_COMMAND`;
    const r = await (this.tools.run ?? realRun)(command, [], { shell: true, timeoutMs: COMMAND_TIMEOUT_MS });
    const password = r.stdout.replace(/\r?\n$/, "");
    if (r.code !== 0 || !password)
      throw authError(
        `Команда из ${variable} не выдала пароль (${r.code === null ? "не запустилась или не ответила за минуту" : `код ${r.code}`}). Проверьте её в терминале.`,
      );
    if (this.rejected.has(password))
      throw authError(
        `1С не приняла пароль, который выдаёт команда из ${variable}, повторно он не отправляется.`,
      );
    return password;
  }

  /** Окно живёт отдельно от вызова: не дождались — вызов отвечает подсказкой, а ответ в окне пригодится следующему. */
  private async ask(dialogs: Dialogs): Promise<string> {
    if (!this.typed) {
      this.windows++;
      const again = this.rejected.size ? "Прежний пароль 1С не подошёл.\n\n" : "";
      this.typed = this.fromWindow(
        dialogs,
        `${again}Пароль 1С для базы ${this.who}\n${this.conn.baseUrl}\n\n` +
          (this.store ? `Пароль будет записан в ${this.store.title}.` : "Пароль не сохраняется."),
      ).finally(() => (this.typed = undefined));
      this.typed.catch(() => undefined); // окно закрыли, когда вызов его уже не ждал
    }
    let timer: NodeJS.Timeout | undefined;
    const late = new Promise<never>((_, refuse) => {
      timer = setTimeout(() => {
        refuse(
          authError(
            "На экране компьютера открыто окно 1c-odata-mcp с запросом пароля 1С. Попросите пользователя ввести пароль там (не в чате) и повторите вызов.",
          ),
        );
      }, this.tools.waitMs ?? 45_000);
    });
    try {
      return await Promise.race([this.typed, late]);
    } finally {
      clearTimeout(timer);
    }
  }

  private async fromWindow(dialogs: Dialogs, text: string): Promise<string> {
    const password = await dialogs.password(text);
    if (password === undefined) throw authError(`Пароль 1С не введён (${this.who}). ${this.howTo()}`);
    const verdict = await (this.tools.verify ?? verifyPassword)(this.conn, password);
    if (verdict === "wrong") {
      this.rejected.add(password);
      throw authError(
        `1С не приняла введённый пароль, он не сохранён. ${LOGIN_HELP} Повторите вызов — окно откроется снова.`,
      );
    }
    // Тот же пароль могли ввести снова после правки в 1С (разрешили вход, записали карточку): окон не больше MAX_WINDOWS.
    this.rejected.delete(password);
    this.current = password;
    this.unsaved = true;
    if (verdict === "ok") await this.save(password);
    return password;
  }

  private async save(password: string): Promise<void> {
    this.unsaved = false;
    try {
      await this.store?.set(accountOf(this.conn), password);
    } catch (error) {
      logger.warn(
        { database: this.conn.name, err: error instanceof Error ? error.message : String(error) },
        "Пароль 1С не сохранён, после перезапуска его придётся ввести снова",
      );
    }
  }
}
