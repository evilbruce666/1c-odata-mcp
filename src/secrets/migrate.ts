import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { dirname, join } from "node:path";
import { parseConfig, type ConnectionConfig } from "../config/env.js";
import { logger } from "../logger.js";
import { findPlainPasswords, removePasswords, type PlainEntry } from "./client-config.js";
import type { Dialogs } from "./dialog.js";
import { accountOf, type SecretStore } from "./store.js";
import type { Verify } from "./verify.js";

/** Базы записи, у которых пароль открытым текстом. */
export const plainConnections = (entry: PlainEntry): ConnectionConfig[] =>
  parseConfig(entry.env).connections.filter((c) => c.passwordEnv && entry.keys.includes(c.passwordEnv));

/**
 * Переносит пароли одной записи из файла настроек в хранилище ОС. Порядок не даёт потерять пароль: 1С его приняла →
 * записан и прочитан обратно → только после этого убран из файла.
 */
export async function moveEntry(
  entry: PlainEntry,
  store: SecretStore,
  verify: Verify,
  progress: (line: string) => void = () => undefined,
): Promise<void> {
  const connections = plainConnections(entry);
  for (const conn of connections) {
    // 1С отвечает секунды, а баз бывает несколько: без этой строки команда выглядит зависшей.
    progress(`  проверяю пароль в 1С: ${conn.label ?? conn.name}…`);
    const verdict = await verify(conn, conn.password!);
    if (verdict !== "ok")
      throw new Error(
        verdict === "wrong"
          ? `1С не приняла пароль базы «${conn.name}» из файла — ничего не перенесено`
          : `база «${conn.name}» сейчас не отвечает, проверить пароль нельзя — ничего не перенесено`,
      );
  }
  for (const conn of connections) await store.set(accountOf(conn), conn.password!);
  removePasswords(
    entry.path,
    entry.name,
    connections.map((c) => c.passwordEnv!),
  );
}

export const MIGRATE_COMMAND = "npx -y 1c-odata-mcp migrate";
const DAY_MS = 86_400_000;
const LATER_DAYS = 30;
const stateFile = () => join(homedir(), ".1c-odata-mcp", "password-migration.json");

export interface OfferOptions {
  store: SecretStore | undefined;
  dialogs: Dialogs | undefined;
  verify: Verify;
  configs?: readonly string[];
  state?: string;
  now?: () => number;
}

/**
 * Предложение перенести пароль для тех, у кого он уже в настройках: одно окно после первого успешного ответа 1С.
 * Без согласия файл не меняется, а коннектор работает как работал.
 */
export class MigrationOffer {
  private readonly entries: PlainEntry[];
  private asked = false;
  constructor(
    connections: readonly ConnectionConfig[],
    private readonly options: OfferOptions,
  ) {
    // Только записи, с которыми запущен этот процесс: адрес, логин и пароль совпадают. Чужие настройки не трогаем.
    const own = new Set(connections.filter((c) => c.password).map((c) => `${accountOf(c)}\n${c.password}`));
    this.entries = !options.store
      ? []
      : findPlainPasswords(options.configs).filter((entry) => {
          try {
            const plain = plainConnections(entry);
            return plain.length > 0 && plain.every((c) => own.has(`${accountOf(c)}\n${c.password}`));
          } catch {
            return false;
          }
        });
  }

  /** Для health_check: что сказать пользователю; undefined — открытого пароля в файлах приложений не нашли. */
  notice(): string | undefined {
    if (!this.entries.length) return undefined;
    return (
      `Пароль 1С лежит открытым текстом в файле настроек: ${this.files()}. Всё работает; чтобы перенести его в ` +
      `${this.options.store!.title}, пользователь может выполнить в терминале «${MIGRATE_COMMAND}» — вводить пароль заново не нужно.`
    );
  }

  private files(): string {
    return [...new Set(this.entries.map((e) => e.path))].join(", ");
  }

  async offer(): Promise<void> {
    const { dialogs, store, verify } = this.options;
    if (this.asked || !dialogs || !store || !this.entries.length || !this.due()) return;
    this.asked = true;
    // Отметка до окна: приложение запускает несколько копий сервера, спросить должна одна.
    this.remember(DAY_MS);
    const answer = await dialogs.choose(
      `Пароль 1С сейчас лежит открытым текстом в файле:\n${this.files()}\n\n` +
        `Перенести его в ${store.title}? Вводить пароль заново не нужно, настройки останутся прежними, из файла уйдёт только пароль.`,
      ["Больше не спрашивать", "Не сейчас", "Перенести"],
    );
    if (answer === 0) return this.remember(Infinity);
    if (answer !== 2) return this.remember(LATER_DAYS * DAY_MS);
    const failed: string[] = [];
    for (const entry of [...this.entries]) {
      try {
        await moveEntry(entry, store, verify);
        this.entries.splice(this.entries.indexOf(entry), 1);
      } catch (error) {
        failed.push(error instanceof Error ? error.message : String(error));
      }
    }
    if (failed.length) logger.warn({ err: failed }, "Пароль 1С перенесён не полностью");
    await dialogs.choose(
      failed.length
        ? `Перенести не получилось, коннектор работает по-прежнему.\n\n${failed.join("\n")}`
        : `Готово: пароль 1С записан в ${store.title}, из файла настроек он убран.`,
      ["Понятно"],
    );
  }

  private due(): boolean {
    const file = this.options.state ?? stateFile();
    if (!existsSync(file)) return true;
    try {
      const { askAfter } = JSON.parse(readFileSync(file, "utf8")) as { askAfter: number | null };
      return askAfter !== null && (this.options.now ?? Date.now)() >= askAfter;
    } catch {
      return true;
    }
  }

  /** null — больше не спрашивать. */
  private remember(ms: number): void {
    const file = this.options.state ?? stateFile();
    try {
      mkdirSync(dirname(file), { recursive: true, mode: 0o700 });
      const askAfter = Number.isFinite(ms) ? (this.options.now ?? Date.now)() + ms : null;
      writeFileSync(file, JSON.stringify({ askAfter }), { mode: 0o600 });
    } catch (error) {
      logger.warn({ err: String(error) }, "Ответ про перенос пароля не сохранён");
    }
  }
}
