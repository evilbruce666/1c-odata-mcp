import { spawn } from "node:child_process";

export interface RunResult {
  code: number | null;
  stdout: string;
}
export interface RunOptions {
  input?: string;
  timeoutMs?: number;
  shell?: boolean;
}
export type Run = (command: string, args: readonly string[], options?: RunOptions) => Promise<RunResult>;

/**
 * Запуск системной программы. Секрет передаётся только через stdin: аргументы видны всем процессам компьютера. stderr
 * отбрасывается — в нём может оказаться секрет, а текст ошибки уходит модели и в журнал. code null — программы нет или
 * вышло время.
 */
export const run: Run = (command, args, { input = "", timeoutMs = 30_000, shell = false } = {}) =>
  new Promise((resolve) => {
    const child = spawn(command, [...args], {
      shell,
      stdio: ["pipe", "pipe", "ignore"],
      windowsHide: true,
    });
    const chunks: Buffer[] = [];
    let done = false;
    const finish = (code: number | null) => {
      if (done) return;
      done = true;
      clearTimeout(timer);
      resolve({ code, stdout: Buffer.concat(chunks).toString("utf8") });
    };
    const timer = setTimeout(() => {
      child.kill();
      finish(null);
    }, timeoutMs);
    child.stdout.on("data", (chunk: Buffer) => chunks.push(chunk));
    child.stdin.on("error", () => undefined); // программа закрыла ввод раньше — исход покажет код возврата
    child.on("error", () => finish(null));
    child.on("close", (code) => finish(code));
    child.stdin.end(input);
  });
