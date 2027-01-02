import { StdioServerTransport } from "@modelcontextprotocol/server/stdio";
import { loadConfig, unencryptedDatabases, type HttpTransport } from "./config/env.js";
import { ServerContext } from "./context.js";
import { createServer } from "./mcp/server.js";
import { logger } from "./logger.js";
import { runtimeNotice } from "./runtime.js";
import { systemDialogs } from "./secrets/dialog.js";
import { MigrationOffer } from "./secrets/migrate.js";
import { systemStore } from "./secrets/store.js";
import { verifyPassword } from "./secrets/verify.js";

const SHUTDOWN_TIMEOUT_MS = 8_000;

async function main(): Promise<void> {
  const cfg = loadConfig();
  const unencrypted = unencryptedDatabases(cfg.connections);
  if (unencrypted.length) {
    logger.warn(
      { databases: unencrypted },
      "Адрес 1С без HTTPS: логин и пароль идут открытым текстом. Если сеть не защищена, используйте https://",
    );
  }
  for (const text of [...cfg.warnings, runtimeNotice()]) if (text) logger.warn(text);
  if (cfg.http) return runHttp(new ServerContext(cfg), cfg.http);
  // Окна — только у локального сервера: за компьютером сидит тот, чей это пароль.
  const dialogs = systemDialogs();
  const store = systemStore();
  const migration = new MigrationOffer(cfg.connections, { store, dialogs, verify: verifyPassword });
  const ctx = new ServerContext(cfg, {
    store,
    dialogs,
    onConnected: () =>
      void migration.offer().catch((err) => logger.warn({ err: String(err) }, "Перенос пароля")),
  });
  ctx.passwordNotice = () => migration.notice();
  const server = createServer(ctx);

  const transport = new StdioServerTransport();
  transport.onclose = () => ctx.stopLoading();
  await server.connect(transport);

  // Логи только в stderr — stdout занят JSON-RPC.
  logger.info(
    {
      databases: cfg.connections.map((c) => c.name),
      default: cfg.defaultName,
      readOnly: cfg.behavior.readOnly,
    },
    "1c-odata-mcp запущен (stdio)",
  );
}

async function runHttp(ctx: ServerContext, http: HttpTransport): Promise<void> {
  const { startHttpServer } = await import("./http.js");
  const { port, close } = await startHttpServer(ctx, http);
  logger.info(
    { host: http.host, port, readOnly: ctx.behavior.readOnly },
    ctx.behavior.readOnly
      ? "1c-odata-mcp запущен (http, только чтение)"
      : "1c-odata-mcp запущен (http, запись включена)",
  );
  for (const signal of ["SIGTERM", "SIGINT"] as const) {
    process.once(signal, () => {
      // Запрос к 1С может идти минуты: контейнер не должен ждать его дольше обычного срока остановки.
      setTimeout(() => process.exit(0), SHUTDOWN_TIMEOUT_MS).unref();
      void close().then(() => process.exit(0));
    });
  }
}

main().catch((err) => {
  const message = err instanceof Error ? err.message : String(err);
  logger.error({ err: message }, "Фатальная ошибка старта");
  // Под MCP-клиентом лог идёт в файл — причину отказа дублируем в stderr: клиент показывает её
  // пользователю (процесс всё равно завершается, «чистый stderr» здесь уже не нужен).
  process.stderr.write(`1c-odata-mcp: ${message}\n`);
  process.exit(1);
});
