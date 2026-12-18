import { defineConfig } from "vitest/config";

export default defineConfig({
  test: {
    // Тесты негативных сценариев пишут ошибки через логгер — не в рабочий лог пользователя.
    env: { LOG_LEVEL: "silent" },
    // `npm run coverage`: покрытие кода сервера; ниже 80 % операторов — ошибка (CONTRIBUTING, «Тесты»).
    coverage: {
      provider: "v8",
      include: ["src/**"],
      reporter: ["text-summary"],
      thresholds: { statements: 80 },
    },
  },
});
