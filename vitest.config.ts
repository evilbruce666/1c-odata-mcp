import { defineConfig } from "vitest/config";

export default defineConfig({
  test: {
    // Тесты негативных сценариев пишут ошибки через логгер — не в рабочий лог пользователя.
    env: { LOG_LEVEL: "silent" },
    // По умолчанию 5 с: на занятом компьютере длинные сценарии записи не успевали, и прерванный тест портил соседний.
    testTimeout: 20_000,
    // `npm run coverage`: покрытие кода сервера; ниже 80 % операторов — ошибка (CONTRIBUTING, «Тесты»).
    coverage: {
      provider: "v8",
      include: ["src/**"],
      reporter: ["text-summary"],
      thresholds: { statements: 80 },
    },
  },
});
