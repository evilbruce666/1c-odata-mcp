import { afterEach, describe, expect, it, vi } from "vitest";
import { ODataClient } from "../src/odata/client.js";

/** 1С отвечает через delayMs; прерывание по таймауту — AbortError, как у настоящего fetch. */
function slow1C(delayMs: number) {
  vi.stubGlobal(
    "fetch",
    vi.fn(
      (_url: string, init: RequestInit) =>
        new Promise<Response>((resolve, reject) => {
          const t = setTimeout(
            () =>
              resolve(new Response("{}", { status: 200, headers: { "Content-Type": "application/json" } })),
            delayMs,
          );
          init.signal?.addEventListener("abort", () => {
            clearTimeout(t);
            reject(Object.assign(new Error("aborted"), { name: "AbortError" }));
          });
        }),
    ),
  );
}

function client(writeTimeoutMs?: number) {
  return new ODataClient(
    { name: "t", baseUrl: "http://localhost/odata/", username: "u", password: "p", writable: true } as never,
    { readOnly: false, writeJournalDir: "/nonexistent", retries: 0, timeoutMs: 40, writeTimeoutMs } as never,
  );
}

afterEach(() => vi.unstubAllGlobals());

describe("ODATA_WRITE_TIMEOUT_MS — свой таймаут у записи", () => {
  it("долгая запись укладывается в таймаут записи, хотя дольше таймаута чтения", async () => {
    slow1C(120);
    await expect(
      client(1000).patch("Document_X(guid'11111111-1111-1111-1111-111111111111')", { a: 1 }),
    ).resolves.toBeDefined();
  });

  it("чтение по-прежнему ограничено общим таймаутом", async () => {
    slow1C(120);
    await expect(
      client(1000).getEntity("Document_X(guid'11111111-1111-1111-1111-111111111111')"),
    ).rejects.toMatchObject({ kind: "timeout" });
  });

  it("без настройки запись живёт по общему таймауту, как раньше", async () => {
    slow1C(120);
    await expect(
      client().patch("Document_X(guid'11111111-1111-1111-1111-111111111111')", { a: 1 }),
    ).rejects.toMatchObject({ kind: "timeout" });
  });
});
