import { afterEach, describe, expect, it, vi } from "vitest";
import { ODataClient } from "../src/odata/client.js";

const aborted = () => Object.assign(new Error("aborted"), { name: "AbortError" });

/** 1С начинает отвечать через headersMs, тело отдаёт ещё через bodyMs; прерывание рвёт и ожидание, и тело. */
function slow1C(headersMs: number, bodyMs: number) {
  vi.stubGlobal(
    "fetch",
    vi.fn(
      (_url: string, init: RequestInit) =>
        new Promise<Response>((resolve, reject) => {
          const signal = init.signal!;
          const t = setTimeout(() => {
            const body = new ReadableStream({
              start(c) {
                const b = setTimeout(() => {
                  c.enqueue(new TextEncoder().encode("<edmx/>"));
                  c.close();
                }, bodyMs);
                signal.addEventListener("abort", () => {
                  clearTimeout(b);
                  c.error(aborted());
                });
              },
            });
            resolve(new Response(body, { status: 200, headers: { "Content-Type": "application/xml" } }));
          }, headersMs);
          signal.addEventListener("abort", () => {
            clearTimeout(t);
            reject(aborted());
          });
        }),
    ),
  );
}

const client = () =>
  new ODataClient(
    { name: "t", baseUrl: "http://localhost/odata/", username: "u", password: "p" } as never,
    { readOnly: true, writeJournalDir: "/nonexistent", retries: 0, timeoutMs: 40 } as never,
  );

afterEach(() => vi.unstubAllGlobals());

describe("$metadata большой базы", () => {
  it("тело идёт дольше ODATA_TIMEOUT_MS — схема всё равно читается (КА 2.6: 17,8 МБ, 39 с)", async () => {
    slow1C(1, 150);
    await expect(client().getText("$metadata")).resolves.toBe("<edmx/>");
  });

  it("база молчит — таймаут прежний", async () => {
    slow1C(150, 1);
    await expect(client().getText("$metadata")).rejects.toMatchObject({ kind: "timeout" });
  });
});
