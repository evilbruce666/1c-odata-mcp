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

/** Первая часть тела приходит сразу, остальное — никогда. */
function stalled1C(part: string, headers: Record<string, string>) {
  vi.stubGlobal(
    "fetch",
    vi.fn((_url: string, init: RequestInit) => {
      const body = new ReadableStream({
        start(c) {
          c.enqueue(new TextEncoder().encode(part));
          init.signal!.addEventListener("abort", () => c.error(aborted()));
        },
      });
      return Promise.resolve(new Response(body, { status: 200, headers }));
    }),
  );
}

/** Ошибка после трёх минут ожидания тела. */
async function failAfterLimit(path = "$metadata"): Promise<{ kind: string; message: string }> {
  vi.useFakeTimers();
  const failed = client()
    .getText(path)
    .then(
      () => Promise.reject(new Error("ответ получен")),
      (e: { kind: string; message: string }) => e,
    );
  await vi.advanceTimersByTimeAsync(180_000);
  return failed;
}

const client = () =>
  new ODataClient(
    { name: "t", baseUrl: "http://localhost/odata/", username: "u", password: "p" } as never,
    { readOnly: true, writeJournalDir: "/nonexistent", retries: 0, timeoutMs: 40 } as never,
  );

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

describe("$metadata большой базы", () => {
  it("тело идёт дольше ODATA_TIMEOUT_MS — схема всё равно читается (КА 2.6: 17,8 МБ, 39 с)", async () => {
    slow1C(1, 150);
    await expect(client().getText("$metadata")).resolves.toBe("<edmx/>");
  });

  it("база молчит — таймаут прежний", async () => {
    slow1C(150, 1);
    await expect(client().getText("$metadata")).rejects.toMatchObject({ kind: "timeout" });
  });

  it("база молчит — причина не списывается на медленную связь", async () => {
    slow1C(150, 1);
    await expect(client().getText("$metadata")).rejects.toThrow(/^Превышен таймаут запроса$/);
  });

  it("описание не успело скачаться — названы объём, время и нужное значение настройки", async () => {
    stalled1C("x".repeat(6_000_000), { "Content-Length": "24000000" });
    const e = await failAfterLimit();
    expect(e.kind).toBe("timeout");
    expect(e.message).toContain("за 180 с получено 6,0 МБ из 24,0 МБ");
    expect(e.message).toContain("связь с сервером медленная");
    // 180 с × 4 × 1,5 = 18 минут.
    expect(e.message).toContain("ODATA_TIMEOUT_MS (при такой скорости — 1080000)");
  });

  it("сжатый ответ: размер архива не выдаётся за размер описания, совета с числом нет", async () => {
    stalled1C("x".repeat(6_000_000), { "Content-Length": "1000000", "Content-Encoding": "gzip" });
    const e = await failAfterLimit();
    expect(e.message).toContain("получено 6,0 МБ. 1С отвечает");
    expect(e.message).not.toContain("при такой скорости");
  });

  it("другой текстовый запрос — прежний таймаут, без слов об описании базы", async () => {
    stalled1C("1", {});
    expect((await failAfterLimit("InformationRegister_Х/$count")).message).toBe("Превышен таймаут запроса");
  });

  it("буква, разрезанная между частями ответа, не портится", async () => {
    const bytes = new TextEncoder().encode("<edmx>Склад</edmx>");
    const body = new ReadableStream({
      start(c) {
        for (const b of bytes) c.enqueue(new Uint8Array([b]));
        c.close();
      },
    });
    vi.stubGlobal("fetch", vi.fn().mockResolvedValue(new Response(body, { status: 200 })));
    await expect(client().getText("$metadata")).resolves.toBe("<edmx>Склад</edmx>");
  });
});
