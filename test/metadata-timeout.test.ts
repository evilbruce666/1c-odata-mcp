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

/** Тело частями: parts через everyMs, затем конец (или тишина, если finish не задан). */
function dripping1C(
  part: string,
  {
    count,
    everyMs,
    finish,
    headers,
  }: { count: number; everyMs: number; finish?: boolean; headers: Record<string, string> },
) {
  vi.stubGlobal(
    "fetch",
    vi.fn((_url: string, init: RequestInit) => {
      const body = new ReadableStream({
        start(c) {
          let sent = 0;
          const send = () => {
            c.enqueue(new TextEncoder().encode(part));
            if (++sent < count) return;
            clearInterval(timer);
            if (finish) c.close();
          };
          const timer = setInterval(send, everyMs);
          init.signal!.addEventListener("abort", () => {
            clearInterval(timer);
            c.error(aborted());
          });
        },
      });
      return Promise.resolve(new Response(body, { status: 200, headers }));
    }),
  );
}

/** Ответ или ошибка к моменту afterMs; «ждёт», если ни того ни другого. */
async function outcome(
  afterMs: number,
  path = "$metadata",
): Promise<{ text?: string; kind?: string; message?: string }> {
  vi.useFakeTimers();
  let result: { text?: string; kind?: string; message?: string } = { message: "ждёт" };
  client()
    .getText(path)
    .then(
      (text) => (result = { text }),
      (e: { kind: string; message: string }) => (result = { kind: e.kind, message: e.message }),
    );
  await vi.advanceTimersByTimeAsync(afterMs);
  return result;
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

  it("данные идут медленно, но идут — описание дочитывается и за семь минут", async () => {
    dripping1C("ab", { count: 14, everyMs: 30_000, finish: true, headers: {} });
    expect((await outcome(420_000)).text).toBe("ab".repeat(14));
  });

  it("передача остановилась — обрыв через минуту тишины, объём и причина названы", async () => {
    const silent = { count: 1, everyMs: 10_000, headers: { "Content-Length": "24000000" } };
    dripping1C("x".repeat(6_000_000), silent);
    expect((await outcome(69_000)).message).toBe("ждёт");
    vi.useRealTimers();
    dripping1C("x".repeat(6_000_000), silent);
    const e = await outcome(70_000);
    expect(e.kind).toBe("timeout");
    expect(e.message).toContain("получено 6,0 МБ из 24,0 МБ, и 60 с данные не приходят");
    expect(e.message).toContain("связь с сервером прервалась");
  });

  it("загрузка дольше 15 минут — обрыв, названы время и медленная связь, без совета менять таймаут", async () => {
    dripping1C("x".repeat(100_000), {
      count: 1_000,
      everyMs: 20_000,
      headers: { "Content-Length": "24000000" },
    });
    const e = await outcome(900_000);
    expect(e.kind).toBe("timeout");
    expect(e.message).toMatch(
      /за 900 с получено 4,[45] МБ из 24,0 МБ\. 1С отвечает, но связь с сервером медленная/,
    );
    // ODATA_TIMEOUT_MS действует на все запросы: зависшая 1С держала бы каждый столько же.
    expect(e.message).not.toContain("ODATA_TIMEOUT_MS");
  });

  it("сжатый ответ: размер архива не выдаётся за размер описания", async () => {
    dripping1C("x".repeat(6_000_000), {
      count: 1,
      everyMs: 1_000,
      headers: { "Content-Length": "1000000", "Content-Encoding": "gzip" },
    });
    expect((await outcome(61_000)).message).toContain("получено 6,0 МБ, и 60 с");
  });

  it("другой текстовый запрос — прежний таймаут, без слов об описании базы", async () => {
    dripping1C("1", { count: 1, everyMs: 1_000, headers: {} });
    expect((await outcome(61_000, "InformationRegister_Х/$count")).message).toBe("Превышен таймаут запроса");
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
