import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { dealForDocument } from "../src/tools/deals.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Сделки (CRM) на схеме живой КА 2.6. Поведение 1С — как проверено 24.12.2026: первый этап она сама не ставит, чужой этап
 * принимает, при закрытии сделки закрывает её текущий этап. Метрика приёмки: этап двигается только вперёд, пройденные
 * даты не меняются, пропущенные этапы строк не получают, повтор не создаёт второй сделки и не переводит дальше.
 */
const g = (p: string, n: number) => `${p.repeat(8)}-0000-4000-8000-${String(n).padStart(12, "0")}`;
const EMPTY = "00000000-0000-0000-0000-000000000000";
const NO_DATE = "0001-01-01T00:00:00";
const [PARTNER, OTHER, CP, USER] = [g("e", 1), g("e", 2), g("e", 3), g("d", 1)];
const [KIND, PROCESS, REASON] = [g("1", 1), g("1", 2), g("1", 3)];
const [S1, S2, S3, S4] = [1, 2, 3, 4].map((i) => g("5", i)) as [string, string, string, string];
const [DEAL, OLD, WON] = [g("a", 1), g("a", 2), g("a", 3)];
const HISTORY = "InformationRegister_СтатистикаСделокСКлиентами";
const DEALS = "Catalog_СделкиСКлиентами";

type Row = Record<string, unknown>;
const deal = (ref: string, name: string, extra: Row = {}): Row => ({
  Ref_Key: ref,
  Code: ref.slice(-3),
  Description: name,
  DeletionMark: false,
  ВидСделки_Key: KIND,
  ДатаНачала: "2026-12-01T10:00:00",
  ДатаОкончания: NO_DATE,
  Закрыта: false,
  Комментарий: "",
  Ответственный_Key: USER,
  Партнер_Key: PARTNER,
  ПотенциальнаяСуммаПродажи: 1000,
  ПричинаПроигрышаСделки_Key: EMPTY,
  Статус: "ВРаботе",
  ...extra,
});
const stage = (
  d: string,
  s: string,
  from: string,
  to: string | undefined,
  result = to ? "Выиграна" : "ВРаботе",
): Row => ({
  Сделка_Key: d,
  ЭтапПроцесса_Key: s,
  ДатаНачала: `${from}T00:00:00`,
  ДатаОкончания: to ? `${to}T00:00:00` : NO_DATE,
  Результат: result,
});

const dirs: string[] = [];
beforeEach(() => {
  vi.useFakeTimers({ toFake: ["Date"], now: new Date(2026, 11, 24, 12) });
});
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

function setup(schema: FakeSchema = "ka26", hidden: string[] = []) {
  const db: Record<string, Row[]> = {
    [DEALS]: [
      deal(DEAL, "Ангар"),
      deal(OLD, "Навес", { ПотенциальнаяСуммаПродажи: 500, Партнер_Key: OTHER }),
      deal(WON, "Ворота", { Статус: "Выиграна", Закрыта: true }),
    ],
    [HISTORY]: [
      stage(DEAL, S1, "2026-12-01", "2026-12-20"),
      stage(DEAL, S2, "2026-12-20", undefined),
      stage(OLD, S1, "2026-12-01", undefined),
      stage(WON, S1, "2026-12-01", "2026-12-02"),
      stage(WON, S4, "2026-12-02", "2026-12-03"),
    ],
    Catalog_ВидыСделокСКлиентами: [
      {
        Ref_Key: KIND,
        Description: "Проект",
        DeletionMark: false,
        ТипСделки: "СделкиСРучнымПереходомПоЭтапам",
        // Порядок задаёт номер строки, а не место в ответе.
        ЭтапыСделкиПоПродаже: [S2, S1, S3, S4].map((s) => ({
          LineNumber: String([S1, S2, S3, S4].indexOf(s) + 1),
          ЭтапПроцессаПродажи_Key: s,
        })),
      },
      {
        Ref_Key: PROCESS,
        Description: "Типовая",
        DeletionMark: false,
        ТипСделки: "ТиповаяПродажа",
        ЭтапыСделкиПоПродаже: [],
      },
    ],
    Catalog_СостоянияПроцессов: ["Договор", "Чертежи", "Сварка", "Монтаж"].map((n, i) => ({
      Ref_Key: [S1, S2, S3, S4][i],
      Description: n,
    })),
    Catalog_ПричиныПроигрышаСделок: [{ Ref_Key: REASON, Description: "Дорого", DeletionMark: false }],
    Catalog_Партнеры: [
      { Ref_Key: PARTNER, Description: "Ромашка", DeletionMark: false },
      { Ref_Key: OTHER, Description: "Лютик", DeletionMark: false },
    ],
    Catalog_Контрагенты: [{ Ref_Key: CP, Description: "ООО Ромашка", Партнер_Key: PARTNER }],
    Catalog_Пользователи: [{ Ref_Key: USER, Description: "Менеджер" }],
    Document_ЗаказКлиента: [
      {
        Ref_Key: g("9", 1),
        Number: "1",
        Date: "2026-12-02T00:00:00",
        Posted: true,
        СуммаДокумента: 700,
        Статус: "КОтгрузке",
        Сделка_Key: DEAL,
        Партнер_Key: PARTNER,
        DeletionMark: false,
      },
      {
        Ref_Key: g("9", 2),
        Number: "2",
        Date: "2026-12-05T00:00:00",
        Posted: false,
        СуммаДокумента: 50,
        Статус: "НеСогласован",
        Сделка_Key: EMPTY,
        Партнер_Key: PARTNER,
        DeletionMark: false,
      },
    ],
  };
  // Отбор, как его выполнила бы 1С: группы по «or» в скобках, остальное — «and».
  const pick = (rows: Row[], filter: string) =>
    rows.filter((r) =>
      filter.split(" and ").every((part) =>
        part.split(" or ").some((c) => {
          const m = /([\wА-Яа-яЁё]+) eq (?:guid)?('?)([^')]*)\2/.exec(c);
          return !m || String(r[m[1]!]).toLowerCase() === m[3]!.toLowerCase();
        }),
      ),
    );
  const dir = mkdtempSync(join(tmpdir(), "1c-deals-"));
  dirs.push(dir);
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_REQUIRE_PREVIEW: "false",
      ODATA_WRITE_JOURNAL_DIR: dir,
      ODATA_RETRIES: "0",
    },
    {
      schema,
      hidden,
      data: (q) => (db[q.base] ? pick(db[q.base]!, q.params.get("$filter") ?? "") : undefined),
    },
  );
  const writes: Array<{ method: string; set: string; body: Row }> = [];
  /** Сбой записи: какую по счёту отклонить (с нуля). */
  const failing = new Set<number>();
  const inner = globalThis.fetch;
  const json = (status: number, body: unknown) =>
    new Response(JSON.stringify(body), { status, headers: { "Content-Type": "application/json" } });
  vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
    const method = init?.method ?? "GET";
    const res = await inner(input, init);
    if (method === "GET" || !res.ok) return res;
    const path = decodeURIComponent(String(input)).replace(/^.*?standard\.odata\//, "");
    const set = /^[^(?]+/.exec(path)![0];
    const body = JSON.parse(String(init?.body)) as Row;
    const n = writes.push({ method, set, body }) - 1;
    if (failing.has(n)) return json(500, { "odata.error": { message: { value: "сбой" } } });
    if (method === "POST") {
      db[set]!.push(
        set === DEALS ? { DeletionMark: false, ДатаОкончания: NO_DATE, Code: "9", ...body } : body,
      );
      return json(201, body);
    }
    const guids = [...path.matchAll(/guid'([^']+)'/g)].map((m) => m[1]!);
    const row = db[set]!.find((r) =>
      set === HISTORY
        ? r["ЭтапПроцесса_Key"] === guids[0] && r["Сделка_Key"] === guids[1]
        : r["Ref_Key"] === guids[0],
    )!;
    Object.assign(row, body);
    if (set === DEALS && body["Закрыта"] === true)
      for (const s of db[HISTORY]!)
        if (s["Сделка_Key"] === row["Ref_Key"] && s["Результат"] === "ВРаботе")
          Object.assign(s, { Результат: body["Статус"], ДатаОкончания: body["ДатаОкончания"] });
    return json(200, row);
  });
  const call = async (name: string, args: Row) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name, arguments: args })) as {
      isError?: boolean;
      structuredContent?: Row;
      content: { text: string }[];
    };
    return {
      isError: !!r.isError,
      sc: r.structuredContent ?? {},
      text: r.content.map((c) => c.text).join(""),
    };
  };
  const rows = (d: string) =>
    db[HISTORY]!.filter((r) => r["Сделка_Key"] === d).map((r) =>
      [
        r["ЭтапПроцесса_Key"],
        String(r["ДатаНачала"]).slice(0, 10),
        String(r["ДатаОкончания"]).slice(0, 10),
        r["Результат"],
      ].join(" "),
    );
  return { call, db, writes, failing, rows, fake };
}
const GET = "read.crm.get_deals";
const MOVE = "write.crm.move_deal";
const CREATE = "write.crm.create_deal";
const items = (sc: Row) => sc["items"] as Row[];

describe("get_deals", () => {
  it("воронка: открытые по этапам, застрявшие первыми, запросы по схеме", async () => {
    const { call, fake } = setup();
    const { sc, text } = await call(GET, {});
    expect(sc["byStage"], text).toEqual([
      { stage: "Договор", count: 1, amount: 500 },
      { stage: "Чертежи", count: 1, amount: 1000 },
    ]);
    expect(
      items(sc).map((d) => [d["name"], d["customer"], d["stage"], d["daysOnStage"], d["manager"]]),
    ).toEqual([
      ["Навес", "Лютик", "Договор", 23, "Менеджер"],
      ["Ангар", "Ромашка", "Чертежи", 4, "Менеджер"],
    ]);
    expect(fake.violations).toEqual([]);
  });

  it("отборы: этап, дни на этапе, статус", async () => {
    const { call } = setup();
    const names = async (a: Row) => items((await call(GET, a)).sc).map((d) => d["name"]);
    expect(await names({ stage: "чертежи" })).toEqual(["Ангар"]);
    expect(await names({ stage: S1 })).toEqual(["Навес"]);
    expect(await names({ minDaysOnStage: 10 })).toEqual(["Навес"]);
    expect(await names({ status: "won" })).toEqual(["Ворота"]);
    expect(await names({ status: "lost" })).toEqual([]);
    expect(await names({ status: "all" })).toHaveLength(3);
  });

  it("клиент по контрагенту: его сделки и все заказы, в сумме — проведённые", async () => {
    const { sc } = await setup().call(GET, { customerRef: CP, status: "all" });
    expect(sc["customer"]).toBe("Ромашка");
    expect(items(sc).map((d) => d["name"])).toEqual(expect.arrayContaining(["Ангар", "Ворота"]));
    expect(sc["count"]).toBe(2);
    expect((sc["orders"] as Row[]).map((o) => [o["number"], o["dealRef"]])).toEqual([
      ["1", DEAL],
      ["2", undefined],
    ]);
    expect(sc["ordersAmount"]).toBe(700);
  });

  it("заказы в разных валютах не складываются: итог в рублях, валюта — у каждого заказа", async () => {
    const t = setup();
    const [RUB, USD] = [g("7", 1), g("7", 2)];
    t.db["Catalog_Валюты"] = [
      { Ref_Key: RUB, Description: "RUB", Code: "643" },
      { Ref_Key: USD, Description: "USD", Code: "840" },
    ];
    const orders = t.db["Document_ЗаказКлиента"]!;
    orders[0]!["Валюта_Key"] = RUB;
    orders.push({ ...orders[0]!, Ref_Key: g("9", 3), Number: "3", СуммаДокумента: 30, Валюта_Key: USD });
    const { sc } = await t.call(GET, { customerRef: CP, status: "all" });
    expect(sc).toMatchObject({
      ordersAmount: 700,
      otherCurrencies: [{ currency: "USD", documents: 1, amount: 30 }],
    });
    expect((sc["orders"] as Row[]).map((o) => [o["number"], o["currency"]])).toEqual(
      expect.arrayContaining([
        ["1", "RUB"],
        ["3", "USD"],
      ]),
    );
    expect(sc["note"]).toContain("Итоги — в валюте RUB");
  });

  it("одна сделка: история по порядку этапов, что впереди, свои заказы", async () => {
    const { sc } = await setup().call(GET, { dealRef: DEAL });
    expect(sc["history"]).toEqual([
      { stage: "Договор", stageRef: S1, from: "2026-12-01", to: "2026-12-20", days: 19, result: "won" },
      { stage: "Чертежи", stageRef: S2, from: "2026-12-20", days: 4, result: "open" },
    ]);
    expect((sc["nextStages"] as Row[]).map((s) => s["name"])).toEqual(["Сварка", "Монтаж"]);
    expect(sc["orders"]).toHaveLength(1);
  });

  it.each(["bp30", "rtl30"] as const)("%s: сделок нет — отказ с причиной", async (schema) => {
    const r = await setup(schema).call(GET, {});
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Сделки с клиентами");
  });
});

describe("сделка в заказе (dealRef)", () => {
  it("своя открытая — ссылка; чужого клиента и закрытая — отказ", async () => {
    const { fake } = setup();
    expect(await dealForDocument(fake.conn, DEAL, PARTNER)).toBe(DEAL);
    await expect(dealForDocument(fake.conn, OLD, PARTNER)).rejects.toThrow(/другого клиента/);
    await expect(dealForDocument(fake.conn, WON, PARTNER)).rejects.toThrow(/закрыта/);
  });
});

describe("move_deal", () => {
  it("вперёд: новый этап открыт, прежний закрыт с днями, остальное не тронуто", async () => {
    const s = setup();
    const p = await s.call(MOVE, { dealRef: DEAL, stage: "Сварка" });
    expect(p.text).toContain("«Чертежи» → «Сварка»");
    expect(s.writes).toEqual([]);
    const r = await s.call(MOVE, { dealRef: DEAL, stage: "Сварка", confirm: true });
    expect(r.sc["verified"], r.text).toBe(true);
    expect(s.rows(DEAL)).toEqual([
      `${S1} 2026-12-01 2026-12-20 Выиграна`,
      `${S2} 2026-12-20 2026-12-24 Выиграна`,
      `${S3} 2026-12-24 0001-01-01 ВРаботе`,
    ]);
    expect(s.writes[1]!.body["Продолжительность"]).toBe("4");
    expect(s.fake.violations).toEqual([]);
  });

  it("перескок: пропущенный назван, строки в истории у него нет", async () => {
    const s = setup();
    expect((await s.call(MOVE, { dealRef: DEAL, stage: "Монтаж" })).text).toContain(
      "Пропущены этапы: «Сварка»",
    );
    await s.call(MOVE, { dealRef: DEAL, stage: "Монтаж", date: "2026-12-22", confirm: true });
    expect(s.rows(DEAL).slice(1)).toEqual([
      `${S2} 2026-12-20 2026-12-22 Выиграна`,
      `${S4} 2026-12-22 0001-01-01 ВРаботе`,
    ]);
  });

  it("повтор подтверждения ничего не меняет", async () => {
    const s = setup();
    const args = { dealRef: DEAL, stage: "Сварка", confirm: true };
    await s.call(MOVE, args);
    const again = await s.call(MOVE, args);
    expect(again.text).toContain("уже на этом этапе");
    expect(s.writes).toHaveLength(2);
  });

  it("обрыв между двумя записями: повтор закрывает прежний этап", async () => {
    const s = setup();
    s.failing.add(1);
    const args = { dealRef: DEAL, stage: "Сварка", confirm: true };
    expect((await s.call(MOVE, args)).isError).toBe(true);
    expect((await s.call(MOVE, args)).sc["verified"]).toBe(true);
    expect(s.rows(DEAL)).toEqual([
      `${S1} 2026-12-01 2026-12-20 Выиграна`,
      `${S2} 2026-12-20 2026-12-24 Выиграна`,
      `${S3} 2026-12-24 0001-01-01 ВРаботе`,
    ]);
  });

  it.each([
    ["назад", { dealRef: DEAL, stage: "Договор" }, "Назад коннектор не переводит"],
    ["чужой этап", { dealRef: DEAL, stage: "Отпуск" }, "Есть: «Договор»"],
    [
      "дата раньше начала этапа",
      { dealRef: DEAL, stage: "Сварка", date: "2026-12-19" },
      "раньше начала этапа",
    ],
    ["дата в будущем", { dealRef: DEAL, stage: "Сварка", date: "2026-12-25" }, "ещё не наступила"],
    ["закрытая сделка", { dealRef: WON, stage: "Сварка" }, "закрыта"],
    ["этап и закрытие вместе", { dealRef: DEAL, stage: "Сварка", close: "won" }, "одно из двух"],
    ["проигрыш без причины", { dealRef: DEAL, close: "lost" }, "«Дорого»"],
    ["другой итог закрытой", { dealRef: WON, close: "lost", lossReason: "Дорого" }, "с другим итогом"],
    [
      "закрытие раньше начала этапа",
      { dealRef: DEAL, close: "won", date: "2026-12-10" },
      "раньше начала текущего",
    ],
    ["нет такой сделки", { dealRef: g("a", 9), stage: "Сварка" }, "не найдена"],
  ])("отказ без записи: %s", async (_, args, text) => {
    const s = setup();
    const r = await s.call(MOVE, { ...args, confirm: true });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(s.writes).toEqual([]);
  });

  it("этапы ведёт 1С — отказ", async () => {
    const s = setup();
    s.db[DEALS]![0]!["ВидСделки_Key"] = PROCESS;
    expect((await s.call(MOVE, { dealRef: DEAL, stage: "Сварка", confirm: true })).text).toContain(
      "ведёт сама 1С",
    );
    expect(s.writes).toEqual([]);
  });

  it("закрытие проигрышем: статус, причина, дата; этап закрывает 1С", async () => {
    const s = setup();
    const r = await s.call(MOVE, { dealRef: DEAL, close: "lost", lossReason: "дорого", confirm: true });
    expect(r.sc["verified"], r.text).toBe(true);
    expect(s.writes).toEqual([
      {
        method: "PATCH",
        set: DEALS,
        body: {
          Статус: "Проиграна",
          Закрыта: true,
          ДатаОкончания: "2026-12-24T00:00:00",
          ПричинаПроигрышаСделки_Key: REASON,
        },
      },
    ]);
    expect(items((await s.call(GET, { dealRef: DEAL })).sc)[0]!["lossReason"]).toBe("Дорого");
  });
});

describe("update_deal", () => {
  const UPDATE = "write.crm.update_deal";
  it("меняет только названные поля открытой сделки и перечитывает их", async () => {
    const s = setup();
    const r = await s.call(UPDATE, { dealRef: DEAL, amount: 5, probability: 70, confirm: true });
    expect(r.sc["verified"], r.text).toBe(true);
    expect(s.writes).toEqual([
      {
        method: "PATCH",
        set: DEALS,
        body: { ПотенциальнаяСуммаПродажи: 5, ВероятностьУспешногоЗавершения: 70 },
      },
    ]);
  });
  it.each([
    [{ dealRef: WON, amount: 5 }, "закрыта"],
    [{ dealRef: DEAL }, "что изменить"],
    [{ dealRef: DEAL, managerRef: g("d", 9) }, "не найден"],
  ])("отказ: %j", async (args, text) => {
    const s = setup();
    expect((await s.call(UPDATE, { ...args, confirm: true })).text).toContain(text);
    expect(s.writes).toEqual([]);
  });
});

describe("create_deal", () => {
  const args = { name: "Цех", customerRef: CP, kind: "Проект", amount: 300, managerRef: USER };
  it("предпросмотр не пишет; создание ставит первый этап; повтор не создаёт вторую", async () => {
    const s = setup();
    const p = await s.call(CREATE, args);
    expect(p.text).toContain("Первый этап: «Договор»");
    expect(s.writes).toEqual([]);
    const confirm = { ...args, confirm: true, operationId: p.sc["operationId"] };
    const r = await s.call(CREATE, confirm);
    expect(r.sc["stage"], r.text).toBe("Договор");
    expect(s.writes.map((w) => w.set)).toEqual([DEALS, HISTORY]);
    expect(s.writes[0]!.body).toMatchObject({
      Партнер_Key: PARTNER,
      ВидСделки_Key: KIND,
      Ответственный_Key: USER,
    });
    expect(s.rows(String(r.sc["ref"]))).toEqual([`${S1} 2026-12-24 0001-01-01 ВРаботе`]);
    expect((await s.call(CREATE, confirm)).sc["ref"]).toBe(r.sc["ref"]);
    expect(s.writes).toHaveLength(2);
  });

  it("этап не записался: сделка есть, сказано; повтор подтверждения его ставит", async () => {
    const s = setup();
    s.failing.add(1);
    const p = await s.call(CREATE, args);
    const confirm = { ...args, confirm: true, operationId: p.sc["operationId"] };
    const r = await s.call(CREATE, confirm);
    expect(r.isError).toBe(false);
    expect(r.text).toContain("первый этап не подтверждён");
    await s.call(CREATE, confirm);
    expect(s.rows(String(r.sc["ref"]))).toHaveLength(1);
    expect(s.db[DEALS]).toHaveLength(4);
  });

  it("тёзка у того же клиента — предупреждение; вид не указан или ведётся процессом — отказ", async () => {
    const s = setup();
    expect((await s.call(CREATE, { ...args, name: "Ангар" })).text).toContain("уже есть открытая сделка");
    expect((await s.call(CREATE, { ...args, kind: undefined })).text).toContain("«Проект», «Типовая»");
    expect((await s.call(CREATE, { ...args, kind: "Типовая" })).text).toContain("ведёт сама 1С");
    expect((await s.call(CREATE, { ...args, customerRef: g("e", 9) })).text).toContain("не найден");
    expect(s.writes).toEqual([]);
  });
});
