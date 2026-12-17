import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C } from "./helpers/fake-1c.js";

/**
 * Правка, копия и поля документов Розницы (живая rtl, 17.12.2026: копия приходной накладной с правкой количества,
 * добавление, удаление и замена строк, комментарий, отказ по проведённому, проведение со сверкой): строки «Запасы»
 * собираются той же функцией, что при создании; сумму документа 1С пересчитывает сама.
 */

const DOC = "aaaaaaaa-0000-4000-8000-000000000d01";
const ITEM = "aaaaaaaa-0000-4000-8000-0000000000f1";
const UNIT = "aaaaaaaa-0000-4000-8000-0000000000f2";
const R20 = "aaaaaaaa-0000-4000-8000-0000000000a1";
const W = "aaaaaaaa-0000-4000-8000-0000000000e1";
const DEP = "aaaaaaaa-0000-4000-8000-0000000000e2";
const ORDER = "aaaaaaaa-0000-4000-8000-000000000d02";
const PAY = "aaaaaaaa-0000-4000-8000-000000000d03";
const SALE = "aaaaaaaa-0000-4000-8000-000000000d04";
const RETAIL = "aaaaaaaa-0000-4000-8000-000000000d05";

const dirs: string[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

function setup(o: { posted?: boolean; rows?: Array<Record<string, unknown>> } = {}) {
  const doc: Record<string, unknown> = {
    Ref_Key: DOC,
    Number: "АСФР-1",
    Posted: o.posted ?? false,
    ВидОперации: "ПоступлениеОтПоставщика",
    СуммаВключаетНДС: true,
    СтруктурнаяЕдиница_Key: W,
    ДокументОснование: ORDER,
    ДокументОснование_Type: "StandardODATA.Document_ЗаказПоставщику",
    Комментарий: "образец",
    Запасы: o.rows ?? [
      {
        LineNumber: "1",
        Номенклатура_Key: ITEM,
        Количество: 2,
        Цена: 100,
        Сумма: 200,
        СтавкаНДС_Key: R20,
        СуммаНДС: 33.33,
        Всего: 200,
        Заказ: ORDER,
        Заказ_Type: "StandardODATA.Document_ЗаказПоставщику",
      },
      { LineNumber: "2", Номенклатура_Key: ITEM, Количество: 1, Цена: 50, Сумма: 50, СтавкаНДС_Key: R20 },
    ],
  };
  const dir = mkdtempSync(join(tmpdir(), "1c-odata-unf-edit-"));
  dirs.push(dir);
  const fake = fake1C(
    { READ_ONLY: "false", ODATA_WRITABLE: "true", ODATA_WRITE_JOURNAL_DIR: dir },
    {
      schema: "rtl30",
      data: (q) => {
        const f = q.params.get("$filter") ?? "";
        if (q.base === "Document_ПриходнаяНакладная") return [doc];
        if (q.base === "Document_ПоступлениеВКассу")
          return [
            {
              Ref_Key: RETAIL,
              Posted: true,
              ВидОперации: "РозничнаяВыручка",
              СуммаДокумента: 10,
              РасшифровкаПлатежа: [],
            },
            {
              Ref_Key: PAY,
              Posted: false,
              ВидОперации: "ОтПокупателя",
              СуммаДокумента: 300,
              РасшифровкаПлатежа: [{ LineNumber: "1", СуммаПлатежа: 300, Документ: SALE }],
            },
          ];
        if (q.base === "Catalog_СтавкиНДС")
          return [{ Ref_Key: R20, Description: "20%", ВидСтавкиНДС: "Общая", Ставка: 20 }];
        if (q.base === "Catalog_СтруктурныеЕдиницы")
          return f.includes(DEP)
            ? [{ Ref_Key: DEP, Description: "Отдел", ТипСтруктурнойЕдиницы: "Подразделение" }]
            : [{ Ref_Key: W, Description: "Склад", ТипСтруктурнойЕдиницы: "Склад" }];
        if (q.base === "Catalog_Номенклатура")
          return [
            {
              Ref_Key: ITEM,
              Description: "Товар",
              IsFolder: false,
              DeletionMark: false,
              ЕдиницаИзмерения_Key: UNIT,
              ТипНоменклатуры: "Запас",
            },
          ];
        return undefined;
      },
    },
  );
  // Как в 1С: строки, записанные PATCH, видны при следующем чтении документа.
  const patches: Array<Record<string, unknown>> = [];
  const posts: Array<{ set: string; body: Record<string, unknown> }> = [];
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = decodeURIComponent(
      typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
    );
    const method = (init?.method ?? "GET").toUpperCase();
    if (method === "PATCH") {
      const body = JSON.parse(String(init?.body)) as Record<string, unknown>;
      patches.push(body);
      Object.assign(doc, body);
    }
    if (method === "POST" && !/\/Post|\/Unpost/.test(url))
      posts.push({
        set: /odata\/standard\.odata\/([^?(]+)/.exec(url)?.[1] ?? "",
        body: JSON.parse(String(init?.body)) as Record<string, unknown>,
      });
    return inner(input, init);
  });
  const call = async (name: string, args: Record<string, unknown>) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name, arguments: args })) as {
      isError?: boolean;
      structuredContent?: Record<string, unknown>;
      content: { text: string }[];
    };
    return { ...r, sc: r.structuredContent ?? {}, text: r.content.map((c) => c.text).join("") };
  };
  /** Предпросмотр, затем подтверждение с его operationId. */
  const run = async (name: string, args: Record<string, unknown>) => {
    const preview = await call(name, args);
    if (preview.isError) return preview;
    return call(name, { ...args, confirm: true, operationId: preview.sc["operationId"] });
  };
  return { call, run, doc, patches, posts, fake };
}

const base = { entitySet: "Document_ПриходнаяНакладная", ref: DOC };
const line = { nomenclatureRef: ITEM, quantity: 3, price: 100, vatRate: "НДС20" };

describe("правка строк документа Розницы", () => {
  it("добавление: прежние строки как в 1С, новая — сборкой создания; сверено и в тексте ответа", async () => {
    const s = setup();
    const r = await s.run("write.document.add_document_line", { ...base, line });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    const rows = s.patches[0]!["Запасы"] as Array<Record<string, unknown>>;
    expect(rows.map((x) => x["LineNumber"])).toEqual(["1", "2", "3"]);
    expect(rows[0]).toMatchObject({ Заказ: ORDER });
    expect(rows[2]).toMatchObject({
      Номенклатура_Key: ITEM,
      Количество: 3,
      Сумма: 300,
      СуммаНДС: 50,
      Всего: 300,
      ЕдиницаИзмерения: UNIT,
    });
    expect(Object.keys(s.patches[0]!)).toEqual(["Запасы"]);
    expect(r.sc["verified"]).toBe(true);
    // Текст ответа — тот же, что structuredContent: клиенты, читающие текст, видят сверку.
    expect(JSON.parse(r.text)).toEqual(r.sc);
    expect(r.sc["readbackNote"]).toBeUndefined();
    expect(s.fake.violations).toEqual([]);
  });

  it("замена и удаление строк; последнюю строку не удаляет", async () => {
    const s = setup();
    const rep = await s.run("write.document.update_document_lines", { ...base, lines: [line] });
    expect(rep.isError, rep.text.slice(0, 400)).toBeFalsy();
    expect((s.patches[0]!["Запасы"] as unknown[]).length).toBe(1);
    const last = await s.call("write.document.remove_document_line", { ...base, lineNumber: 1 });
    expect(last.isError).toBe(true);
    expect(last.text).toContain("последнюю строку");
  });

  it("проведённый документ — отказ без записи; счёт Бухгалтерии в строке — отказ", async () => {
    const posted = setup({ posted: true });
    const r = await posted.call("write.document.add_document_line", { ...base, line });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("проведён");
    const s = setup();
    const acc = await s.call("write.document.add_document_line", {
      ...base,
      line: { ...line, incomeAccount: "90.01" },
    });
    expect(acc.isError).toBe(true);
    expect(acc.text).toContain("incomeAccount");
    expect([...posted.patches, ...s.patches]).toEqual([]);
  });

  it("у денежного документа строк нет — отказ", async () => {
    const s = setup();
    const r = await s.call("write.document.add_document_line", {
      entitySet: "Document_ПоступлениеВКассу",
      ref: PAY,
      line,
    });
    expect(r.isError).toBe(true);
    expect(s.patches).toEqual([]);
  });
});

describe("замена строк Розницы не теряет характеристику, ГТД и страну (ревью 17.12.2026)", () => {
  const CHAR = "aaaaaaaa-0000-4000-8000-000000000c01";
  const GTD = "aaaaaaaa-0000-4000-8000-000000000c02";
  const marked = {
    LineNumber: "1",
    Номенклатура_Key: ITEM,
    Количество: 1,
    Цена: 10,
    Характеристика_Key: CHAR,
    НомерГТД_Key: GTD,
  };

  it("позиция одной строкой — поля переходят в новую строку", async () => {
    const s = setup({ rows: [marked] });
    const r = await s.run("write.document.update_document_lines", { ...base, lines: [line] });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect((s.patches[0]!["Запасы"] as Array<Record<string, unknown>>)[0]).toMatchObject({
      Количество: 3,
      Характеристика_Key: CHAR,
      НомерГТД_Key: GTD,
    });
  });

  it("позиция несколькими строками — отказ без записи", async () => {
    const s = setup({ rows: [marked, { ...marked, LineNumber: "2", Характеристика_Key: undefined }] });
    const r = await s.call("write.document.update_document_lines", { ...base, lines: [line] });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Характеристика_Key");
    const twice = setup({ rows: [marked] });
    const r2 = await twice.call("write.document.update_document_lines", { ...base, lines: [line, line] });
    expect(r2.isError).toBe(true);
    expect([...s.patches, ...twice.patches]).toEqual([]);
  });
});

describe("поля шапки документа Розницы", () => {
  it("комментарий и склад — да; договор — отказ; подразделение вместо склада — отказ", async () => {
    const s = setup();
    const ok = await s.run("write.entity.update_entity", { ...base, fields: { Комментарий: "новый" } });
    expect(ok.isError, ok.text.slice(0, 300)).toBeFalsy();
    const bad = await s.call("write.entity.update_entity", { ...base, fields: { Договор_Key: ITEM } });
    expect(bad.isError).toBe(true);
    expect(bad.text).toContain("Договор_Key");
    const dep = await s.call("write.entity.update_entity", {
      ...base,
      fields: { СтруктурнаяЕдиница_Key: DEP },
    });
    expect(dep.isError).toBe(true);
    expect(dep.text).toContain("подразделение");
    expect(s.patches).toEqual([{ Комментарий: "новый" }]);
  });
});

describe("копия документа Розницы", () => {
  it("без основания и заказа строк; количество — сумма, НДС и всего пересчитаны", async () => {
    const s = setup();
    const r = await s.run("write.document.copy_document", {
      ...base,
      fields: { Комментарий: "копия" },
      lines: [{ lineNumber: 1, fields: { Количество: 4 } }],
    });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Document_ПриходнаяНакладная"]);
    const body = s.posts[0]!.body;
    expect(body["ДокументОснование"]).toBeUndefined();
    expect(body["Posted"]).toBe(false);
    expect(String(body["Комментарий"])).toContain("копия");
    const rows = body["Запасы"] as Array<Record<string, unknown>>;
    expect(rows[0]!["Заказ"]).toBeUndefined();
    expect(rows[0]).toMatchObject({ Количество: 4, Сумма: 400, СуммаНДС: 66.67, Всего: 400 });
    expect(rows[1]).toMatchObject({ Количество: 1, Сумма: 50 });
    expect(s.fake.violations).toEqual([]);
  });

  it("денег: расшифровка как в образце, правка строк — отказ; поле вне списка — отказ", async () => {
    const s = setup();
    const money = { entitySet: "Document_ПоступлениеВКассу", ref: PAY };
    const r = await s.run("write.document.copy_document", money);
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(s.posts[0]!.body["РасшифровкаПлатежа"]).toEqual([
      { LineNumber: "1", СуммаПлатежа: 300, Документ: SALE },
    ]);
    expect(r.text).toContain("Расшифровка платежа скопирована");
    const lines = await s.call("write.document.copy_document", {
      ...money,
      lines: [{ lineNumber: 1, fields: { Количество: 1 } }],
    });
    expect(lines.isError).toBe(true);
    const field = await s.call("write.document.copy_document", { ...money, fields: { СуммаДокумента: 1 } });
    expect(field.isError).toBe(true);
    // Розничная выручка по отчёту о продажах: коннектор её не создаёт, копия на живой rtl не провелась.
    const retail = await s.call("write.document.copy_document", { ...money, ref: RETAIL });
    expect(retail.isError).toBe(true);
    expect(retail.text).toContain("РозничнаяВыручка");
    expect(s.posts.length).toBe(1);
  });
});
