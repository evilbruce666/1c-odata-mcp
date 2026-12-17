import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * write.warehouse.create_assembly — комплектация и разукомплектация. Розница (живая rtl, 17.12.2026: сборка и
 * разборка проведены, сверка сошлась; склад материалов — явно, иначе 1С ставит основной); Бухгалтерия (живая ip:
 * создано непроведённым, тело как у образца формы; 17.12.2026 проведено с разрешения владельца); Управление
 * торговлей — «Сборка товаров» (копия рабочей базы: проведена со сверкой склада; разборок там нет — отказ).
 */

const KIT = "aaaaaaaa-0000-4000-8000-000000000201";
const COMP = "aaaaaaaa-0000-4000-8000-000000000202";
const SVC = "aaaaaaaa-0000-4000-8000-000000000203";
const W = "aaaaaaaa-0000-4000-8000-000000000204";
const UNIT = "aaaaaaaa-0000-4000-8000-000000000205";

function setup(schema: FakeSchema, data?: (q: FakeQuery) => Record<string, unknown>[] | undefined) {
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-asm-")),
    },
    { schema, ...(data ? { data } : {}) },
  );
  const call = async (args: Record<string, unknown>) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name: "write.warehouse.create_assembly", arguments: args })) as {
      isError?: boolean;
      structuredContent?: Record<string, unknown>;
      content: { text: string }[];
    };
    return { ...r, sc: r.structuredContent ?? {}, text: r.content.map((c) => c.text).join("") };
  };
  return { fake, call };
}

const retailData = (q: FakeQuery) => {
  if (q.fn) return undefined;
  if (q.base === "Catalog_СтруктурныеЕдиницы")
    return [{ Ref_Key: W, Description: "Склад", ТипСтруктурнойЕдиницы: "Склад", Code: "1" }];
  if (q.base === "Catalog_Номенклатура")
    return [
      { Ref_Key: KIT, Description: "Комплект", ТипНоменклатуры: "Запас", ЕдиницаИзмерения_Key: UNIT },
      { Ref_Key: COMP, Description: "Деталь", ТипНоменклатуры: "Запас", ЕдиницаИзмерения_Key: UNIT },
      { Ref_Key: SVC, Description: "Услуга", ТипНоменклатуры: "Услуга" },
    ].filter((r) => (q.params.get("$filter") ?? "").includes(r.Ref_Key));
  return undefined;
};

const base = {
  warehouse: "Склад",
  kitRef: KIT,
  quantity: 1,
  components: [{ nomenclatureRef: COMP, quantity: 2 }],
};

describe("комплектация: Розница", () => {
  it("сборка: склад и склад материалов один, комплектующие — «Запасы»; запись = предпросмотр", async () => {
    const s = setup("rtl30", retailData);
    const r = await s.call(base);
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({
      ВидОперации: "Сборка",
      СтруктурнаяЕдиница_Key: W,
      СтруктурнаяЕдиницаМатериалы_Key: W,
      Номенклатура_Key: KIT,
      Количество: 1,
      ЕдиницаИзмерения: UNIT,
      Запасы: [{ LineNumber: "1", Номенклатура_Key: COMP, Количество: 2, СтруктурнаяЕдиница_Key: W }],
    });
    const done = await s.call({ ...base, confirm: true, operationId: r.sc["operationId"] });
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.fake.violations).toEqual([]);
  });

  it("разборка — вид «Разборка»; услуга или комплект в комплектующих — отказ без записи", async () => {
    const s = setup("rtl30", retailData);
    const dis = await s.call({ ...base, disassembly: true });
    expect(dis.sc["payload"]).toMatchObject({ ВидОперации: "Разборка" });
    const svc = await s.call({ ...base, components: [{ nomenclatureRef: SVC, quantity: 1 }] });
    expect(svc.isError).toBe(true);
    expect(svc.text).toContain("только запасы");
    const self = await s.call({ ...base, components: [{ nomenclatureRef: KIT, quantity: 1 }] });
    expect(self.isError).toBe(true);
    expect(self.text).toContain("своим комплектующим");
    expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
  });
});

describe("комплектация: Бухгалтерия и УТ", () => {
  it("Бухгалтерия: «Комплектация», НДС не изменять, комплектующие с долей 0", async () => {
    const s = setup("bp30", (q) =>
      q.base === "Catalog_Номенклатура" && !q.fn
        ? [
            { Ref_Key: KIT, Description: "Комплект", Услуга: false, IsFolder: false, DeletionMark: false },
            { Ref_Key: COMP, Description: "Деталь", Услуга: false, IsFolder: false, DeletionMark: false },
          ].filter((r) => (q.params.get("$filter") ?? "").includes(r.Ref_Key))
        : undefined,
    );
    const r = await s.call({ ...base, warehouse: undefined });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({
      ВидОперации: "Комплектация",
      Номенклатура_Key: KIT,
      НДСвСтоимостиТоваров: "НеИзменять",
    });
    expect(
      (r.sc["payload"] as { Комплектующие: Array<Record<string, unknown>> }).Комплектующие[0],
    ).toMatchObject({
      Номенклатура_Key: COMP,
      Количество: 2,
      ДоляСтоимости: 0,
    });
    const dis = await s.call({ ...base, warehouse: undefined, disassembly: true });
    expect(dis.sc["payload"]).toMatchObject({ ВидОперации: "Разукомплектация" });
    expect(s.fake.violations).toEqual([]);
  });

  it("Управление торговлей: «Сборка товаров», статус «Собрано», налогообложение — из последней сборки", async () => {
    const s = setup("ut11", (q) => {
      if (q.fn) return undefined;
      const f = q.params.get("$filter") ?? "";
      if (q.base === "Catalog_Номенклатура")
        return [
          {
            Ref_Key: KIT,
            Description: "Комплект",
            ТипНоменклатуры: "Товар",
            IsFolder: false,
            DeletionMark: false,
          },
          {
            Ref_Key: COMP,
            Description: "Деталь",
            ТипНоменклатуры: "Товар",
            IsFolder: false,
            DeletionMark: false,
          },
        ].filter((r) => f.includes(r.Ref_Key));
      if (q.base === "Document_СборкаТоваров" && f.includes("Posted eq true"))
        return [
          { Number: "ЗВУТ-1", Date: "2026-11-12T10:00:00", СборкаПодДеятельность: "ПродажаОблагаетсяНДС" },
        ];
      return undefined;
    });
    const r = await s.call({ ...base, warehouse: undefined });
    expect(r.isError, r.text.slice(0, 400)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({
      ХозяйственнаяОперация: "СборкаТоваров",
      Статус: "СобраноРазобрано",
      Номенклатура_Key: KIT,
      Количество: 1,
      КоличествоУпаковок: 1,
      СборкаПодДеятельность: "ПродажаОблагаетсяНДС",
      Товары: [{ LineNumber: 1, Номенклатура_Key: COMP, Количество: 2, КоличествоУпаковок: 2 }],
    });
    const dis = await s.call({ ...base, warehouse: undefined, disassembly: true });
    expect(dis.isError).toBe(true);
    expect(dis.text).toContain("Разборку");
    expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
    expect(s.fake.violations).toEqual([]);
  });
});
