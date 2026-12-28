import { describe, it, expect, vi, afterEach } from "vitest";
import { type GoodsLine } from "../src/tools/write-core.js";
import { inheritPreviousRows, lineFromRow } from "../src/tools/write.js";
import { snapshotConnection, snapshotTools, SNAPSHOT_REF } from "./helpers/metadata-snapshot.js";

const NOM_A = "aaaaaaaa-0000-4000-8000-000000000001";
const NOM_B = "bbbbbbbb-0000-4000-8000-000000000002";
const ACC = "cccccccc-0000-4000-8000-000000000003";

const row = (nom: string, over: Record<string, unknown> = {}) => ({
  LineNumber: "1",
  Ref_Key: SNAPSHOT_REF,
  Номенклатура_Key: nom,
  Содержание: `Услуги ${nom.slice(0, 4)} за ноябрь`,
  Количество: 1,
  Цена: 1000,
  Сумма: 1000,
  СтавкаНДС: "БезНДС",
  СчетДоходов_Key: ACC,
  Субконто: "sub-1",
  ...over,
});

const line = (nom: string, over: Partial<GoodsLine> = {}): GoodsLine => ({
  nomenclatureRef: nom,
  quantity: 2,
  price: 1500,
  vatRate: "БезНДС",
  ...over,
});

describe("inheritPreviousRows — замена строк сохраняет поля прежних", () => {
  const previous = [lineFromRow(row(NOM_A)), lineFromRow(row(NOM_B))];

  it("строка с той же номенклатурой получает содержание, счёт и прочие поля прежней", () => {
    const [a] = inheritPreviousRows([line(NOM_A)], previous);
    expect(a!.content).toBe("Услуги aaaa за ноябрь");
    expect(a!.incomeAccount).toBe(ACC);
    expect(a!.source?.["Субконто"]).toBe("sub-1");
    // Количество и цена — новые.
    expect(a!.quantity).toBe(2);
    expect(a!.price).toBe(1500);
  });

  it("пара ищется по номенклатуре, а не по номеру строки", () => {
    const out = inheritPreviousRows([line(NOM_B), line(NOM_A)], previous);
    expect(out[0]!.content).toBe("Услуги bbbb за ноябрь");
    expect(out[1]!.content).toBe("Услуги aaaa за ноябрь");
  });

  it("новая номенклатура ничего не наследует", () => {
    const [n] = inheritPreviousRows([line("dddddddd-0000-4000-8000-000000000004")], previous);
    expect(n!.source).toBeUndefined();
    expect(n!.content).toBeUndefined();
  });

  it("заданные в строке content и счёт важнее прежних", () => {
    const [a] = inheritPreviousRows(
      [line(NOM_A, { content: "Новый текст", incomeAccount: "90.01.2" })],
      previous,
    );
    expect(a!.content).toBe("Новый текст");
    expect(a!.incomeAccount).toBe("90.01.2");
  });

  it("повтор номенклатуры в новых строках — без переноса, как раньше", () => {
    const out = inheritPreviousRows([line(NOM_A), line(NOM_A)], previous);
    expect(out.every((l) => l.source === undefined && l.content === undefined)).toBe(true);
  });

  it("повтор номенклатуры в прежних строках — без переноса: пару не угадываем (ревью 15.12)", () => {
    // Одна услуга в двух строках с разным содержанием; после правки осталась одна строка.
    const prev = [
      lineFromRow(row(NOM_A, { Содержание: "Разработка сайта", Сумма: 10000 })),
      lineFromRow(row(NOM_A, { Содержание: "Хостинг на год", Сумма: 500 })),
    ];
    const [a] = inheritPreviousRows([line(NOM_A, { price: 600, quantity: 1 })], prev);
    expect(a!.content).toBeUndefined();
    expect(a!.source).toBeUndefined();
  });

  it("регистр GUID не мешает паре", () => {
    const [a] = inheritPreviousRows([line(NOM_A.toUpperCase())], previous);
    expect(a!.content).toBe("Услуги aaaa за ноябрь");
  });
});

describe("update_document_lines в Бухгалтерии: предпросмотр сохраняет содержание и субконто", () => {
  afterEach(() => vi.restoreAllMocks());

  it("«поменяй цену» не стирает содержание, счёт и субконто строки", async () => {
    const conn = snapshotConnection({ ODATA_WRITABLE: "true" });
    const doc = {
      Ref_Key: SNAPSHOT_REF,
      Организация_Key: SNAPSHOT_REF,
      Posted: false,
      ВидОперации: "Товары",
      Товары: [row(NOM_A)],
    };
    vi.spyOn(conn.client, "getEntity").mockResolvedValue(doc);
    const patch = vi.spyOn(conn.client, "patch").mockResolvedValue({ ...doc } as never);
    const tools = snapshotTools(conn);
    await tools["write.document.update_document_lines"]!.handler(
      {
        entitySet: "Document_РеализацияТоваровУслуг",
        ref: SNAPSHOT_REF,
        lines: [{ nomenclatureRef: NOM_A, quantity: 1, price: 1200, vatRate: "БезНДС" }],
        confirm: true,
      },
      {},
    );
    expect(patch).toHaveBeenCalledTimes(1);
    const body = patch.mock.calls[0]![1] as Record<string, Array<Record<string, unknown>>>;
    const sent = body["Товары"]![0]!;
    expect(sent["Содержание"]).toBe("Услуги aaaa за ноябрь");
    expect(sent["Субконто"]).toBe("sub-1");
    expect(sent["СчетДоходов_Key"]).toBe(ACC);
    expect(sent["Цена"]).toBe(1200);
    expect(sent["Сумма"]).toBe(1200);
  });
});
