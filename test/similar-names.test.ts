import { describe, it, expect } from "vitest";
import { similarNames, publicationHelp } from "../src/odata/publication.js";
import {
  bp30Metadata,
  ut11Metadata,
  snapshotConnection,
  snapshotTools,
} from "./helpers/metadata-snapshot.js";

const bp = new Set(bp30Metadata().entities.keys());
const ut = new Set(ut11Metadata().entities.keys());

describe("similarNames — похожие опубликованные имена для угаданного", () => {
  it.each([
    ["Document_РеализацияТоваров", bp, "Document_РеализацияТоваровУслуг"],
    ["Catalog_Контрагент", bp, "Catalog_Контрагенты"],
    ["Document_СчетНаОплату", bp, "Document_СчетНаОплатуПокупателю"],
    // Имя из Бухгалтерии в Управлении торговлей.
    ["Document_ПоступлениеТоваровУслуг", ut, "Document_ПриобретениеТоваровУслуг"],
  ])("%s → предлагает %s", (asked, available, expected) => {
    expect(similarNames(available, asked)).toContain(expected);
  });

  it("не больше трёх и только того же вида", () => {
    const out = similarNames(bp, "Document_Реализация");
    expect(out.length).toBeLessThanOrEqual(3);
    expect(out.every((s) => s.startsWith("Document_"))).toBe(true);
  });

  it("таблицы документов не предлагаются, если спрашивали документ", () => {
    expect(similarNames(bp, "Document_РеализацияТоваров").some((s) => s.split("_").length > 2)).toBe(false);
  });

  it("ничего похожего — пусто, а не случайные имена", () => {
    expect(similarNames(bp, "Document_Абракадабра")).toEqual([]);
    expect(similarNames(bp, "БезВида")).toEqual([]);
  });

  it("текст отказа начинается с подсказки, когда есть похожие", () => {
    const text = publicationHelp(
      [{ label: "X", candidates: ["Catalog_Контрагент"] }],
      ["Catalog_Контрагенты"],
    );
    expect(text.startsWith("Если имя объекта задано неверно")).toBe(true);
    expect(text).toContain("Catalog_Контрагенты");
    expect(publicationHelp([{ label: "X", candidates: ["Catalog_Х"] }])).not.toContain(
      "Если имя объекта задано неверно",
    );
  });

  it("get_document с угаданным именем — отказ с подсказкой", async () => {
    const conn = snapshotConnection();
    const r = await snapshotTools(conn)["read.document.get_document"]!.handler(
      { entitySet: "Document_РеализацияТоваров", ref: "11111111-1111-4111-8111-111111111111" },
      {},
    );
    expect(r.isError).toBe(true);
    expect(JSON.stringify(r.content)).toContain("Document_РеализацияТоваровУслуг");
  });
});
