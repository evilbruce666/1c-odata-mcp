import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { callServer } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";

/** Бухгалтерия: вид, единица и ставка НДС новой позиции не записываются — ответ называет их, а не молчит. */
const create = async (args: Record<string, unknown>) => {
  const fake = fake1C({
    READ_ONLY: "false",
    ODATA_WRITABLE: "true",
    ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-unused-")),
  });
  const r = await callServer(fake.ctx, "write.catalog.create_nomenclature", { name: "Ластик", ...args });
  expect(r.isError, JSON.stringify(r.content)).toBeFalsy();
  const sc = r.structuredContent as { payload: Record<string, unknown>; notes?: string[] };
  return { payload: sc.payload, notes: (sc.notes ?? []).join("\n") };
};

describe("create_nomenclature в Бухгалтерии: поля другой конфигурации", () => {
  it("unit, vatRate и kind названы в заметке", async () => {
    const r = await create({ unit: "упак", vatRate: "10%", kind: "Товары" });
    expect(r.payload).toEqual({ Description: "Ластик" });
    expect(r.notes).toContain("Не применены: kind, unit, vatRate");
  });

  it("только переданные; без них заметки нет", async () => {
    expect((await create({ unit: "упак" })).notes).toContain("Не применены: unit —");
    expect((await create({ article: "ЛС-5" })).notes).toBe("");
  });
});
