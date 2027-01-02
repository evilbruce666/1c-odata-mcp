import { afterEach, expect, it, vi } from "vitest";
import { callServer } from "./helpers/call-tool.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";
import { CREATE_CASES } from "./helpers/metadata-snapshot.js";
import { argsFor, manifest, RETAIL_CASES, retailData, TRADE_CASES } from "./helpers/tool-args.js";

/**
 * Суммы каждого создаваемого документа: сумма строки — количество × цена, НДС — по ставке, итог — сумма строк (с НДС
 * сверху, если цена без него), график оплаты — итог. Эталон считается здесь, а не берётся из кода. Раньше тесты
 * проверяли, что поле существует, и 5 × 120 = 120 их проходило.
 */
type Row = Record<string, unknown>;
const RATES: Record<string, number> = { БезНДС: 0, НДС10: 10, НДС20: 20, НДС22: 22 };
const QTY_PRICE = [
  [3, 33.33],
  [0.333, 10.01],
  [7, 0.07],
] as const;
const round2 = (n: number) => Math.round(Number((n * 100).toFixed(6))) / 100;
const num = (v: unknown) => Number(v ?? 0) || 0;

const create = Object.fromEntries(CREATE_CASES) as Record<string, Row>;
const tools = manifest.tools.filter((t) => {
  const line = t.inputSchema.properties?.["lines"]?.items?.properties;
  return (
    t.name.startsWith("write.") &&
    t.name.includes("create_") &&
    line &&
    "price" in line &&
    "nomenclatureRef" in line
  );
});
const reached = new Set<string>();

afterEach(() => vi.unstubAllGlobals());

it.each(
  (["bp30", "ut11", "ka26", "rtl30"] as const).flatMap((schema) =>
    tools.map((t) => [schema, t.name, t] as [FakeSchema, string, (typeof tools)[number]]),
  ),
)("%s %s", async (schema, name, tool) => {
  const props = tool.inputSchema.properties ?? {};
  const lineProps = props["lines"]?.items?.properties ?? {};
  const retail = schema === "rtl30";
  const own = {
    bp30: undefined,
    ut11: TRADE_CASES[name],
    ka26: TRADE_CASES[name],
    rtl30: RETAIL_CASES[name],
  }[schema];
  const base = { ...(own ?? create[name] ?? argsFor(tool)) };
  const first = (base["lines"] as Row[] | undefined)?.[0];
  if (!first) return;
  const problems: string[] = [];
  for (const [rate, percent] of "vatRate" in lineProps ? Object.entries(RATES) : [["", 0] as const])
    for (const included of "sumIncludesVat" in props ? [true, false] : [true]) {
      const lines = QTY_PRICE.map(([quantity, price]) => ({
        ...first,
        ...("factQuantity" in first ? { accountingQuantity: 0, factQuantity: quantity } : { quantity }),
        price,
        ...(rate ? { vatRate: rate } : {}),
      }));
      const fake = fake1C({ READ_ONLY: "true" }, { schema, ...(retail ? { data: retailData(name) } : {}) });
      const r = await callServer(fake.ctx, name, {
        ...base,
        lines,
        ...("sumIncludesVat" in props ? { sumIncludesVat: included } : {}),
      });
      if (r.isError) {
        expect(own, `не дошёл до предпросмотра: ${r.content?.[0]?.text?.slice(0, 200)}`).toBeUndefined();
        return; // не для этой конфигурации
      }
      reached.add(`${schema} ${name}`);
      const payload = r.structuredContent!["payload"] as Record<string, unknown>;
      const at = `${rate || "—"} ${included ? "в том числе" : "сверху"}`;
      const vatOf = (sum: number) =>
        round2(included ? (sum * percent) / (100 + percent) : (sum * percent) / 100);
      const rows = ["Товары", "Услуги", "Запасы"].flatMap((k) => (payload[k] as Row[] | undefined) ?? []);
      rows.forEach((row, i) => {
        const sum = round2(QTY_PRICE[i]![0] * QTY_PRICE[i]![1]);
        // У пересчёта «Сумма» — по учёту (ноль), а по факту — «СуммаФакт».
        const field = ["СуммаФакт", "Сумма"].find((f) => f in row);
        if (field && num(row[field]) !== sum)
          problems.push(`${at}: строка ${i + 1} ${String(row[field])} ≠ ${sum}`);
        if (percent && Math.abs(num(row["СуммаНДС"]) - vatOf(sum)) > 0.005)
          problems.push(`${at}: НДС строки ${i + 1} ${String(row["СуммаНДС"])} ≠ ${vatOf(sum)}`);
      });
      // Итога в шапке у складских документов бывает и нет (УТ: оприходование, списание) — решает схема.
      const set = r.structuredContent!["willCreate"] as string;
      const fields = (await fake.conn.getMetadata()).entities.get(set)!.properties.map((p) => p.name);
      if (!fields.includes("СуммаДокумента") || name.endsWith("create_inventory")) continue;
      // Перемещение УТ: цен нет ни в строках, ни в шапке — 1С берёт себестоимость, и ответ об этом говорит.
      if (!rows.some((row) => "Сумма" in row)) continue;
      // Розница: итог 1С считает сама при записи (живая rtl, 02.01.2027: 99,99 и 119,99 с НДС сверху).
      if (retail && !("СуммаДокумента" in payload)) continue;
      const total = round2(
        QTY_PRICE.reduce((t, [q, p]) => t + round2(q * p) + (included ? 0 : vatOf(round2(q * p))), 0),
      );
      if (num(payload["СуммаДокумента"]) !== total)
        problems.push(`${at}: итог ${String(payload["СуммаДокумента"])} ≠ ${total}`);
      const stages = payload["ЭтапыГрафикаОплаты"] as Row[] | undefined;
      if (stages?.length && round2(stages.reduce((t, s) => t + num(s["СуммаПлатежа"]), 0)) !== total)
        problems.push(`${at}: график оплаты не равен итогу`);
    }
  expect(problems).toEqual([]);
});

it("проверка не пустая: документы дошли до предпросмотра", () => {
  const count = (s: string) => [...reached].filter((x) => x.startsWith(s)).length;
  if (process.env.SHOW_REACHED) console.info([...reached].join("\n"));
  expect({ bp30: count("bp30") >= 12, ut11: count("ut11") >= 9, rtl30: count("rtl30") >= 8 }).toEqual({
    bp30: true,
    ut11: true,
    rtl30: true,
  });
});
