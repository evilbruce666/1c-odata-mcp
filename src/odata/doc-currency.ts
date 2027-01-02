import type { Connection } from "../context.js";
import { readByRefs } from "./accounting.js";
import { reportGap } from "./gaps.js";

/**
 * Сумма документа — в валюте документа. Отчёты, которые складывают суммы документов, раньше складывали рубли с
 * долларами: 100 000 ₽ и 500 $ давали 100 500. Теперь в итог идёт основная валюта, а остальные — отдельным списком.
 */
const FIELDS = ["ВалютаДокумента_Key", "Валюта_Key", "ВалютаДенежныхСредств_Key"] as const;

/** Поле валюты документа в этой конфигурации. */
export const currencyField = (props: ReadonlySet<string>): string | undefined =>
  FIELDS.find((f) => props.has(f));

const refOf = (v: unknown): string => {
  const ref = typeof v === "string" ? v.toLowerCase() : "";
  return /^0{8}-/.test(ref) ? "" : ref;
};
const cents = (c: number): number => Math.round(c) / 100;

export interface CurrencySplit {
  /**
   * true — документ в основной валюте, его сумму складывают. false — в другой: она учтена в otherCurrencies. Валюта не
   * заполнена — основная: так у документов, где её и не бывает другой.
   */
  main: (currency: unknown, amount: { cents: number; isIn: boolean }) => boolean;
  /** Обозначение валюты документа; undefined, пока валюта одна. */
  label: (currency: unknown) => string | undefined;
  /** Поля ответа: пусто, если других валют не было. flat — одна сумма вместо прихода и расхода (продажи, налоги). */
  extra: (flat?: boolean) => {
    otherCurrencies?: Array<Record<string, string | number>>;
  };
  /** Пояснение к итогам; undefined, если других валют не было. */
  note: () => string | undefined;
}

/** refs — валюты всех документов ответа. Одна валюта — справочник не читаем: делить нечего. */
export async function currencySplit(conn: Connection, refs: Iterable<unknown>): Promise<CurrencySplit> {
  const counts = new Map<string, number>();
  for (const r of refs) {
    const ref = refOf(r);
    if (ref) counts.set(ref, (counts.get(ref) ?? 0) + 1);
  }
  const cards = new Map<string, { name: string; code: string }>();
  let mainRef: string | undefined;
  if (counts.size > 1) {
    try {
      for (const [k, v] of await readByRefs(conn, "Catalog_Валюты", counts.keys(), [
        "Ref_Key",
        "Description",
        "Code",
      ]))
        cards.set(k.toLowerCase(), {
          name: String(v["Description"] ?? "").trim(),
          code: String(v["Code"] ?? "").trim(),
        });
    } catch (e) {
      reportGap("не прочитаны названия валют", e);
    }
    // Розница: справочник обычно не включён в «Состав OData» — валюты показываем ссылками.
    if (!cards.size)
      reportGap(
        "валюты показаны ссылками, а основной считается самая частая: опубликуйте справочник «Валюты» (Catalog_Валюты)",
        new Error("Catalog_Валюты"),
      );
    const regulated = conn.behavior.regulatedCurrencyCode ?? "643";
    mainRef =
      [...counts.keys()].find((r) => cards.get(r)?.code === regulated) ??
      // Рублёвых документов нет или справочник закрыт: основной считаем самую частую, и заметка её называет.
      [...counts].sort((a, b) => b[1] - a[1])[0]![0];
  }
  const nameOf = (ref: string) => cards.get(ref)?.name || ref;
  const other = new Map<string, { documents: number; inflow: number; outflow: number }>();
  return {
    main(currency, { cents: c, isIn }) {
      const ref = refOf(currency);
      if (!mainRef || !ref || ref === mainRef) return true;
      const o = other.get(ref) ?? { documents: 0, inflow: 0, outflow: 0 };
      o.documents += 1;
      o[isIn ? "inflow" : "outflow"] += c;
      other.set(ref, o);
      return false;
    },
    label: (currency) => (mainRef ? nameOf(refOf(currency) || mainRef) : undefined),
    extra: (flat = false) =>
      other.size
        ? {
            otherCurrencies: [...other].map(([ref, o]) => ({
              currency: nameOf(ref),
              documents: o.documents,
              ...(flat
                ? { amount: cents(o.inflow + o.outflow) }
                : { inflow: cents(o.inflow), outflow: cents(o.outflow) }),
            })),
          }
        : {},
    note: () =>
      other.size
        ? `Итоги — в валюте ${nameOf(mainRef!)}. Документы в ${[...other.keys()].map(nameOf).join(", ")} в них не входят, их суммы — в otherCurrencies.`
        : undefined,
  };
}
