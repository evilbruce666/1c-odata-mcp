import type { Connection } from "../context.js";
import { readByRefs } from "./accounting.js";
import { cached } from "./cache.js";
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
   * true — документ в валюте итога, его сумму складывают. false — в другой: она учтена в otherCurrencies. Валюта не
   * заполнена — это валюта учёта (рубль): так у документов, где другой и не бывает.
   */
  main: (currency: unknown, amount: { cents: number; isIn: boolean }) => boolean;
  /** Обозначение валюты документа; undefined, пока валюта одна. */
  label: (currency: unknown) => string | undefined;
  /** Поля ответа: пусто, если других валют не было. flat — одна сумма вместо прихода и расхода (продажи, налоги). */
  extra: (flat?: boolean) => {
    otherCurrencies?: Array<Record<string, string | number>>;
  };
  /** Пояснение к итогам; undefined, если все документы в валюте учёта. */
  note: () => string | undefined;
}

/** Ссылка «валюта не заполнена»: валюта учёта. */
const BLANK = "";

/**
 * refs — валюты всех документов ответа. Одна валюта — ещё не значит рубль: итог по одним долларовым документам называет
 * валюту, а документы без валюты рядом с ними — рублёвые. Карточки валют кэшируются.
 */
export async function currencySplit(conn: Connection, refs: Iterable<unknown>): Promise<CurrencySplit> {
  const counts = new Map<string, number>();
  let blanks = false;
  for (const r of refs) {
    const ref = refOf(r);
    if (!ref) blanks = true;
    else counts.set(ref, (counts.get(ref) ?? 0) + 1);
  }
  const cards = new Map<string, { name: string; code: string }>();
  let mainRef: string | undefined;
  const regulated = conn.behavior.regulatedCurrencyCode ?? "643";
  const mixed = counts.size > 1 || (counts.size === 1 && blanks);
  if (counts.size) {
    const keys = [...counts.keys()].sort();
    try {
      const read = () => readByRefs(conn, "Catalog_Валюты", keys, ["Ref_Key", "Description", "Code"]);
      for (const [k, v] of await cached(conn, `doc-currencies:${keys.join()}`, read))
        cards.set(k.toLowerCase(), {
          name: String(v["Description"] ?? "").trim(),
          code: String(v["Code"] ?? "").trim(),
        });
    } catch (e) {
      reportGap("не прочитаны названия валют", e);
    }
    // Розница: справочник обычно не включён в «Состав OData» — валюты показываем ссылками.
    if (!cards.size && counts.size === 1 && blanks)
      reportGap(
        `валюта части документов не заполнена, у остальных она одна (${keys[0]}), и какая — не узнать: суммы сложены, итог может смешивать валюты. Опубликуйте справочник «Валюты» (Catalog_Валюты)`,
        new Error("Catalog_Валюты"),
      );
    if (!cards.size && counts.size > 1)
      reportGap(
        "валюты показаны ссылками, а основной считается самая частая: опубликуйте справочник «Валюты» (Catalog_Валюты)",
        new Error("Catalog_Валюты"),
      );
    mainRef =
      keys.find((r) => cards.get(r)?.code === regulated) ??
      // Рублёвых ссылок нет, но есть документы без валюты — они и есть рублёвые. Иначе основной считаем самую частую, и
      // заметка её называет. Справочник закрыт, а валюта одна — делить не по чему.
      (blanks && cards.size
        ? BLANK
        : counts.size > 1 || cards.size
          ? [...counts].sort((a, b) => b[1] - a[1])[0]![0]
          : undefined);
    // Всё в валюте учёта — ответ прежний.
    if (counts.size === 1 && cards.get(keys[0]!)?.code === regulated) mainRef = undefined;
  }
  const nameOf = (ref: string) => (ref === BLANK ? "учёта" : cards.get(ref)?.name || ref);
  const other = new Map<string, { documents: number; inflow: number; outflow: number }>();
  return {
    main(currency, { cents: c, isIn }) {
      const ref = refOf(currency);
      if (mainRef === undefined || !ref || ref === mainRef) return true;
      const o = other.get(ref) ?? { documents: 0, inflow: 0, outflow: 0 };
      o.documents += 1;
      o[isIn ? "inflow" : "outflow"] += c;
      other.set(ref, o);
      return false;
    },
    label: (currency) => (mainRef === undefined ? undefined : nameOf(refOf(currency) || mainRef)),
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
        : mainRef && !mixed
          ? `Итоги — в валюте ${nameOf(mainRef)}: других документов в отборе нет.`
          : undefined,
  };
}
