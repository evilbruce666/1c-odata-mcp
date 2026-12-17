import type { Connection } from "../context.js";
import { resolveEntity } from "../config/mapping.js";
import type { ODataEntity } from "../types/odata.js";
import { fetchAllForAggregation } from "./aggregate.js";
import { GUID_RE, nextDay, num, resolveNames } from "./accounting.js";
import { cmp, odataGuid } from "./query.js";
import { refOf } from "./settlements-aging.js";

/**
 * Деньги в Управлении торговлей: остатки регистров денежных средств вместо счетов 50/51/57. Тот же факт, что
 * get_cash_balance в Бухгалтерии, поэтому инструмент один, а источник выбирается по базе. Суммы — в регламентированной
 * валюте (СуммаРегл), как у счетов Хозрасчётного; сумма в валюте счёта — отдельно, если отличается.
 */

type CashKind = "bank" | "cash" | "pos" | "transit";

interface CashRegister {
  set: string;
  /** Подпись источника в ответе. */
  label: string;
  /** Вид строки: bank, cash, pos (кассы ККМ), transit. */
  kind: CashKind;
  /** Измерение-держатель и справочник для названий. */
  holder: string;
  holderCatalog?: string;
  /** Измерение валюты, если строки одного держателя бывают в разных валютах (переводы в пути). */
  currency?: string;
  /** Сумма итогов (УТ — регламентированная, УНФ — управленческая) и сумма в валюте счёта. */
  amount?: string;
  own?: string;
  /** Держатель составной: тип держателя (справочник для названий) — в этом поле. */
  holderType?: string;
  /** Вид и подпись строки по её значениям, когда в одном регистре и кассы, и счета (УНФ «Денежные средства»). */
  rowKind?: (row: ODataEntity) => { kind: CashKind; label: string };
}

/**
 * Розница 3.0 и УНФ: кассы и расчётные счета — один регистр «Денежные средства» (держатель составной, вид — по
 * ТипДенежныхСредств), кассы ККМ, деньги к поступлению (инкассация в пути) и эквайринг — оплаты картами, которые банк
 * ещё не зачислил (аналог 57.03). Суммы — СуммаBalance в валюте управленческого учёта, СуммаВалBalance — в валюте счёта.
 */
const UNF_REGISTERS: readonly CashRegister[] = [
  {
    set: "AccumulationRegister_ДенежныеСредства",
    label: "Безналичные",
    kind: "bank",
    holder: "БанковскийСчетКасса",
    holderType: "БанковскийСчетКасса_Type",
    currency: "Валюта_Key",
    amount: "СуммаBalance",
    own: "СуммаВалBalance",
    rowKind: (r) =>
      r["ТипДенежныхСредств"] === "Наличные"
        ? { kind: "cash", label: "Наличные в кассах" }
        : { kind: "bank", label: "Безналичные" },
  },
  {
    set: "AccumulationRegister_ДенежныеСредстваВКассахККМ",
    label: "В кассах ККМ",
    kind: "pos",
    holder: "КассаККМ_Key",
    holderCatalog: "Catalog_КассыККМ",
    amount: "СуммаBalance",
    own: "СуммаВалBalance",
  },
  {
    set: "AccumulationRegister_ДенежныеСредстваКПоступлению",
    label: "В пути",
    kind: "transit",
    holder: "Касса",
    holderType: "Касса_Type",
    amount: "СуммаBalance",
    own: "СуммаВалBalance",
  },
  {
    set: "AccumulationRegister_РасчетыПоЭквайрингу",
    label: "Эквайринг: оплаты картами к зачислению",
    kind: "transit",
    holder: "ЭквайринговыйТерминал_Key",
    holderCatalog: "Catalog_СпособыОплаты",
    amount: "СуммаBalance",
    own: "СуммаВалBalance",
  },
];

const REGISTERS: readonly CashRegister[] = [
  {
    set: "AccumulationRegister_ДенежныеСредстваБезналичные",
    label: "Безналичные",
    kind: "bank",
    holder: "БанковскийСчет_Key",
    holderCatalog: "Catalog_БанковскиеСчетаОрганизаций",
  },
  {
    set: "AccumulationRegister_ДенежныеСредстваНаличные",
    label: "Наличные в кассах",
    kind: "cash",
    holder: "Касса_Key",
    holderCatalog: "Catalog_Кассы",
  },
  {
    set: "AccumulationRegister_ДенежныеСредстваВКассахККМ",
    label: "В кассах ККМ",
    kind: "pos",
    holder: "КассаККМ_Key",
    holderCatalog: "Catalog_КассыККМ",
  },
  {
    set: "AccumulationRegister_ДенежныеСредстваВПути",
    label: "В пути",
    kind: "transit",
    holder: "ВидПереводаДенежныхСредств",
    currency: "Валюта_Key",
  },
];

/** Опубликован ли хоть один регистр денег УТ. */
export async function tradeCashPublished(conn: Connection): Promise<boolean> {
  const available = await conn.available();
  return REGISTERS.some((r) => available.has(r.set));
}

const toCents = (v: unknown): number => Math.round(num(v) * 100);

export async function tradeCashBalance(
  conn: Connection,
  o: {
    organizationRef?: string | undefined;
    organizationName?: string | undefined;
    asOf?: string | undefined;
    /** Розница/УНФ: свои регистры и суммы в управленческой валюте. */
    unf?: boolean;
  },
) {
  const t0 = Date.now();
  const available = await conn.available();
  const used = (o.unf ? UNF_REGISTERS : REGISTERS).filter((r) => available.has(r.set));
  type Line = {
    reg: CashRegister;
    kind: CashKind;
    label: string;
    holder: string;
    catalog?: string;
    cents: number;
    ownCents: number;
  };
  const lines: Line[] = [];
  let scanned = 0;
  for (const reg of used) {
    const params = [
      ...(o.asOf ? [`Period=datetime'${nextDay(o.asOf)}T00:00:00'`] : []),
      ...(o.organizationRef
        ? [`Condition='${cmp("Организация_Key", "eq", odataGuid(o.organizationRef)).replace(/'/g, "''")}'`]
        : []),
    ];
    const path = `${reg.set}/Balance${params.length ? `(${params.join(",")})` : ""}`;
    const amount = reg.amount ?? "СуммаРеглBalance";
    const own = reg.own ?? "СуммаBalance";
    const { rows } = await fetchAllForAggregation(
      conn,
      path,
      {
        select: [
          reg.holder,
          ...(reg.holderType ? [reg.holderType] : []),
          ...(reg.currency ? [reg.currency] : []),
          ...(reg.rowKind ? ["ТипДенежныхСредств"] : []),
          own,
          amount,
        ],
      },
      `деньги на ${o.asOf ?? "сейчас"}`,
    );
    scanned += rows.length;
    const byHolder = new Map<string, Line>();
    for (const r of rows as ODataEntity[]) {
      const holder = String(r[reg.holder] ?? "");
      const { kind, label } = reg.rowKind ? reg.rowKind(r) : { kind: reg.kind, label: reg.label };
      const typed = reg.holderType
        ? String(r[reg.holderType] ?? "").replace(/^StandardODATA\./, "")
        : undefined;
      const catalog = typed || reg.holderCatalog;
      // Сумма в валюте складывается только в одной валюте: иначе 100 USD и 500 ₽ дали бы «600».
      const key = `${kind}|${holder}|${reg.currency ? String(r[reg.currency] ?? "") : ""}`;
      const l = byHolder.get(key) ?? {
        reg,
        kind,
        label,
        holder,
        ...(catalog ? { catalog } : {}),
        cents: 0,
        ownCents: 0,
      };
      l.cents += toCents(r[amount]);
      l.ownCents += toCents(r[own]);
      byHolder.set(key, l);
    }
    lines.push(...[...byHolder.values()].filter((l) => l.cents !== 0 || l.ownCents !== 0));
  }

  const names = new Map<string, string>();
  for (const catalogName of new Set(lines.flatMap((l) => l.catalog ?? []))) {
    const catalog = resolveEntity([catalogName], available);
    const refs = lines.filter((l) => l.catalog === catalogName).flatMap((l) => refOf(l.holder) ?? []);
    if (catalog && refs.length) for (const [k, v] of await resolveNames(conn, catalog, refs)) names.set(k, v);
  }

  const ORDER: CashKind[] = ["bank", "cash", "pos", "transit"];
  lines.sort(
    (a, b) =>
      ORDER.indexOf(a.kind) - ORDER.indexOf(b.kind) ||
      used.indexOf(a.reg) - used.indexOf(b.reg) ||
      b.cents - a.cents,
  );
  const sum = (kinds: CashKind[]) =>
    lines.filter((l) => kinds.includes(l.kind)).reduce((t, l) => t + l.cents, 0) / 100;
  const negative = lines.filter((l) => l.cents < 0);
  const notes = [
    o.unf
      ? "Розница/УНФ: остатки регистров денежных средств, а не счетов бухучёта. available — расчётные счета, кассы и " +
        "кассы ККМ; inTransit — деньги к поступлению (инкассация) и оплаты картами, которые банк ещё не зачислил " +
        "(комиссия банка из них ещё не удержана); special не ведётся, 0. Суммы — в валюте управленческого учёта; " +
        "currencyAmount — в валюте счёта или кассы, если она другая."
      : "Управление торговлей: остатки регистров денежных средств, а не счетов бухучёта. available — расчётные счета, " +
        "кассы и кассы ККМ; inTransit — деньги в пути (эквайринг, переводы между счетами и кассами); special в УТ не ведётся, 0. " +
        "Суммы — в регламентированной валюте; currencyAmount — в валюте счёта или кассы, если она другая.",
  ];
  if (negative.length)
    notes.push(`Отрицательные остатки (${negative.length}) — проверить в учёте: итоги с их учётом.`);
  const transit = sum(["transit"]);
  if (transit < 0) {
    // В регистре «в пути» отправка перевода — приход, получение — расход. Минус значит: получение отражено, а отправка
    // нет (на базе УТ 11.5 так накопилось −484 млн). Цифра регистра верна, но это не деньги в дороге.
    notes.push(
      `Деньги в пути отрицательные (${transit}): переводы получены, а их отправка в регистре не отражена — в учёте не ` +
        "закрыты пары документов (см. строки kind=transit по видам перевода). Остатки касс и счетов-получателей при этом " +
        "могут быть завышены; сверьте с отчётом 1С «Остатки денежных средств».",
    );
  }

  return {
    database: conn.cfg.name,
    ...(o.organizationName ? { organization: o.organizationName } : {}),
    ...(o.asOf ? { asOf: o.asOf } : {}),
    source: "registers",
    accounts: o.unf
      ? [
          ...new Set(lines.map((l) => `${l.label} (${l.reg.set})`)),
          ...used.filter((r) => !lines.some((l) => l.reg === r)).map((r) => `${r.label} (${r.set})`),
        ]
      : used.map((r) => `${r.label} (${r.set})`),
    available: sum(["bank", "cash", "pos"]),
    special: 0,
    inTransit: sum(["transit"]),
    balances: lines.map((l) => {
      // Вид перевода — значение перечисления, а не ссылка: Ref_Key только у GUID.
      const ref = GUID_RE.test(l.holder) ? refOf(l.holder) : undefined;
      return {
        account: l.label,
        kind: l.kind,
        ...(l.holder
          ? { holder: (ref && names.get(ref)) || l.holder, ...(ref ? { holderRef: ref } : {}) }
          : {}),
        amount: l.cents / 100,
        ...(l.ownCents !== l.cents ? { currencyAmount: l.ownCents / 100 } : {}),
      };
    }),
    note: notes.join(" "),
    scan: { rowsScanned: scanned, elapsedMs: Date.now() - t0 },
  };
}
