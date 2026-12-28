import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { InputError } from "../errors.js";
import { tradeWriting } from "../odata/configuration.js";
import { odataGuid, refGuid } from "../odata/query.js";
import { recordsOf } from "./trade-money.js";
import { round2 } from "../odata/money.js";
import { RATE, rateRefs } from "./trade-sales.js";
import { createCore, docDate, resolveCatalogItem, resolveOrgRef } from "./write-core.js";

/**
 * Авансовый отчёт в УТ, КА 2 и ERP 2: таблица «Прочие расходы», статья расходов вместо счёта затрат. Живая КА 2.6 и
 * копия УТ 11.5 (24.12.2026): документ проводится со статусом «Утвержден» и списывает сумму с подотчётного лица в
 * регистре «Денежные средства у подотчётных лиц». Товары в самом отчёте не живут: их оформляет приобретение с операцией
 * «Закупка через подотчётное лицо».
 */
export const TRADE_ADVANCE = "Document_АвансовыйОтчет";
const REGISTER = "AccumulationRegister_ДенежныеСредстваУПодотчетныхЛиц";
const EXPENSE_ITEMS = "ChartOfCharacteristicTypes_СтатьиРасходов";

export async function tradeAdvanceSet(conn: Connection): Promise<string | undefined> {
  if (!(await tradeWriting(conn))) return undefined;
  const meta = (await conn.getMetadata()).entities;
  const head = new Set(meta.get(TRADE_ADVANCE)?.properties.map((p) => p.name) ?? []);
  const rows = new Set(meta.get(`${TRADE_ADVANCE}_ПрочиеРасходы`)?.properties.map((p) => p.name) ?? []);
  return head.has("ПодотчетноеЛицо_Key") && rows.has("СтатьяРасходов") ? TRADE_ADVANCE : undefined;
}

export interface TradeAdvanceInput {
  organization?: string | undefined;
  person: string;
  date?: string | undefined;
  purpose?: string | undefined;
  department?: string | undefined;
  comment?: string | undefined;
  expenses: ReadonlyArray<{
    documentKind: string;
    documentNumber?: string | undefined;
    documentDate?: string | undefined;
    content: string;
    amount: number;
    vatRate: string;
    expenseItem?: string | undefined;
  }>;
}

export async function createTradeAdvance(
  conn: Connection,
  input: TradeAdvanceInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const missing = input.expenses.flatMap((e, i) => (e.expenseItem ? [] : [i + 1]));
  if (missing.length)
    throw new InputError(
      `Управление торговлей, КА, ERP: укажите expenseItem — статью расходов — в строках ${missing.join(", ")}; уточните её у пользователя. Ничего не записано.`,
    );
  const items = new Map<string, string>();
  for (const name of new Set(input.expenses.map((e) => e.expenseItem!)))
    items.set(name, (await resolveCatalogItem(conn, [EXPENSE_ITEMS], "Статья расходов", name)).ref);
  const person = await resolveCatalogItem(conn, ["Catalog_ФизическиеЛица"], "Физическое лицо", input.person);
  const rates = await rateRefs(
    conn,
    input.expenses.map((e) => ({ nomenclatureRef: "", quantity: 1, price: e.amount, vatRate: e.vatRate })),
  );
  const department = input.department
    ? (await resolveCatalogItem(conn, ["Catalog_СтруктураПредприятия"], "Подразделение", input.department))
        .ref
    : undefined;
  const date = await docDate(conn, input.date);
  const rows = input.expenses.map((e, i) => {
    const percent = RATE[e.vatRate]!.percent;
    const vat = round2((e.amount * percent) / (100 + percent));
    return {
      LineNumber: i + 1,
      НаименованиеВходящегоДокумента: e.documentKind,
      ...(e.documentNumber ? { НомерВходящегоДокумента: e.documentNumber } : {}),
      ...(e.documentDate ? { ДатаВходящегоДокумента: `${e.documentDate}T00:00:00` } : {}),
      Содержание: e.content,
      // Цена включает НДС: «Сумма» — вся сумма чека, как у отчётов, созданных в 1С.
      Сумма: round2(e.amount),
      СтавкаНДС_Key: rates.get(e.vatRate),
      ...(vat ? { СуммаНДС: vat } : {}),
      СуммаСНДС: round2(e.amount),
      СтатьяРасходов: items.get(e.expenseItem!),
      СтатьяРасходов_Type: `StandardODATA.${EXPENSE_ITEMS}`,
      ...(department ? { Подразделение_Key: department } : {}),
    };
  });
  const total = round2(rows.reduce((t, r) => t + r.Сумма, 0));
  const payload = {
    Date: date,
    Posted: false,
    Организация_Key: await resolveOrgRef(conn, input.organization),
    ПодотчетноеЛицо_Key: person.ref,
    ...(department ? { Подразделение_Key: department } : {}),
    Валюта_Key: (await resolveCatalogItem(conn, ["Catalog_Валюты"], "Справочник «Валюты»", "643")).ref,
    СуммаИзрасходовано: total,
    ЦенаВключаетНДС: true,
    ...(input.purpose ? { НазначениеАванса: input.purpose } : {}),
    // Только утверждённый отчёт делает движения.
    Статус: "Утвержден",
    ДатаУтверждения: date,
    ...(input.comment ? { Комментарий: input.comment } : {}),
    ПрочиеРасходы: rows,
  };
  const notes = [
    "Статус «Утвержден»: без него 1С движений по отчёту не делает.",
    "Купленные товары оформляются не здесь, а поступлением с операцией «Закупка через подотчётное лицо» в 1С.",
  ];
  return createCore(conn, TRADE_ADVANCE, payload, confirm, notes, (created) => {
    const saved = (created["ПрочиеРасходы"] as ODataEntity[] | undefined) ?? [];
    const lost = saved.filter(
      (r) => !r["СтатьяРасходов"] || /^0{8}-/.test(String(r["СтатьяРасходов"])),
    ).length;
    return saved.length !== rows.length || lost
      ? "1С сохранила строки не полностью (статья расходов или строка потеряна). Проверьте документ в 1С, прежде чем проводить."
      : undefined;
  });
}

const cents = (v: unknown) => Math.round(Number(v ?? 0) * 100);

/** Проведение: сумма отчёта списана с этого подотчётного лица; после отмены движений нет. */
export async function verifyTradeAdvance(
  conn: Connection,
  entitySet: string,
  docRef: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  if (entitySet !== TRADE_ADVANCE || !(await tradeAdvanceSet(conn))) return undefined;
  const guid = refGuid(docRef);
  try {
    const records = await recordsOf(conn, REGISTER, entitySet, guid);
    const doc = await conn.client.getEntity<ODataEntity>(`${entitySet}(${odataGuid(guid)})?$format=json`);
    const want = post ? cents(doc["СуммаИзрасходовано"]) : 0;
    const got = records
      .filter((r) => r["RecordType"] === "Expense" && r["ПодотчетноеЛицо_Key"] === doc["ПодотчетноеЛицо_Key"])
      .reduce((t, r) => t + cents(r["Сумма"]), 0);
    const matched = got === want && (post || !records.length);
    return {
      movementsVerified: matched,
      movements: { register: REGISTER, expected: want / 100, found: got / 100 },
      ...(matched
        ? {}
        : {
            verified: false,
            note:
              post && doc["Статус"] !== "Утвержден"
                ? `Документ проведён, но движений нет: статус «${String(doc["Статус"])}», а нужен «Утвержден».`
                : "Сумма в регистре подотчётных не совпала с отчётом. Проверьте документ в 1С.",
          }),
    };
  } catch (e) {
    return {
      movementsVerified: false,
      movementsNote: `Проведение выполнено, движения прочитать не удалось: ${e instanceof Error ? e.message : String(e)}`,
    };
  }
}
