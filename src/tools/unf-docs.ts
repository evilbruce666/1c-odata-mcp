import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { unfRetail } from "../odata/configuration.js";
import { EMPTY_REF } from "../odata/pricing.js";
import { odataGuid } from "../odata/query.js";
import { readByRefs as readRefs } from "../odata/accounting.js";
import { fail } from "./_shared.js";
import { RATE, vatRefs } from "./unf-sales.js";
import { createCore, docDate, findCatalogObject, resolveOrgRef } from "./write.js";

/**
 * Счета-фактуры и авансовый отчёт 1С:Розница 3.0 и УНФ (живая rtl, 17.12.2026). Счёт-фактура — на основании
 * проведённой накладной: организация, контрагент, договор, валюта и суммы — из неё, строка «Документы основания»;
 * хозяйственную операцию 1С ставит сама. Авансовый отчёт — расходы сотрудника строками «Расходы» с номенклатурой-
 * услугой: из одних строк и сотрудника 1С провела отчёт (расчёты с подотчётником и расходы).
 */

const guid = (s: string): string => s.trim().replace(/[{}']/g, "").toLowerCase();
const money = (n: number): number => Math.round(n * 100) / 100;

async function readByRefs(conn: Connection, set: string, refs: readonly string[], select: string[]) {
  const found = await readRefs(conn, set, refs, select);
  return new Map([...found].map(([k, v]) => [k.toLowerCase(), v]));
}

const INVOICE = {
  received: {
    set: "Document_СчетФактураПолученный",
    base: "Document_ПриходнаяНакладная",
    baseOperation: "ПоступлениеОтПоставщика",
    operation: "Поступление",
    label: "Счёт-фактура полученный",
    baseLabel: "приходная накладная поступления от поставщика",
  },
  issued: {
    set: "Document_СчетФактура",
    base: "Document_РасходнаяНакладная",
    baseOperation: "ПродажаПокупателю",
    operation: "Продажа",
    label: "Счёт-фактура выданный",
    baseLabel: "расходная накладная продажи",
  },
} as const;
export type UnfInvoiceKind = keyof typeof INVOICE;
export const UNF_DOC_SETS = new Set([INVOICE.received.set, INVOICE.issued.set, "Document_АвансовыйОтчет"]);

export interface UnfInvoiceInput {
  baseDocumentRef: string;
  baseDocumentEntity?: string | undefined;
  date?: string | undefined;
  incomingNumber?: string | undefined;
  incomingDate?: string | undefined;
  operationCode?: string | undefined;
  comment?: string | undefined;
}

export async function createUnfInvoice(
  conn: Connection,
  kind: UnfInvoiceKind,
  input: UnfInvoiceInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const spec = INVOICE[kind];
  if (input.baseDocumentEntity && input.baseDocumentEntity !== spec.base)
    return fail(
      `${spec.label} в Рознице коннектор создаёт только на основании ${spec.base} (${spec.baseLabel}). Ничего не записано.`,
    );
  const ref = guid(input.baseDocumentRef);
  const b = (
    await readByRefs(
      conn,
      spec.base,
      [ref],
      [
        "Ref_Key",
        "Number",
        "Date",
        "Posted",
        "ВидОперации",
        "Организация_Key",
        "Контрагент_Key",
        "Договор_Key",
        "ВалютаДокумента_Key",
        "СуммаДокумента",
      ],
    )
  ).get(ref);
  if (!b)
    return fail(`Основание ${input.baseDocumentRef} не найдено среди ${spec.base}. Ничего не записано.`);
  if (b["ВидОперации"] !== spec.baseOperation)
    return fail(
      `Основание ${String(b["Number"])} — вида «${String(b["ВидОперации"])}», а нужна ${spec.baseLabel}. Ничего не записано.`,
    );
  if (b["Posted"] !== true) return fail(`Основание ${String(b["Number"])} не проведено. Ничего не записано.`);
  // НДС основания — сумма строк: в шапке накладной Розницы его нет.
  const base = await conn.client.getEntity<ODataEntity>(
    `${spec.base}(${odataGuid(ref)})?$format=json&$select=Ref_Key,Запасы`,
  );
  const vat = money(
    ((base["Запасы"] as ODataEntity[] | undefined) ?? []).reduce((s, r) => s + Number(r["СуммаНДС"] ?? 0), 0),
  );
  const date = await docDate(conn, input.date);
  const day = (d: string) => `${d.slice(0, 10)}T00:00:00`;
  const payload = Object.fromEntries(
    Object.entries({
      Date: date,
      ВидОперации: spec.operation,
      Организация_Key: String(b["Организация_Key"]),
      Контрагент_Key: String(b["Контрагент_Key"]),
      Договор_Key: String(b["Договор_Key"]),
      ВалютаДокумента_Key: String(b["ВалютаДокумента_Key"]),
      КодВидаОперации: input.operationCode ?? "01",
      ...(kind === "received"
        ? {
            НомерВходящегоДокумента: input.incomingNumber,
            ДатаВходящегоДокумента: day(input.incomingDate ?? String(b["Date"])),
            НДСПредъявленКВычету: true,
          }
        : { ДатаВыставления: day(date) }),
      // Сумма счёта-фактуры — без НДС: так её пишет форма (живая rtl: 159 445,83 + НДС 31 889,17 = накладная 191 335).
      СуммаДокумента: money(Number(b["СуммаДокумента"] ?? 0) - vat),
      СуммаНДСДокумента: vat,
      Комментарий: input.comment,
      ДокументыОснования: [
        {
          LineNumber: "1",
          ДокументОснование: String(b["Ref_Key"]),
          ДокументОснование_Type: `StandardODATA.${spec.base}`,
        },
      ],
    }).filter(([, v]) => v !== undefined),
  );
  // Счёт-фактура на это основание уже есть — предупреждение, не отказ (исправление оформляют вторым документом).
  const notes: string[] = [];
  const { value: existing } = await conn.client.getCollection<ODataEntity>(
    `${spec.set}?$format=json&$select=Ref_Key,Number,ДокументыОснования&$filter=DeletionMark eq false and ` +
      `Контрагент_Key eq ${odataGuid(String(b["Контрагент_Key"]))}`,
  );
  const dup = existing.filter((d) =>
    ((d["ДокументыОснования"] as ODataEntity[] | undefined) ?? []).some(
      (r) => String(r["ДокументОснование"]).toLowerCase() === ref,
    ),
  );
  // Второй выданный на ту же накладную 1С не записывает («Не удалось записать», живая rtl): отказ до записи, а не
  // операция с неизвестным исходом.
  if (dup.length && kind === "issued")
    return fail(
      `На эту накладную уже есть счёт-фактура выданный: ${dup.map((d) => String(d["Number"])).join(", ")}; второй 1С ` +
        "не запишет. Исправление оформляют в 1С. Ничего не записано.",
    );
  if (dup.length)
    notes.push(
      `На эту накладную уже есть ${spec.label.toLowerCase()}: ${dup.map((d) => String(d["Number"])).join(", ")}. ` +
        "Проверьте, не задвоится ли он.",
    );
  notes.push(
    `${spec.label} на основании ${String(b["Number"])}: организация, контрагент, договор и суммы — из накладной; ` +
      "документ создаётся непроведённым — провести: write.document.post_document.",
  );
  return createCore(conn, spec.set, payload, confirm, notes);
}

export interface UnfAdvanceExpense {
  documentKind?: string | undefined;
  documentNumber?: string | undefined;
  documentDate?: string | undefined;
  content: string;
  amount: number;
  vatRate: string;
  nomenclatureRef?: string | undefined;
}

export interface UnfAdvanceInput {
  organization?: string | undefined;
  person: string;
  date?: string | undefined;
  purpose?: string | undefined;
  comment?: string | undefined;
  expenses: UnfAdvanceExpense[];
}

/** Авансовый отчёт Розницы: сотрудник (справочник «Сотрудники») и расходы — номенклатура-услуга в строке. */
export async function createUnfAdvanceReport(
  conn: Connection,
  input: UnfAdvanceInput,
  confirm: boolean,
): Promise<CallToolResult> {
  const missing = input.expenses.map((e, i) => (e.nomenclatureRef ? 0 : i + 1)).filter(Boolean);
  if (missing.length)
    return fail(
      `В Рознице строка расходов авансового отчёта — номенклатура-услуга: укажите nomenclatureRef в строках ` +
        `${missing.join(", ")} (read.catalog.list_items). Ничего не записано.`,
    );
  const org = (await resolveOrgRef(conn, input.organization)).toLowerCase();
  const person = await findCatalogObject(conn, "Catalog_Сотрудники", input.person.trim(), "Сотрудник", false);
  if (!person)
    return fail(`Сотрудник «${input.person}» не найден в справочнике «Сотрудники». Ничего не записано.`);
  const refs = [...new Set(input.expenses.map((e) => guid(e.nomenclatureRef!)))];
  const items = await readByRefs(conn, "Catalog_Номенклатура", refs, [
    "Ref_Key",
    "Description",
    "IsFolder",
    "DeletionMark",
    "ТипНоменклатуры",
    "ЕдиницаИзмерения_Key",
  ]);
  const bad = refs.filter((r) => {
    const i = items.get(r);
    return !i || i["IsFolder"] === true || i["DeletionMark"] === true || i["ТипНоменклатуры"] === "Запас";
  });
  if (bad.length)
    return fail(
      `Номенклатура не найдена, помечена на удаление, это группа или запас: ${bad.join(", ")}. Расходы авансового ` +
        "отчёта в Рознице — услуги; товары подотчётного лица коннектор пока не записывает. Ничего не записано.",
    );
  const vat = await vatRefs(
    conn,
    input.expenses.map((e) => e.vatRate),
  );
  const rows = input.expenses.map((e, i) => {
    const item = items.get(guid(e.nomenclatureRef!))!;
    const pct = RATE[e.vatRate]!.pct;
    const sum = money(e.amount);
    const unit = String(item["ЕдиницаИзмерения_Key"] ?? "");
    return Object.fromEntries(
      Object.entries({
        LineNumber: String(i + 1),
        Номенклатура_Key: String(item["Ref_Key"]),
        Количество: 1,
        Цена: sum,
        Сумма: sum,
        СтавкаНДС_Key: vat.get(e.vatRate),
        // Сумма включает НДС (шапка): налог — выделенная часть суммы по ставке.
        СуммаНДС: pct ? money((sum * pct) / (100 + pct)) : 0,
        Всего: sum,
        Содержание: e.content,
        ВидДокВходящий: e.documentKind,
        НомерВходящегоДокумента: e.documentNumber,
        ДатаВходящегоДокумента: e.documentDate ? `${e.documentDate.slice(0, 10)}T00:00:00` : undefined,
        ...(unit && unit !== EMPTY_REF
          ? {
              ЕдиницаИзмерения: unit,
              ЕдиницаИзмерения_Type: "StandardODATA.Catalog_КлассификаторЕдиницИзмерения",
            }
          : {}),
      }).filter(([, v]) => v !== undefined),
    );
  });
  const payload = Object.fromEntries(
    Object.entries({
      Date: await docDate(conn, input.date),
      Организация_Key: org,
      Сотрудник_Key: String(person["Ref_Key"]),
      СуммаВключаетНДС: true,
      НазначениеАванса: input.purpose,
      Комментарий: input.comment,
      Расходы: rows,
    }).filter(([, v]) => v !== undefined),
  );
  return createCore(conn, "Document_АвансовыйОтчет", payload, confirm, [
    `Авансовый отчёт сотрудника «${String(person["Description"])}». Хозяйственную операцию, валюту и сумму документа ` +
      "1С заполняет при записи; документ создаётся непроведённым — провести: write.document.post_document.",
  ]);
}

/**
 * Сверка после проведения: авансовый отчёт — долг подотчётника уменьшен на сумму документа (регистр «Расчёты с
 * подотчётниками», расход); счёт-фактура движений по складу и расчётам не делает — проверено состояние документа.
 */
export async function verifyUnfDocMovements(
  conn: Connection,
  entitySet: string,
  ref: string,
  post: boolean,
): Promise<Record<string, unknown> | undefined> {
  if (!UNF_DOC_SETS.has(entitySet) || !(await unfRetail(conn))) return undefined;
  if (entitySet !== "Document_АвансовыйОтчет")
    return {
      movementsNote: "Счёт-фактура движений по складу и расчётам не делает: проверено состояние документа.",
    };
  const id = guid(ref);
  const register = "AccumulationRegister_РасчетыСПодотчетниками";
  let rows: ODataEntity[] = [];
  try {
    const s = await conn.client.getEntity<ODataEntity>(
      `${register}(Recorder='${id}', Recorder_Type='StandardODATA.${entitySet}')?$format=json`,
    );
    rows = ((s["RecordSet"] as ODataEntity[] | undefined) ?? []).filter((r) => r["Active"] !== false);
  } catch (e) {
    if (!(e instanceof Error && /404|not_found|не найден/i.test(e.message))) throw e;
  }
  const mismatches: string[] = [];
  if (!post) {
    if (rows.length)
      mismatches.push(`после отмены проведения в ${register} осталось записей: ${rows.length}`);
  } else {
    const doc = await conn.client.getEntity<ODataEntity>(
      `${entitySet}(${odataGuid(id)})?$format=json&$select=СуммаДокумента`,
    );
    const cents = (n: unknown) => Math.round(Number(n ?? 0) * 100);
    const got = rows.reduce((s, r) => s + (r["RecordType"] === "Expense" ? 1 : -1) * cents(r["Сумма"]), 0);
    if (got !== cents(doc["СуммаДокумента"]))
      mismatches.push(
        `погашение долга подотчётника ${got / 100}, сумма документа ${String(doc["СуммаДокумента"])}`,
      );
  }
  const matched = !mismatches.length;
  return {
    movementsVerified: matched,
    movements: { register, found: rows.length, ...(matched ? {} : { mismatches }) },
    ...(matched
      ? {}
      : {
          verified: false,
          note: post
            ? "Документ проведён, но расчёты с подотчётником не совпали с суммой. Проверьте его в 1С."
            : "Проведение отменено, но движения документа остались. Проверьте его в 1С.",
        }),
  };
}
