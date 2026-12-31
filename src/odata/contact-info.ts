import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { fetchAll } from "./pagination.js";
import { cmp, odataGuid, odataString, or } from "./query.js";
import { requireEntity } from "./publication.js";
import { KI_KINDS } from "./refdata.js";
import { InputError } from "../errors.js";

/**
 * Контактная информация организаций и физлиц. Вид контакта — по предопределённому имени, а не по наименованию: оно одно
 * во всех базах, а название пользователи меняют. Строка собирается так, как её хранит 1С (живые УТ 11.5 и КА 2.6,
 * 26.12.2026): представление, «Значение» в JSON и поля поиска. Табличную часть 1С при записи заменяет целиком, поэтому
 * правка — слиянием по виду (mergeContacts).
 */

export type ContactType = "Телефон" | "АдресЭлектроннойПочты" | "Адрес";
export interface ContactSlot {
  predefined: string;
  /** То же предопределённое имя в другой конфигурации. */
  alias?: string;
  type: ContactType;
  label: string;
}

export const ORGANIZATION_CONTACTS = {
  phone: { predefined: "ТелефонОрганизации", type: "Телефон", label: "Телефон" },
  email: { predefined: "EmailОрганизации", type: "АдресЭлектроннойПочты", label: "Электронная почта" },
  legalAddress: { predefined: "ЮрАдресОрганизации", type: "Адрес", label: "Юридический адрес" },
  actualAddress: { predefined: "ФактАдресОрганизации", type: "Адрес", label: "Фактический адрес" },
  postalAddress: { predefined: "ПочтовыйАдресОрганизации", type: "Адрес", label: "Почтовый адрес" },
} as const satisfies Record<string, ContactSlot>;

export const PERSON_CONTACTS = {
  phone: { predefined: "ТелефонМобильныйФизическиеЛица", type: "Телефон", label: "Мобильный телефон" },
  // УТ и КА — «EMail», Розница — «Email» (живые базы, 26.12.2026).
  email: {
    predefined: "EMailФизическиеЛица",
    alias: "EmailФизическиеЛица",
    type: "АдресЭлектроннойПочты",
    label: "Электронная почта",
  },
  registrationAddress: {
    predefined: "АдресПоПропискеФизическиеЛица",
    type: "Адрес",
    label: "Адрес по прописке",
  },
  residenceAddress: {
    predefined: "АдресМестаПроживанияФизическиеЛица",
    type: "Адрес",
    label: "Адрес места проживания",
  },
} as const satisfies Record<string, ContactSlot>;

type Row = Record<string, unknown>;

const names = (slot: ContactSlot): string[] => [slot.predefined, ...(slot.alias ? [slot.alias] : [])];

function phoneRow(text: string): Row {
  const d = text.replace(/\D/g, "");
  // Код города — первые три цифры: у мобильных верно всегда, у городских — как получится, представление всё равно целое.
  const ru = /^[78]\d{10}$/.test(d) ? d.slice(1) : undefined;
  return {
    НомерТелефона: ru ? `7${ru}` : d,
    ...(ru ? { НомерТелефонаБезКодов: ru.slice(3) } : {}),
    Значение: JSON.stringify({
      version: 4,
      value: text,
      type: "Телефон",
      ...(ru ? { countryCode: "7", areaCode: ru.slice(0, 3), number: ru.slice(3) } : { number: d }),
    }),
  };
}

/** Адрес свободной строкой: по классификатору его раскладывает 1С, если открыть и подтвердить. */
export const freeAddress = (text: string): Row => ({
  Страна: "РОССИЯ",
  Значение: JSON.stringify({
    version: 4,
    value: text,
    type: "Адрес",
    country: "РОССИЯ",
    addressType: "ВСвободнойФорме",
    countryCode: "643",
  }),
});

function valueOf(type: ContactType, text: string): Row {
  if (type === "Телефон") return phoneRow(text);
  if (type === "АдресЭлектроннойПочты")
    return {
      АдресЭП: text,
      ДоменноеИмяСервера: text.split("@")[1] ?? "",
      Значение: JSON.stringify({ version: 4, value: text, type }),
    };
  return freeAddress(text);
}

function check(slot: ContactSlot, text: string): string | undefined {
  if (slot.type === "АдресЭлектроннойПочты" && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(text))
    return `${slot.label} «${text}»: это не адрес почты`;
  if (slot.type === "Телефон" && text.replace(/\D/g, "").length < 5)
    return `${slot.label} «${text}»: в номере меньше пяти цифр`;
  return undefined;
}

/** Строки контактов для табличной части объекта set. Вида нет в базе — отказ, а не молчаливый пропуск. */
export async function contactRows<K extends string>(
  conn: Connection,
  set: string,
  slots: Readonly<Record<K, ContactSlot>>,
  given: Partial<Record<NoInfer<K>, string | undefined>>,
): Promise<Row[]> {
  const wanted = (Object.keys(slots) as K[]).flatMap((k) => {
    const text = given[k]?.trim();
    return text ? [{ slot: slots[k], text }] : [];
  });
  if (!wanted.length) return [];
  const bad = wanted.flatMap(({ slot, text }) => check(slot, text) ?? []);
  if (bad.length) throw new InputError(`${bad.join("; ")}. Ничего не записано.`);
  const kindSet = await requireEntity(conn, KI_KINDS, "Справочник «Виды контактной информации»");
  const { rows } = await fetchAll<ODataEntity>(
    conn.client,
    kindSet,
    {
      filter: or(
        ...wanted.flatMap((w) => names(w.slot)).map((n) => cmp("PredefinedDataName", "eq", odataString(n))),
      ),
      select: ["Ref_Key", "PredefinedDataName"],
    },
    50,
    50,
  );
  const refs = new Map(rows.map((r) => [String(r["PredefinedDataName"]), String(r["Ref_Key"])]));
  const refOf = (slot: ContactSlot) => names(slot).flatMap((n) => refs.get(n) ?? [])[0];
  const missing = wanted.filter((w) => !refOf(w.slot)).map((w) => `«${w.slot.label}»`);
  if (missing.length)
    throw new InputError(
      `В справочнике «Виды контактной информации» этой базы нет видов: ${missing.join(", ")}. Ничего не записано.`,
    );
  const part = (await conn.getMetadata()).entities.get(`${set}_КонтактнаяИнформация`);
  const has = new Set(part?.properties.map((p) => p.name));
  return wanted.map(({ slot, text }, i) => {
    const kind = refOf(slot)!;
    const row: Row = {
      LineNumber: i + 1,
      Тип: slot.type,
      Вид_Key: kind,
      ВидДляСписка_Key: kind,
      Представление: text,
      ...valueOf(slot.type, text),
    };
    return has.size ? Object.fromEntries(Object.entries(row).filter(([k]) => has.has(k))) : row;
  });
}

/** Контакты, которых в прочитанной карточке нет или они другие: сверка по виду и представлению. */
export function lostContacts(stored: ODataEntity, sent: readonly Row[]): string[] {
  const id = (r: Row) => `${String(r["Вид_Key"]).toLowerCase()} ${String(r["Представление"]).trim()}`;
  const found = new Set(((stored["КонтактнаяИнформация"] as Row[] | undefined) ?? []).map(id));
  return sent.filter((r) => !found.has(id(r))).map((r) => String(r["Представление"]));
}

export async function unsavedContacts(
  conn: Connection,
  set: string,
  ref: string,
  sent: readonly Row[],
): Promise<string[]> {
  return lostContacts(
    await conn.client.getEntity<ODataEntity>(`${set}(${odataGuid(ref)})?$format=json`),
    sent,
  );
}

/** Ответ правки с итогом сверки контактов: общая правка табличные части не перечитывает. */
export async function withContactsCheck(
  conn: Connection,
  set: string,
  ref: string,
  sent: readonly Row[],
  result: Row,
): Promise<Row> {
  const lost = await unsavedContacts(conn, set, ref, sent);
  if (lost.length)
    throw new InputError(
      `1С приняла изменение, но контакты сохранила не все: нет ${lost.map((v) => `«${v}»`).join(", ")}. Остальное записано, ` +
        "проверьте карточку в 1С.",
    );
  const { readbackNote: _tables, ...rest } = result;
  return { ...rest, verified: true };
}

/** Прежние строки с новыми вместо строк тех же видов; остальные контакты остаются как есть. */
export function mergeContacts(existing: readonly Row[], added: readonly Row[]): Row[] {
  const kind = (r: Row) => String(r["Вид_Key"]).toLowerCase();
  const replaced = new Set(added.map(kind));
  return [...existing.filter((r) => !replaced.has(kind(r))), ...added].map((r, i) => ({
    ...r,
    LineNumber: i + 1,
  }));
}
