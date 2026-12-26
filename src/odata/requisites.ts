/**
 * Контрольные разряды и формат реквизитов РФ — до записи: опечатка в ИНН или счёте в 1С проходит молча, а находится
 * в платёжке или в отчётности. Функции возвращают причину отказа с названием поля или undefined.
 *
 * Отказывают только инструменты организаций, физлиц и счетов: у контрагентов запись с неверным ИНН раньше
 * проходила, и отказ там сломал бы работающие интеграции (совместимость 1.x).
 */

const digits = (s: string): number[] => [...s].map(Number);
const weighted = (d: readonly number[], w: readonly number[]): number =>
  w.reduce((sum, k, i) => sum + k * d[i]!, 0);
const zeros = (s: string): boolean => /^0+$/.test(s);

const INN10 = [2, 4, 10, 3, 5, 9, 4, 6, 8];
const INN11 = [7, 2, 4, 10, 3, 5, 9, 4, 6, 8];
const INN12 = [3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8];

/** ИНН: 10 цифр у юрлица, 12 у физлица и ИП. */
export function innError(inn: string, length: 10 | 12): string | undefined {
  const whose = length === 10 ? "юрлица" : "физлица и ИП";
  if (!new RegExp(`^\\d{${length}}$`).test(inn)) return `ИНН «${inn}»: у ${whose} ${length} цифр`;
  const d = digits(inn);
  const check = (w: readonly number[]) => (weighted(d, w) % 11) % 10;
  const right = length === 10 ? check(INN10) === d[9] : check(INN11) === d[10] && check(INN12) === d[11];
  return right && !zeros(inn) ? undefined : `ИНН «${inn}»: не сходится контрольный разряд, проверьте цифры`;
}

/** ОГРН (13 цифр) или ОГРНИП (15 цифр). */
export function ogrnError(ogrn: string, length: 13 | 15): string | undefined {
  const label = length === 13 ? "ОГРН" : "ОГРНИП";
  if (!new RegExp(`^\\d{${length}}$`).test(ogrn)) return `${label} «${ogrn}»: нужно ${length} цифр`;
  const rest = Number((BigInt(ogrn.slice(0, -1)) % BigInt(length - 2)) % 10n);
  return rest === Number(ogrn.at(-1)) && !zeros(ogrn)
    ? undefined
    : `${label} «${ogrn}»: не сходится контрольный разряд, проверьте цифры`;
}

/** СНИЛС в виде 1С «000-000-000 00»; undefined — цифр не 11. */
export function snilsFormat(snils: string): string | undefined {
  const d = snils.replace(/[\s-]/g, "");
  return /^\d{11}$/.test(d) ? `${d.slice(0, 3)}-${d.slice(3, 6)}-${d.slice(6, 9)} ${d.slice(9)}` : undefined;
}

export function snilsError(snils: string): string | undefined {
  const text = snilsFormat(snils);
  if (!text) return `СНИЛС «${snils}»: нужно 11 цифр`;
  const d = text.replace(/\D/g, "");
  // Номера до 001-001-998 выданы без контрольного числа.
  if (Number(d.slice(0, 9)) <= 1_001_998 && !zeros(d.slice(0, 9))) return undefined;
  const sum = weighted(digits(d), [9, 8, 7, 6, 5, 4, 3, 2, 1]) % 101;
  return (sum === 100 ? 0 : sum) === Number(d.slice(9)) && !zeros(d)
    ? undefined
    : `СНИЛС «${snils}»: не сходится контрольное число, проверьте цифры`;
}

const KEY = Array.from({ length: 23 }, (_, i) => [7, 1, 3][i % 3]!);
const keyFits = (prefix: string, account: string): boolean =>
  weighted(digits(prefix + account), KEY) % 10 === 0;

/** Участник расчётов без корреспондентского счёта — РКЦ, ГРКЦ: ключ считается по другим цифрам БИК. */
const byBranch = (bik: string): boolean => /00[012]$/.test(bik);

/**
 * Ключ проверяется только у банков (БИК на 04). У казначейства и Банка России правило другое, и ложный отказ там не
 * обойти: проверяется лишь формат, а инструмент говорит, что ключ не проверен.
 */
export const keyChecked = (bik: string): boolean => bik.startsWith("04");

export const bikError = (bik: string): string | undefined =>
  /^\d{9}$/.test(bik) && !zeros(bik) ? undefined : `БИК «${bik}»: нужно 9 цифр`;

/** Ключ счёта с БИК. Сошедшийся ключ не доказывает, что БИК верен: одному счёту подходят БИК многих банков. */
export function accountError(account: string, bik: string): string | undefined {
  if (!/^\d{20}$/.test(account)) return `Номер счёта «${account}»: нужно 20 цифр`;
  if (!keyChecked(bik)) return undefined;
  const prefix = byBranch(bik) ? `0${bik.slice(4, 6)}` : bik.slice(-3);
  return keyFits(prefix, account)
    ? undefined
    : `Номер счёта «${account}»: ключ не сходится с БИК ${bik}, проверьте номер счёта и БИК`;
}

/** Корреспондентский счёт банка: ключ — всегда по 5-й и 6-й цифрам БИК. */
export function corrAccountError(account: string, bik: string): string | undefined {
  if (!/^\d{20}$/.test(account)) return `Корреспондентский счёт «${account}»: нужно 20 цифр`;
  return !keyChecked(bik) || keyFits(`0${bik.slice(4, 6)}`, account)
    ? undefined
    : `Корреспондентский счёт «${account}»: ключ не сходится с БИК ${bik}`;
}

/** Реквизиты без контрольного разряда: только формат. */
const FORMATS = {
  kpp: [/^\d{4}[\dA-Z]{2}\d{3}$/, "КПП", "9 знаков"],
  taxAuthority: [/^\d{4}$/, "Код налоговой", "4 цифры"],
  oktmo: [/^(\d{8}|\d{11})$/, "ОКТМО", "8 или 11 цифр"],
  okato: [/^\d{2,11}$/, "ОКАТО", "от 2 до 11 цифр"],
  okpo: [/^(\d{8}|\d{10}|\d{14})$/, "ОКПО", "8, 10 или 14 цифр"],
  okopf: [/^\d{5}$/, "ОКОПФ", "5 цифр"],
  okfs: [/^\d{2}$/, "ОКФС", "2 цифры"],
  okved: [/^\d{2}(\.\d{1,2}(\.\d{1,2})?)?$/, "ОКВЭД", "код вида «62.01»"],
} as const;

export function formatError(kind: keyof typeof FORMATS, value: string): string | undefined {
  const [re, label, need] = FORMATS[kind];
  return re.test(value) && !zeros(value) ? undefined : `${label} «${value}»: нужно ${need}`;
}
