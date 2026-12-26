/**
 * Вымышленные реквизиты с верными контрольными разрядами: код региона 98 не существует, поэтому настоящего владельца
 * у таких ИНН и ОГРН нет. Разряды считаются здесь своим кодом, а не тем, который проверяется.
 */
const sum = (d: string, w: number[]) => w.reduce((s, k, i) => s + k * Number(d[i]), 0);
const pad = (n: number, len: number) => String(n).padStart(len, "0");

export function inn10(n: number): string {
  const d = `98${pad(n, 7)}`;
  return d + ((sum(d, [2, 4, 10, 3, 5, 9, 4, 6, 8]) % 11) % 10);
}
export function inn12(n: number): string {
  let d = `98${pad(n, 8)}`;
  d += (sum(d, [7, 2, 4, 10, 3, 5, 9, 4, 6, 8]) % 11) % 10;
  return d + ((sum(d, [3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8]) % 11) % 10);
}
export function ogrn(n: number, length: 13 | 15 = 13): string {
  const d = `${length === 13 ? 1 : 3}2698${pad(n, length - 6)}`;
  return d + String((BigInt(d) % BigInt(length - 2)) % 10n);
}
export function snils(n: number): string {
  const d = `98${pad(n, 7)}`;
  const s = sum(d, [9, 8, 7, 6, 5, 4, 3, 2, 1]) % 101;
  return d + pad(s === 100 ? 0 : s, 2);
}
/** Счёт с ключом под БИК: ключ — девятая цифра. */
export function account(n: number, bik: string): string {
  const prefix = /00[012]$/.test(bik) || bik.startsWith("01") ? `0${bik.slice(4, 6)}` : bik.slice(-3);
  for (let k = 0; k < 10; k++) {
    const a = `40702810${k}${pad(n, 11)}`;
    if ([...(prefix + a)].reduce((s, x, i) => s + Number(x) * [7, 1, 3][i % 3]!, 0) % 10 === 0) return a;
  }
  throw new Error("ключ не подобран");
}
