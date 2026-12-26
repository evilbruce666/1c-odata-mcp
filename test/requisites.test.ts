import { describe, expect, it } from "vitest";
import {
  accountError,
  bikError,
  corrAccountError,
  formatError,
  innError,
  ogrnError,
  snilsError,
  snilsFormat,
} from "../src/odata/requisites.js";
import { account, inn10, inn12, ogrn, snils } from "./helpers/requisites.js";

const N = [1, 7, 42, 999, 12345, 654321];
/** Реквизит с одной изменённой цифрой: каждая позиция. */
const typos = (s: string) =>
  [...s].map((c, i) => s.slice(0, i) + String((Number(c) + 1) % 10) + s.slice(i + 1));

describe("контрольные разряды", () => {
  it.each([
    ["ИНН юрлица", (n: number) => inn10(n), (s: string) => innError(s, 10)],
    ["ИНН физлица", (n: number) => inn12(n), (s: string) => innError(s, 12)],
    ["ОГРН", (n: number) => ogrn(n), (s: string) => ogrnError(s, 13)],
    ["ОГРНИП", (n: number) => ogrn(n, 15), (s: string) => ogrnError(s, 15)],
    ["СНИЛС", snils, snilsError],
  ] as const)("%s: верный проходит, опечатку почти всегда видно", (label, make, error) => {
    let missed = 0;
    let total = 0;
    for (const n of N) {
      expect(error(make(n)), make(n)).toBeUndefined();
      for (const t of typos(make(n))) {
        total++;
        if (!error(t)) missed++;
        else expect(error(t)).toContain(label.split(" ")[0]);
      }
    }
    // Остаток «10 → 0» и «100 → 0» делает немногие опечатки неразличимыми: таков сам алгоритм.
    expect(missed / total).toBeLessThan(0.1);
  });

  it("длина, буквы и сплошные нули — отказ", () => {
    expect(innError("0000000000", 10)).toContain("контрольный разряд");
    expect(innError(inn12(1), 10)).toContain("10 цифр");
    expect(innError("98000000AB", 10)).toContain("10 цифр");
    expect(ogrnError(ogrn(1), 15)).toContain("15 цифр");
    expect(snilsError("123")).toContain("11 цифр");
  });

  it("СНИЛС: формат 1С, старые номера без контрольного числа проходят", () => {
    const s = snils(42);
    expect(snilsFormat(s)).toMatch(/^\d{3}-\d{3}-\d{3} \d{2}$/);
    expect(snilsError(snilsFormat(s)!)).toBeUndefined();
    expect(snilsError("001-001-998 77")).toBeUndefined();
    expect(snilsError("001-001-999 77")).toContain("контрольное число");
  });

  it("ключ счёта: банк — по последним цифрам БИК, РКЦ — по пятой и шестой", () => {
    for (const bik of ["049876543", "049876001"]) {
      const a = account(5, bik);
      expect(accountError(a, bik), bik).toBeUndefined();
      for (const t of typos(a)) expect(accountError(t, bik), t).toContain("ключ не сходится");
    }
    // Одному счёту подходят БИК с тем же вкладом в сумму: ключ не доказывает, что БИК верен.
    const a = account(5, "049876543");
    const fits = Array.from({ length: 900 }, (_, i) => `049876${i + 100}`).filter((b) => !accountError(a, b));
    expect(fits.length).toBeGreaterThan(50);
    expect(accountError("123", "049876543")).toContain("20 цифр");
  });

  // Ревью 26.12: счета казначейства с верным ключом отвергались, а обхода в инструменте не было.
  it("казначейство и Банк России: ключ не проверяется, формат — да", () => {
    for (const bik of ["019876543", "009876543"]) {
      expect(accountError("03100000000000000001", bik), bik).toBeUndefined();
      expect(corrAccountError("40102000000000000001", bik), bik).toBeUndefined();
      expect(accountError("0310", bik)).toContain("20 цифр");
    }
  });

  it("корреспондентский счёт и БИК", () => {
    const corr = account(5, "049876001").replace(/^40702/, "40702");
    expect(corrAccountError(corr, "049876543")).toBeUndefined();
    expect(corrAccountError(typos(corr)[10]!, "049876543")).toContain("ключ не сходится");
    expect(bikError("04987654")).toContain("9 цифр");
    expect(bikError("000000000")).toContain("9 цифр");
  });

  it("реквизиты без контрольного разряда — по формату", () => {
    expect(formatError("kpp", "980001001")).toBeUndefined();
    expect(formatError("kpp", "9800AB001")).toBeUndefined();
    expect(formatError("kpp", "98000100")).toContain("КПП");
    expect(formatError("oktmo", "99000001")).toBeUndefined();
    expect(formatError("oktmo", "990000011")).toContain("ОКТМО");
    expect(formatError("okved", "62.01.1")).toBeUndefined();
    expect(formatError("okved", "IT")).toContain("ОКВЭД");
    expect(formatError("taxAuthority", "98")).toContain("4 цифры");
  });
});
