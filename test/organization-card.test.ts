import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { findResponsiblePersons } from "../src/tools/organization.js";
import { callTool } from "./helpers/call-tool.js";

/** Карточка организации Бухгалтерии: реквизиты, счёт с банком, контакты и ответственные лица на сегодня. */
type Row = Record<string, unknown>;
const g = (p: string, n: number) => `${p.repeat(8)}-0000-4000-8000-${String(n).padStart(12, "0")}`;
const ORG = g("1", 1);
const [ACCOUNT, BANK, RUB, PHONE] = [g("2", 1), g("3", 1), g("4", 1), g("5", 1)];
const [OLD, NOW, NEXT, BOOK] = [g("6", 1), g("6", 2), g("6", 3), g("6", 4)];
const REGISTER = "InformationRegister_ОтветственныеЛицаОрганизаций";

const ООО: Row = {
  Ref_Key: ORG,
  Description: "Ромашка",
  НаименованиеПолное: 'ООО "Ромашка"',
  ЮридическоеФизическоеЛицо: "ЮридическоеЛицо",
  ИНН: "7700000000",
  КПП: "770001001",
  ДатаРегистрации: "0001-01-01T00:00:00",
  КодОКВЭД2: "62.01",
  ОсновнойБанковскийСчет_Key: ACCOUNT,
  КонтактнаяИнформация: [
    { Вид_Key: PHONE, Тип: "Телефон", Представление: "+7 000 000-00-00" },
    { Вид_Key: g("5", 9), Тип: "Адрес", Представление: "г. Тестовый" },
    { Вид_Key: PHONE, Тип: "Телефон", Представление: "" },
  ],
};
const officer = (kind: string, person: string, period: string): Row => ({
  Организация_Key: ORG,
  Period: `${period}T00:00:00`,
  ОтветственноеЛицо: kind,
  ФизическоеЛицо_Key: person,
});
const OFFICERS = [
  officer("Руководитель", NEXT, "2027-03-01"), // назначен, но ещё не вступил
  officer("Руководитель", NOW, "2026-05-01"),
  officer("ГлавныйБухгалтер", BOOK, "2025-01-01"),
  officer("Руководитель", OLD, "2024-01-01"),
];

const PERSONS = [
  [OLD, "Прежний"],
  [NOW, "Нынешний"],
  [NEXT, "Будущий"],
  [BOOK, "Бухгалтер"],
].map(([Ref_Key, Description]) => ({ Ref_Key, Description }));

async function card(org: Row, broken?: string) {
  const sets: Record<string, Row[]> = {
    Catalog_Организации: [org],
    Catalog_БанковскиеСчета: [
      {
        Ref_Key: ACCOUNT,
        НомерСчета: "40700000000000000001",
        Банк_Key: BANK,
        ВалютаДенежныхСредств_Key: RUB,
      },
    ],
    Catalog_Банки: [{ Ref_Key: BANK, Description: "Банк Тест", Code: "044000000" }],
    Catalog_Валюты: [{ Ref_Key: RUB, Description: "руб.", Code: "643" }],
    Catalog_ВидыКонтактнойИнформации: [{ Ref_Key: PHONE, Description: "Телефон организации" }],
  };
  const { result, violations } = await callTool("read.organization.get_organization_card", {}, (q) => {
    if (q.base === broken) throw new Error("сбой 1С");
    return sets[q.base];
  });
  expect(result.isError, result.content?.[0]?.text).toBeFalsy();
  expect(violations).toEqual([]);
  return result.structuredContent as Row;
}

beforeEach(() => void vi.useFakeTimers({ now: new Date("2027-01-02T12:00:00"), toFake: ["Date"] }));
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

describe("карточка организации: Бухгалтерия", () => {
  it("реквизиты, счёт с банком и валютой, контакты по видам; пустое не показано", async () => {
    const r = await card(ООО);
    expect(r).toMatchObject({
      name: "Ромашка",
      inn: "7700000000",
      okved: { code: "62.01" },
      bankAccount: {
        accountNumber: "40700000000000000001",
        bank: { name: "Банк Тест", bik: "044000000" },
        currency: { name: "руб.", code: "643" },
      },
      contacts: [
        { kind: "Телефон организации", value: "+7 000 000-00-00" },
        { kind: "Адрес", value: "г. Тестовый" },
      ],
    });
    expect(r).not.toHaveProperty("registrationDate");
  });

  it("регистр не опубликован — сказано, что сделать", async () => {
    const r = await card(ООО);
    expect(r).not.toHaveProperty("director");
    expect(String(r["notes"])).toContain("«Ответственные лица организаций» не опубликован");
  });

  it("предприниматель — сам себе директор", async () => {
    const r = await card({
      ...ООО,
      ЮридическоеФизическоеЛицо: "ФизическоеЛицо",
      ФамилияИП: "Тестов",
      ИмяИП: "Тест",
      ОтчествоИП: "",
    });
    expect(r["director"]).toEqual({ fullName: "Тестов Тест" });
  });

  it("счёт не прочитался — остальные реквизиты на месте, пропуск назван", async () => {
    const r = await card(ООО, "Catalog_БанковскиеСчета");
    expect(r["inn"]).toBe("7700000000");
    expect(r).not.toHaveProperty("bankAccount");
    expect(String(r["notes"])).toContain("Не удалось прочитать основной банковский счёт");
  });
});

/** Регистра нет ни в одной базе проверки: поля — по типовой конфигурации, чтение — с заглушкой вместо 1С. */
describe("ответственные лица из регистра", () => {
  const read = (fields: string[], rows: Row[]) =>
    findResponsiblePersons(
      {
        getMetadata: async () => ({
          entities: new Map([[REGISTER, { properties: fields.map((name) => ({ name })) }]]),
        }),
        available: async () => new Set([REGISTER, "Catalog_ФизическиеЛица"]),
        client: {
          getCollection: async (path: string) => ({
            value: path.startsWith(REGISTER) ? rows : PERSONS,
          }),
        },
      } as never,
      REGISTER,
      ORG,
      new Set([REGISTER, "Catalog_ФизическиеЛица"]),
      "2027-01-02",
    );

  it("директор — действующий сегодня: не прежний и не назначенный с будущей даты", async () => {
    const fields = ["Period", "Организация_Key", "ОтветственноеЛицо", "ФизическоеЛицо_Key"];
    expect(await read(fields, OFFICERS)).toEqual({
      director: { fullName: "Нынешний" },
      accountant: { fullName: "Бухгалтер" },
    });
  });

  it("незнакомое устройство регистра — заметка, а не догадка", async () => {
    expect(await read(["Period", "Организация_Key", "Должность"], OFFICERS)).toEqual({
      note: expect.stringContaining("структура не распознана"),
    });
  });
});
