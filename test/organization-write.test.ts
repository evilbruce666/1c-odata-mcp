import { afterEach, describe, expect, it, vi } from "vitest";
import { registrationRef } from "../src/tools/organization-write.js";
import { EMPTY, g, mini1C, type Row } from "./helpers/mini-1c.js";
import { account, inn10, inn12, ogrn, snils } from "./helpers/requisites.js";

/**
 * Своя организация от чистой базы до карточки: физлицо → организация с регистрацией → счёт → директор. Поддельная 1С
 * помнит записанное и проверяет поля по снимкам схем КА 2.6 и УТ 11; обрывы и отказы 1С подставляются на нужный запрос.
 */
afterEach(() => vi.unstubAllGlobals());

const ORGS = "Catalog_Организации";
const REGS = "Catalog_РегистрацииВНалоговомОргане";
const ACCOUNTS = "Catalog_БанковскиеСчетаОрганизаций";
const OFFICERS = "Catalog_ОтветственныеЛицаОрганизаций";
const PERSONS = "Catalog_ФизическиеЛица";
const O = "write.organization.";
const C = "write.catalog.";
const CARD = "read.organization.get_organization_card";
const BIK = "049876543";
const KINDS = [
  "ТелефонОрганизации",
  "EmailОрганизации",
  "ЮрАдресОрганизации",
  "ФактАдресОрганизации",
  "ПочтовыйАдресОрганизации",
  "ТелефонМобильныйФизическиеЛица",
  "EMailФизическиеЛица",
  "АдресПоПропискеФизическиеЛица",
  "АдресМестаПроживанияФизическиеЛица",
];

function base(schema: "ka26" | "ut11" = "ka26", banks = true) {
  const db: Record<string, Row[]> = {
    [ORGS]: [
      {
        Ref_Key: g("0", 1),
        Description: "Управленческая организация",
        Predefined: true,
        ИНН: "",
        ЮрФизЛицо: "ЮрЛицо",
        DeletionMark: false,
        КонтактнаяИнформация: [],
      },
    ],
    [REGS]: [],
    [ACCOUNTS]: [],
    [OFFICERS]: [],
    [PERSONS]: [],
    Catalog_Валюты: [{ Ref_Key: g("a", 1), Code: "643", Description: "руб.", DeletionMark: false }],
    Catalog_СтраныМира: [
      { Ref_Key: g("a", 2), Code: "643", Description: "РОССИЯ", DeletionMark: false, IsFolder: false },
    ],
    Catalog_КлассификаторБанков: banks
      ? [{ Ref_Key: g("b", 1), Code: BIK, Description: "ТЕСТ БАНК", IsFolder: false, DeletionMark: false }]
      : [],
    Catalog_ВидыКонтактнойИнформации: KINDS.map((k, i) => ({
      Ref_Key: g("c", i),
      PredefinedDataName: k,
      Description: k,
    })),
  };
  const m = mini1C(schema, db);
  /** Сбой на запросе записи: lost — 1С записала, ответ пропал; иначе запрос не дошёл. */
  let fault: { match: (method: string, set: string) => boolean; lost: boolean; reply?: Response } | undefined;
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
    const method = init?.method ?? "GET";
    const set = /^[^(?/]+/.exec(decodeURIComponent(String(input)).replace(/^.*?standard\.odata\//, ""))![0];
    if (method !== "GET" && fault?.match(method, set)) {
      const f = fault;
      fault = undefined;
      if (f.reply) return f.reply;
      if (f.lost) await inner(input, init);
      throw new TypeError("обрыв связи");
    }
    return inner(input, init);
  });
  return { ...m, fail: (f: NonNullable<typeof fault>) => (fault = f) };
}
type Base = ReturnType<typeof base>;

const LEGAL = {
  type: "legal",
  name: "ТЕСТ ООО",
  inn: inn10(1),
  kpp: "980001001",
  ogrn: ogrn(1),
  registrationDate: "2026-01-15",
  taxAuthority: "9800",
  taxAuthorityName: "ИФНС ТЕСТ",
  taxRegistrationDate: "2026-01-16",
  oktmo: "99000001",
  okved: "62.01",
  phone: "+7 (900) 000-00-01",
  email: "org@example.com",
  legalAddress: "000000, г. Тестовый, ул. Проверочная, д. 1",
};
const person = async (m: Base, fullName = "Тестов Тест Тестович", extra: Row = {}) =>
  String((await m.run(`${C}create_person`, { fullName, ...extra })).sc["ref"]);
const organization = async (m: Base, args: Row = LEGAL) => {
  const r = await m.run(`${O}create_organization`, args);
  expect(r.isError, r.text).toBe(false);
  return String(r.sc["ref"]);
};

describe.each(["ka26", "ut11"] as const)("весь путь на схеме %s", (schema) => {
  it("юрлицо: физлицо → организация → счёт → директор, карточка показывает всё", async () => {
    const m = base(schema);
    const director = await person(m);
    const org = await organization(m);
    const number = account(1, BIK);
    const acc = await m.run(`${O}create_bank_account`, {
      organization: org,
      accountNumber: number,
      bik: BIK,
      makeMain: true,
    });
    expect(acc.sc["setAsMain"]).toBe(true);
    const officer = await m.run(`${O}set_responsible_person`, {
      organization: org,
      role: "director",
      personRef: director,
      position: "Генеральный директор",
      from: "2026-02-01",
    });
    expect(officer.isError, officer.text).toBe(false);

    const card = (await m.call(CARD, { organization: org })).sc;
    expect(card).toMatchObject({
      name: "ТЕСТ ООО",
      inn: LEGAL.inn,
      kpp: LEGAL.kpp,
      ogrn: LEGAL.ogrn,
      registrationDate: "2026-01-15",
      okved: { code: "62.01" },
      taxAuthority: { code: "9800", name: "ИФНС ТЕСТ" },
      taxRegistration: { kpp: LEGAL.kpp, oktmo: "99000001", registeredOn: "2026-01-16" },
      bankAccount: { accountNumber: number, bank: { bik: BIK, name: "ТЕСТ БАНК" } },
      bankAccounts: [{ accountNumber: number, main: true }],
      director: { fullName: "Тестов Тест Тестович" },
      responsiblePersons: [{ role: "Руководитель", position: "Генеральный директор", from: "2026-02-01" }],
    });
    expect((card["contacts"] as Row[]).map((c) => c["value"]).sort()).toEqual(
      [LEGAL.phone, LEGAL.email, LEGAL.legalAddress].sort(),
    );
    const saved = m.db[ORGS]!.find((o) => o["Ref_Key"] === org)!;
    expect(saved["ГоловнаяОрганизация_Key"]).toBe(org);
    expect(saved["РегистрацияВНалоговомОргане_Key"]).toBe(m.db[REGS]![0]!["Ref_Key"]);
    expect(m.fake.violations).toEqual([]);
  });

  it("ИП: ссылка на физлицо, директор — сам предприниматель", async () => {
    const m = base(schema);
    const ip = await person(m, "Предпринимателев Тест Тестович", { inn: inn12(2) });
    const org = await organization(m, {
      type: "entrepreneur",
      name: "ИП Предпринимателев",
      inn: inn12(2),
      ogrn: ogrn(2, 15),
      personRef: ip,
      taxAuthority: "9800",
      oktmo: "99000001",
    });
    const saved = m.db[ORGS]!.find((o) => o["Ref_Key"] === org)!;
    expect(saved).toMatchObject({
      ЮрФизЛицо: "ИндивидуальныйПредприниматель",
      ЮридическоеФизическоеЛицо: "ФизическоеЛицо",
      ИндивидуальныйПредприниматель_Key: ip,
    });
    expect((await m.call(CARD, { organization: org })).sc).toMatchObject({
      legalType: "ФизическоеЛицо",
      director: { fullName: "Предпринимателев Тест Тестович" },
      taxRegistration: { oktmo: "99000001" },
    });
    expect(m.fake.violations).toEqual([]);
  });
});

describe("создание организации", () => {
  it("предпросмотр ничего не пишет, показывает регистрацию и говорит о настройке «Несколько организаций»", async () => {
    const m = base();
    const r = await m.call(`${O}create_organization`, LEGAL);
    expect(r.sc["dryRun"]).toBe(true);
    expect(r.sc["willAlsoCreate"]).toMatchObject({ [REGS]: { Code: "9800", КодПоОКТМО: "99000001" } });
    expect(r.notes).toContain("Несколько организаций");
    expect(m.writes).toEqual([]);
  });

  it("дубль ИНН — отказ со ссылкой; помеченная на удаление не мешает", async () => {
    const m = base();
    const org = await organization(m);
    const twin = await m.call(`${O}create_organization`, { ...LEGAL, name: "ДРУГАЯ" });
    expect(twin.isError).toBe(true);
    expect(twin.text).toContain(org);
    m.db[ORGS]!.find((o) => o["Ref_Key"] === org)!["DeletionMark"] = true;
    expect((await m.call(`${O}create_organization`, { ...LEGAL, name: "ДРУГАЯ" })).isError).toBe(false);
  });

  it.each([
    [{ inn: "9800000010" }, "ИНН"],
    [{ inn: inn12(1) }, "10 цифр"],
    [{ ogrn: "1269800000000" }, "ОГРН"],
    [{ kpp: "123" }, "КПП"],
    [{ oktmo: "1" }, "ОКТМО"],
    [{ email: "не почта" }, "это не адрес почты"],
    [{ type: "entrepreneur", inn: inn12(1), kpp: "", ogrn: "" }, "personRef"],
  ])("неверный реквизит %j — отказ в предпросмотре с названием поля", async (change, label) => {
    const m = base();
    const r = await m.call(`${O}create_organization`, { ...LEGAL, ...change });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(label);
    expect(m.writes).toEqual([]);
  });

  it("у ИП ИНН должен совпадать с физлицом, КПП не бывает", async () => {
    const m = base();
    const ref = await person(m, "Тестов Тест", { inn: inn12(5) });
    const args = { type: "entrepreneur", name: "ИП", personRef: ref };
    expect((await m.call(`${O}create_organization`, { ...args, inn: inn12(6) })).text).toContain(
      "не совпадает",
    );
    expect(
      (await m.call(`${O}create_organization`, { ...args, inn: inn12(5), kpp: "980001001" })).text,
    ).toContain("КПП");
  });

  it.each([
    ["регистрация не дошла", (x: string, s: string) => x === "POST" && s === REGS, false],
    ["ответ на регистрацию потерян", (x: string, s: string) => x === "POST" && s === REGS, true],
    ["ссылка на регистрацию не дошла", (x: string, s: string) => x === "PATCH" && s === ORGS, false],
    ["ответ на организацию потерян", (x: string, s: string) => x === "POST" && s === ORGS, true],
    ["организация не дошла", (x: string, s: string) => x === "POST" && s === ORGS, false],
  ])("%s: повтор с тем же operationId доводит до конца без дублей", async (_label, match, lost) => {
    const m = base();
    const p = await m.call(`${O}create_organization`, LEGAL);
    const confirm = { ...LEGAL, confirm: true, operationId: p.sc["operationId"] };
    m.fail({ match, lost });
    const broken = await m.call(`${O}create_organization`, confirm);
    expect(broken.isError).toBe(true);
    const done = await m.call(`${O}create_organization`, confirm);
    expect(done.isError, done.text).toBe(false);
    const orgs = m.db[ORGS]!.filter((o) => o["ИНН"] === LEGAL.inn);
    expect(orgs).toHaveLength(1);
    expect(m.db[REGS]).toHaveLength(1);
    expect(orgs[0]!["РегистрацияВНалоговомОргане_Key"]).toBe(registrationRef(String(orgs[0]!["Ref_Key"])));
    expect(done.sc["ref"]).toBe(orgs[0]!["Ref_Key"]);
  });

  it("обрыв между записями: ответ называет, что записано и что нет, а статус операции зовёт повторить", async () => {
    const m = base();
    const p = await m.call(`${O}create_organization`, LEGAL);
    const confirm = { ...LEGAL, confirm: true, operationId: p.sc["operationId"] };
    m.fail({ match: (x, s) => x === "POST" && s === REGS, lost: false });
    const broken = await m.call(`${O}create_organization`, confirm);
    expect(broken.text).toContain("Записано: организация");
    expect(broken.text).toContain("Не подтверждено: регистрация в налоговой");

    const n = base();
    const q = await n.call(`${O}create_organization`, LEGAL);
    n.fail({ match: (x, s) => x === "POST" && s === ORGS, lost: true });
    await n.call(`${O}create_organization`, { ...LEGAL, confirm: true, operationId: q.sc["operationId"] });
    const status = await n.call("write.operation.status", { operationId: q.sc["operationId"] });
    expect(status.sc["status"]).toBe("found_reconciled");
    expect(String(status.sc["note"])).toContain("повторите подтверждение");
  });

  it("нет прав: отказ называет объект и право, ничего не записано", async () => {
    const m = base();
    const p = await m.call(`${O}create_organization`, LEGAL);
    m.fail({
      match: (x, s) => x === "POST" && s === ORGS,
      lost: false,
      reply: new Response(
        JSON.stringify({ "odata.error": { message: { value: "Нарушение прав доступа!" } } }),
        { status: 500, headers: { "Content-Type": "application/json" } },
      ),
    });
    const r = await m.call(`${O}create_organization`, {
      ...LEGAL,
      confirm: true,
      operationId: p.sc["operationId"],
    });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Организации");
    expect(r.text).toMatch(/прав/i);
    expect(m.db[REGS]).toEqual([]);
  });
});

describe("правка организации", () => {
  it("новая почта не теряет остальных контактов, в том числе заведённых в 1С", async () => {
    const m = base();
    const org = await organization(m);
    const saved = m.db[ORGS]!.find((o) => o["Ref_Key"] === org)!;
    const fax = { LineNumber: 9, Тип: "Факс", Вид_Key: g("d", 1), Представление: "факс из 1С" };
    (saved["КонтактнаяИнформация"] as Row[]).push(fax);
    const r = await m.run(`${O}update_organization`, { organization: org, email: "new@example.com" });
    expect(r.sc["verified"]).toBe(true);
    expect((saved["КонтактнаяИнформация"] as Row[]).map((k) => k["Представление"]).sort()).toEqual(
      ["new@example.com", "факс из 1С", LEGAL.phone, LEGAL.legalAddress].sort(),
    );
  });

  it("1С не сохранила контакт — отказ с его значением, а не успех", async () => {
    const m = base();
    const org = await organization(m);
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
      const body = init?.method === "PATCH" ? (JSON.parse(String(init.body)) as Row) : undefined;
      if (body) delete body["КонтактнаяИнформация"];
      return inner(input, body ? { ...init, body: JSON.stringify(body) } : init);
    });
    const r = await m.run(`${O}update_organization`, { organization: org, email: "new@example.com" });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("new@example.com");
  });

  it("ОКТМО меняет регистрацию, а без неё — создаёт и привязывает", async () => {
    const m = base();
    const org = await organization(m);
    await m.run(`${O}update_organization`, { organization: org, oktmo: "99000002" });
    expect(m.db[REGS]).toHaveLength(1);
    expect(m.db[REGS]![0]).toMatchObject({ КодПоОКТМО: "99000002", КПП: LEGAL.kpp });

    const bare = await organization(m, { type: "legal", name: "БЕЗ НАЛОГОВОЙ", inn: inn10(9) });
    const preview = await m.call(`${O}update_organization`, { organization: bare, taxAuthority: "9801" });
    expect(preview.notes).toContain("будет создана");
    await m.run(`${O}update_organization`, { organization: bare, taxAuthority: "9801" });
    expect(m.db[REGS]!.find((x) => x["Owner_Key"] === bare)).toMatchObject({ Code: "9801" });
  });

  it("новая регистрация берёт код инспекции и КПП из карточки, новое название — только к новому коду", async () => {
    const m = base();
    const org = await organization(m);
    const card = m.db[ORGS]!.find((o) => o["Ref_Key"] === org)!;
    const reset = () => {
      m.db[REGS] = [];
      card["РегистрацияВНалоговомОргане_Key"] = EMPTY;
    };
    reset();
    await m.run(`${O}update_organization`, { organization: org, oktmo: "99000002" });
    expect(m.db[REGS]).toMatchObject([
      { Code: "9800", НаименованиеИФНС: "ИФНС ТЕСТ", КПП: LEGAL.kpp, КодПоОКТМО: "99000002" },
    ]);
    reset();
    await m.run(`${O}update_organization`, { organization: org, taxAuthority: "9801" });
    expect(m.db[REGS]![0]).toMatchObject({ Code: "9801", КПП: LEGAL.kpp });
    expect(m.db[REGS]![0]).not.toHaveProperty("НаименованиеИФНС");
  });

  it("код сменился, а его название нет: предпросмотр называет поле и прежнее значение", async () => {
    const m = base();
    const created = await m.call(`${O}create_organization`, { ...LEGAL, okopf: "12300", okfs: "16" });
    expect(created.notes).not.toContain("Код инспекции не указан");
    const kppOnly = { type: "legal", name: "ТОЛЬКО КПП", inn: inn10(8), kpp: LEGAL.kpp };
    expect((await m.call(`${O}create_organization`, kppOnly)).notes).toContain("Код инспекции не указан");
    for (const f of ["НаименованиеОКОПФ", "НаименованиеОКФС", "НаименованиеОКВЭД2", "update_entity"])
      expect(created.notes).toContain(f);
    expect(created.notes).not.toContain("НаименованиеНалоговогоОргана");

    const org = await organization(m);
    const update = (args: Row) => m.call(`${O}update_organization`, { organization: org, ...args });
    const tax = await update({ taxAuthority: "9801" });
    expect(tax.notes).toContain("ИФНС ТЕСТ");
    expect(tax.notes).toContain("taxAuthorityName");
    expect((await update({ taxAuthority: "9801", taxAuthorityName: "ДРУГАЯ" })).notes).not.toContain("ИФНС");
    const card = m.db[ORGS]!.find((o) => o["Ref_Key"] === org)!;
    card["НаименованиеОКВЭД2"] = "Прежний вид";
    expect((await update({ okved: "63.11" })).notes).toContain("Прежний вид");
    expect((await update({ okved: LEGAL.okved })).notes).not.toContain("НаименованиеОКВЭД2");
    expect((await update({ phone: LEGAL.phone })).notes).not.toContain("Названия");
  });

  it("обрыв: ответ не говорит «не записано» о записанном и называет, что уже изменено", async () => {
    const m = base();
    const org = await organization(m);
    const change = { organization: org, taxAuthority: "9801", taxAuthorityName: "ДРУГАЯ" };
    const { sc } = await m.call(`${O}update_organization`, change);
    const args = { ...change, confirm: true, operationId: sc["operationId"] };
    m.fail({ match: (_, set) => set === REGS, lost: true });
    const first = await m.call(`${O}update_organization`, args);
    expect(m.db[REGS]![0]).toMatchObject({ Code: "9801" });
    expect(first.text).toContain("не подтверждена");
    m.fail({ match: (_, set) => set === ORGS, lost: false });
    const second = await m.call(`${O}update_organization`, args);
    expect(second.text).toContain("Регистрация в налоговой уже изменена");
    expect((await m.call(`${O}update_organization`, args)).isError).toBe(false);
    expect(m.db[REGS]).toHaveLength(1);
  });

  it("дня нет в календаре — отказ до запросов", async () => {
    const m = base();
    const org = await organization(m);
    for (const registrationDate of ["2026-02-31", "1980-13-45", "15.01.2026"])
      expect((await m.call(`${O}update_organization`, { organization: org, registrationDate })).isError).toBe(
        true,
      );
    const officer = { organization: org, role: "director", personRef: g("f", 1), from: "2026-13-01" };
    expect((await m.call(`${O}set_responsible_person`, officer)).text).toContain("нужна дата YYYY-MM-DD");
    expect((await m.call(`${O}set_responsible_person`, { ...officer, from: " " })).isError).toBe(true);
    // Так дату отдаёт чтение из 1С.
    await m.run(`${O}update_organization`, { organization: org, registrationDate: "2026-01-20T00:00:00" });
    expect(m.db[ORGS]!.find((o) => o["Ref_Key"] === org)!["ДатаРегистрации"]).toBe("2026-01-20T00:00:00");
  });

  it("чужой ИНН — отказ, свой прежний — нет; управленческой организации ИНН не ставят", async () => {
    const m = base();
    await organization(m);
    const second = await organization(m, { type: "legal", name: "ВТОРАЯ", inn: inn10(2) });
    const args = { organization: second };
    expect((await m.call(`${O}update_organization`, { ...args, inn: LEGAL.inn })).isError).toBe(true);
    expect((await m.call(`${O}update_organization`, { ...args, inn: inn10(2) })).isError).toBe(false);
    const managed = await m.call(`${O}update_organization`, { organization: g("0", 1), inn: inn10(3) });
    expect(managed.text).toContain("управленческая организация");
  });
});

describe("банковский счёт организации", () => {
  const args = (org: string) => ({ organization: org, accountNumber: account(1, BIK), bik: BIK });

  it("тот же номер у организации — отказ, у другой — нет; ключ не сошёлся — отказ", async () => {
    const m = base();
    const org = await organization(m);
    await m.run(`${O}create_bank_account`, args(org));
    expect((await m.call(`${O}create_bank_account`, args(org))).text).toContain("уже есть");
    const other = await organization(m, { type: "legal", name: "ВТОРАЯ", inn: inn10(2) });
    expect((await m.call(`${O}create_bank_account`, args(other))).isError).toBe(false);
    const typo = await m.call(`${O}create_bank_account`, {
      ...args(org),
      accountNumber: "40702810900000000009",
    });
    expect(typo.text).toContain("ключ не сходится");
  });

  it("пустой классификатор: отказ с вариантами → реквизиты в счёте → привязка после загрузки", async () => {
    const m = base("ka26", false);
    const org = await organization(m);
    const refused = await m.call(`${O}create_bank_account`, args(org));
    expect(refused.isError).toBe(true);
    expect(refused.text).toContain("Загрузите классификатор");
    const r = await m.run(`${O}create_bank_account`, { ...args(org), bankDetails: { name: "РУЧНОЙ БАНК" } });
    const saved = m.db[ACCOUNTS]![0]!;
    expect(saved).toMatchObject({ РучноеИзменениеРеквизитовБанка: true, БИКБанка: BIK, Банк_Key: EMPTY });
    expect(m.db["Catalog_КлассификаторБанков"]).toEqual([]);
    expect((await m.call(CARD, { organization: org })).sc["bankAccounts"]).toMatchObject([
      { bank: { name: "РУЧНОЙ БАНК", bik: BIK }, bankDetailsManual: true },
    ]);

    m.db["Catalog_КлассификаторБанков"]!.push({
      Ref_Key: g("b", 1),
      Code: BIK,
      Description: "ТЕСТ БАНК",
      IsFolder: false,
      DeletionMark: false,
    });
    const linked = await m.run(`${O}update_bank_account`, { ref: r.sc["ref"], bik: BIK, makeMain: true });
    expect(linked.isError, linked.text).toBe(false);
    expect(saved).toMatchObject({ РучноеИзменениеРеквизитовБанка: false, БИКБанка: "", Банк_Key: g("b", 1) });
    expect((await m.call(CARD, { organization: org })).sc["bankAccount"]).toMatchObject({
      bank: { name: "ТЕСТ БАНК", bik: BIK },
    });
  });

  it("признак основного не дошёл: повтор ставит его, второго счёта нет", async () => {
    const m = base();
    const org = await organization(m);
    const a = { ...args(org), makeMain: true };
    const p = await m.call(`${O}create_bank_account`, a);
    const confirm = { ...a, confirm: true, operationId: p.sc["operationId"] };
    m.fail({ match: (x, s) => x === "PATCH" && s === ORGS, lost: false });
    expect((await m.call(`${O}create_bank_account`, confirm)).text).toContain(
      "Не подтверждено: признак основного",
    );
    const done = await m.call(`${O}create_bank_account`, confirm);
    expect(done.isError, done.text).toBe(false);
    expect(m.db[ACCOUNTS]).toHaveLength(1);
    expect(m.db[ORGS]!.find((o) => o["Ref_Key"] === org)!["ОсновнойБанковскийСчет_Key"]).toBe(done.sc["ref"]);
  });

  it("закрытый счёт основным не становится", async () => {
    const m = base();
    const org = await organization(m);
    const r = await m.run(`${O}create_bank_account`, args(org));
    const closed = await m.call(`${O}update_bank_account`, {
      ref: r.sc["ref"],
      closed: true,
      makeMain: true,
    });
    expect(closed.text).toContain("Закрытый счёт");
  });
});

describe("ответственные лица", () => {
  async function withDirector() {
    const m = base();
    const org = await organization(m);
    const [first, second] = [await person(m, "Первый Тест"), await person(m, "Второй Тест")];
    const args = { organization: org, role: "director" };
    const a = await m.run(`${O}set_responsible_person`, { ...args, personRef: first, from: "2026-01-01" });
    return { m, org, first, second, args, firstRef: String(a.sc["ref"]) };
  }

  it("роль занята — отказ с именем; смена закрывает прежнего днём раньше", async () => {
    const { m, second, args, firstRef, org } = await withDirector();
    const next = { ...args, personRef: second, from: "2026-03-01" };
    const refused = await m.call(`${O}set_responsible_person`, next);
    expect(refused.isError).toBe(true);
    expect(refused.text).toContain("Первый Тест");
    const r = await m.run(`${O}set_responsible_person`, { ...next, replace: true });
    expect(r.sc["replaced"]).toEqual([firstRef]);
    expect(m.db[OFFICERS]!.find((x) => x["Ref_Key"] === firstRef)!["ДатаОкончания"]).toBe(
      "2026-02-28T00:00:00",
    );
    expect((await m.call(CARD, { organization: org })).sc["director"]).toEqual({ fullName: "Второй Тест" });
  });

  it("прежний не закрыт из-за обрыва: повтор закрывает, второго назначения нет", async () => {
    const { m, second, args, firstRef } = await withDirector();
    const next = { ...args, personRef: second, from: "2026-03-01", replace: true };
    const p = await m.call(`${O}set_responsible_person`, next);
    const confirm = { ...next, confirm: true, operationId: p.sc["operationId"] };
    m.fail({ match: (x, s) => x === "PATCH" && s === OFFICERS, lost: false });
    expect((await m.call(`${O}set_responsible_person`, confirm)).text).toContain(
      "Не подтверждено: дата окончания",
    );
    expect((await m.call(`${O}set_responsible_person`, confirm)).isError).toBe(false);
    expect(m.db[OFFICERS]).toHaveLength(2);
    expect(m.db[OFFICERS]!.find((x) => x["Ref_Key"] === firstRef)!["ДатаОкончания"]).toBe(
      "2026-02-28T00:00:00",
    );
  });

  it("карточка: назначенный на будущее виден в списке, но директор — действующий; бывший не показан", async () => {
    const { m, org, second, args } = await withDirector();
    const later = { ...args, personRef: second, from: "2999-01-01", replace: true };
    await m.run(`${O}set_responsible_person`, later);
    const card = (await m.call(CARD, { organization: org })).sc;
    expect(card["director"]).toEqual({ fullName: "Первый Тест" });
    expect(card["responsiblePersons"]).toHaveLength(2);
    const first = m.db[OFFICERS]!.find((x) => String(x["ДатаНачала"]).startsWith("2026"))!;
    first["ДатаОкончания"] = "2026-01-31T00:00:00";
    const after = (await m.call(CARD, { organization: org })).sc;
    expect(after["director"]).toBeUndefined();
    expect(after["responsiblePersons"]).toHaveLength(1);
  });

  it("тот же человек и дата раньше назначения — отказ; другая роль свободна", async () => {
    const { m, first, second, args } = await withDirector();
    const same = await m.call(`${O}set_responsible_person`, {
      ...args,
      personRef: first,
      from: "2026-03-01",
    });
    expect(same.text).toContain("уже руководитель");
    const early = { ...args, personRef: second, from: "2025-12-01", replace: true };
    expect((await m.call(`${O}set_responsible_person`, early)).text).toContain("или позже уже назначен");
    const other = { ...args, role: "accountant", personRef: first, from: "2026-01-01" };
    expect((await m.call(`${O}set_responsible_person`, other)).isError).toBe(false);
  });
});

describe("физлицо", () => {
  it("тот же ИНН или СНИЛС — отказ со ссылкой, то же ФИО — предупреждение", async () => {
    const m = base();
    const ref = await person(m, "Тестов Тест Тестович", { inn: inn12(1), snils: snils(1) });
    for (const same of [{ inn: inn12(1) }, { snils: snils(1) }]) {
      const r = await m.call(`${C}create_person`, { fullName: "Другой Человек", ...same });
      expect(r.isError).toBe(true);
      expect(r.text).toContain(ref);
    }
    const name = await m.call(`${C}create_person`, { fullName: "Тестов  Тест Тестович" });
    expect(name.isError).toBe(false);
    expect(name.notes).toContain(ref);
  });

  it("Розница: физлицо создаётся и помечается на удаление, организация — отказ", async () => {
    const m = mini1C("rtl30", { [PERSONS]: [] });
    const ref = await person(m as Base);
    expect(ref).toMatch(/^[0-9a-f-]{36}$/);
    const mark = await m.run("write.entity.mark_for_deletion", { entitySet: PERSONS, ref });
    expect(mark.isError, mark.text).toBe(false);
    expect((await m.call(`${O}create_organization`, LEGAL)).isError).toBe(true);
  });

  it("пустое не додумывается: только ФИО и его части", async () => {
    const m = base();
    const p = (await m.call(`${C}create_person`, { fullName: "Тестов Тест" })).payload;
    expect(p).toEqual({
      IsFolder: false,
      Description: "Тестов Тест",
      ФИО: "Тестов Тест",
      Фамилия: "Тестов",
      Имя: "Тест",
      Отчество: "",
    });
  });

  it("поля нет в конфигурации (СНИЛС в УТ) — отказ с названием, а не молчаливый пропуск", async () => {
    const r = await base("ut11").call(`${C}create_person`, { fullName: "Тестов Тест", snils: snils(1) });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("snils (СтраховойНомерПФР)");
  });

  it("почта: предопределённый вид в Рознице назван иначе (Email, а не EMail)", async () => {
    const m = base();
    const kind = m.db["Catalog_ВидыКонтактнойИнформации"]!.find(
      (k) => k["Description"] === "EMailФизическиеЛица",
    )!;
    kind["PredefinedDataName"] = "EmailФизическиеЛица";
    const p = await m.call(`${C}create_person`, { fullName: "Тестов Тест", email: "a@example.com" });
    expect(p.isError, p.text).toBe(false);
    expect(p.payload["КонтактнаяИнформация"]![0]!["Вид_Key"]).toBe(kind["Ref_Key"]);
  });

  it("новое ФИО не делится на части: ответ называет оставшиеся прежние", async () => {
    const m = base();
    const ref = await person(m);
    const args = { ref, fullName: "Пробный Проба Пробович оглы" };
    expect((await m.call(`${C}update_person`, args)).notes).toContain("Тестов Тест Тестович");
    expect((await m.run(`${C}update_person`, args)).notes).toContain("Фамилия, Имя, Отчество");
    expect((await m.call(`${C}update_person`, { ref, fullName: "Новый Тест" })).notes).toBe("");
  });

  it("правка почты оставляет телефон; свой ИНН — не дубль", async () => {
    const m = base();
    const ref = await person(m, "Тестов Тест", {
      inn: inn12(1),
      phone: "+7 900 000-00-01",
      email: "a@example.com",
    });
    const r = await m.run(`${C}update_person`, { ref, inn: inn12(1), email: "b@example.com" });
    expect(r.sc["verified"], r.text).toBe(true);
    const rows = m.db[PERSONS]![0]!["КонтактнаяИнформация"] as Row[];
    expect(rows.map((k) => k["Представление"]).sort()).toEqual(["+7 900 000-00-01", "b@example.com"]);
  });
});

describe("ответ «создано» сверен с тем, что сохранилось", () => {
  /** 1С принимает запрос, но поле молча отбрасывает. */
  const drop = (set: string, field: string) => {
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
      const path = decodeURIComponent(String(input)).replace(/^.*?standard\.odata\//, "");
      if (!init?.body || !path.startsWith(set)) return inner(input, init);
      const body = JSON.parse(String(init.body)) as Row;
      delete body[field];
      return inner(input, { ...init, body: JSON.stringify(body) });
    });
  };
  const PERSON = { fullName: "Тестов Тест Тестович", inn: inn12(1), phone: "+7 (900) 000-00-03" };
  const accountArgs = (organization: string) => ({
    organization,
    accountNumber: account(1, BIK),
    bik: BIK,
    makeMain: true,
  });

  it("всё сохранилось — verified, без предупреждения", async () => {
    const m = base();
    const org = await m.run(`${O}create_organization`, LEGAL);
    const acc = await m.run(`${O}create_bank_account`, accountArgs(String(org.sc["ref"])));
    for (const r of [org, acc, await m.run(`${C}create_person`, PERSON)]) {
      expect(r.sc["verified"], r.text).toBe(true);
      expect(r.sc).not.toHaveProperty("warning");
    }
  });

  it.each([
    ["организация", ORGS, "ИНН", `${O}create_organization`, LEGAL],
    ["контакт", ORGS, "КонтактнаяИнформация", `${O}create_organization`, LEGAL],
    ["регистрация", REGS, "КПП", `${O}create_organization`, LEGAL],
    ["организация", ORGS, "РегистрацияВНалоговомОргане_Key", `${O}create_organization`, LEGAL],
    ["организация", ORGS, "ГоловнаяОрганизация_Key", `${O}create_organization`, LEGAL],
    ["регистрация", REGS, "Owner_Key", `${O}create_organization`, LEGAL],
    ["физлицо", PERSONS, "ИНН", `${C}create_person`, PERSON],
    ["контакт", PERSONS, "КонтактнаяИнформация", `${C}create_person`, PERSON],
  ] as const)(
    "%s: 1С отбросила %s.%s — предупреждение, объект один",
    async (what, set, field, tool, args) => {
      const m = base();
      drop(set, field);
      const r = await m.run(tool, args);
      expect(r.isError, r.text).toBe(false);
      expect(r.sc).toMatchObject({ created: true, verified: false });
      expect(String(r.sc["warning"])).toContain(what);
      if (what !== "контакт") expect(String(r.sc["warning"])).toContain(field);
      expect(String(r.sc["warning"])).toContain("заново не создавайте");
      expect(m.db[set]!.filter((x) => x["Predefined"] !== true)).toHaveLength(1);
    },
  );

  it("счёт, признак основного, дата прежнего директора и регистрация при правке — тоже", async () => {
    const m = base();
    const org = await organization(m);
    const [first, second] = [await person(m, "Первый Тест"), await person(m, "Второй Тест")];
    const director = { organization: org, role: "director" };
    await m.run(`${O}set_responsible_person`, { ...director, personRef: first, from: "2026-01-01" });
    drop(ACCOUNTS, "НомерСчета");
    drop(ORGS, "ОсновнойБанковскийСчет_Key");
    const acc = String((await m.run(`${O}create_bank_account`, accountArgs(org))).sc["warning"]);
    expect(acc).toContain("НомерСчета");
    expect(acc).toContain("основной счёт");
    drop(OFFICERS, "ДатаОкончания");
    const change = { ...director, personRef: second, from: "2026-02-01", replace: true };
    expect(String((await m.run(`${O}set_responsible_person`, change)).sc["warning"])).toContain("прежний");
    drop(REGS, "КодПоОКТМО");
    const r = await m.run(`${O}update_organization`, { organization: org, oktmo: "99000002" });
    expect(r.sc["verified"]).toBe(false);
    expect(String(r.sc["warning"])).toContain("КодПоОКТМО");
  });

  it("правка: регистрация создана, а организация на неё не ссылается — предупреждение", async () => {
    const m = base();
    const org = await organization(m, { type: "legal", name: "БЕЗ НАЛОГОВОЙ", inn: inn10(9) });
    drop(ORGS, "РегистрацияВНалоговомОргане_Key");
    const r = await m.run(`${O}update_organization`, { organization: org, taxAuthority: "9801" });
    expect(r.sc["verified"]).toBe(false);
    expect(String(r.sc["warning"])).toContain("РегистрацияВНалоговомОргане_Key");
  });

  it("повтор после обрыва и повторное подтверждение сверяют заново, а не отвечают из журнала", async () => {
    const m = base();
    drop(PERSONS, "ИНН");
    const p = await m.call(`${C}create_person`, PERSON);
    const args = { ...PERSON, confirm: true, operationId: p.sc["operationId"] };
    m.fail({ match: (_, set) => set === PERSONS, lost: true });
    expect((await m.call(`${C}create_person`, args)).isError).toBe(true);
    for (let i = 0; i < 2; i++)
      expect(String((await m.call(`${C}create_person`, args)).sc["warning"])).toContain("ИНН");
    expect(m.db[PERSONS]).toHaveLength(1);
  });

  it("перечитать не удалось — так и сказано, а не отказ", async () => {
    const m = base();
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
      const path = decodeURIComponent(String(input)).replace(/^.*?standard\.odata\//, "");
      if ((init?.method ?? "GET") === "GET" && path.startsWith(`${PERSONS}(`))
        throw new TypeError("обрыв связи");
      return inner(input, init);
    });
    const r = await m.run(`${C}create_person`, PERSON);
    expect(r.isError).toBe(false);
    expect(r.sc["verified"]).toBe(false);
    expect(String(r.sc["warning"])).toContain("перечитать не удалось");
  });

  it("справочник валют не прочитался — отказ с причиной, а не «рубль не найден»", async () => {
    const m = base();
    const org = await organization(m);
    const inner = globalThis.fetch;
    vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
      if (decodeURIComponent(String(input)).includes("Catalog_Валюты")) throw new TypeError("обрыв связи");
      return inner(input, init);
    });
    for (const [tool, args] of [
      [`${O}create_organization`, { type: "legal", name: "ВТОРАЯ", inn: inn10(2) }],
      [`${O}create_bank_account`, accountArgs(org)],
      [`${C}create_cash_desk`, { organization: org, name: "Касса" }],
    ] as const) {
      const r = await m.call(tool, args);
      expect(r.isError, tool).toBe(true);
      expect(r.text, tool).not.toContain("Рубль");
    }
  });
});

describe("общая правка и пометка этих справочников", () => {
  const edit = "write.entity.update_entity";
  const mark = "write.entity.mark_for_deletion";

  it("обычное поле меняется, а ИНН, счёт и владелец — только своими инструментами", async () => {
    const m = base();
    const org = await organization(m);
    const ok = await m.call(edit, { entitySet: ORGS, ref: org, fields: { НаименованиеОКВЭД2: "Тест" } });
    expect(ok.isError, ok.text).toBe(false);
    for (const [entitySet, field, tool] of [
      [ORGS, "ИНН", "update_organization"],
      [PERSONS, "ИНН", "update_person"],
      [REGS, "КПП", "только основную регистрацию"],
      [ACCOUNTS, "НомерСчета", "create_bank_account"],
      [ACCOUNTS, "Owner_Key", "создайте новый"],
    ] as const) {
      const r = await m.call(edit, { entitySet, ref: org, fields: { [field]: "1" } });
      expect(r.isError, field).toBe(true);
      expect(r.text).toContain(tool);
    }
  });

  it("созданное помечается на удаление, предопределённое — нет", async () => {
    const m = base();
    const org = await organization(m);
    expect((await m.call(mark, { entitySet: ORGS, ref: org })).isError).toBe(false);
    const managed = await m.call(mark, { entitySet: ORGS, ref: g("0", 1) });
    expect(managed.isError).toBe(true);
    expect(managed.text).toContain("предопределённый");
  });

  it("Бухгалтерия: пометка предопределённого — как раньше, без лишнего чтения", async () => {
    const kind = { Ref_Key: g("e", 1), Description: "Товары", Predefined: true, DeletionMark: false };
    const m = mini1C("bp30", { Catalog_ВидыНоменклатуры: [kind] });
    const args = { entitySet: "Catalog_ВидыНоменклатуры", ref: g("e", 1), mark: true };
    const r = await m.run(mark, args);
    expect(r.isError, r.text).toBe(false);
    expect(kind.DeletionMark).toBe(true);
  });
});

describe("склад, касса, вид номенклатуры", () => {
  const setup = () => {
    const m = base();
    Object.assign(m.db, {
      Catalog_Склады: [],
      Catalog_Кассы: [],
      Catalog_ВидыНоменклатуры: [],
      Catalog_Номенклатура: [],
      Catalog_ВидыЦен: [
        { Ref_Key: g("e", 1), Description: "Розничная", DeletionMark: false, IsFolder: false },
      ],
      Catalog_УпаковкиЕдиницыИзмерения: [
        { Ref_Key: g("e", 2), Code: "796", Description: "шт", DeletionMark: false },
      ],
      Catalog_СтавкиНДС: [{ Ref_Key: g("e", 3), Description: "Без НДС", DeletionMark: false }],
    });
    return m;
  };

  it("создаются, а то же название — отказ", async () => {
    const m = setup();
    const org = await organization(m);
    for (const [tool, args, set, saved] of [
      ["create_warehouse", { name: "Склад" }, "Catalog_Склады", { ТипСклада: "ОптовыйСклад" }],
      [
        "create_cash_desk",
        { organization: org, name: "Касса" },
        "Catalog_Кассы",
        { Owner_Key: org, ВалютаДенежныхСредств_Key: g("a", 1) },
      ],
      [
        "create_nomenclature_kind",
        { name: "Товары", type: "goods", vatRate: "Без НДС" },
        "Catalog_ВидыНоменклатуры",
        { ТипНоменклатуры: "Товар", ЕдиницаИзмерения_Key: g("e", 2), СтавкаНДС_Key: g("e", 3) },
      ],
    ] as const) {
      const r = await m.run(`${C}${tool}`, args);
      expect(r.isError, r.text).toBe(false);
      expect(m.db[set]).toHaveLength(1);
      expect(m.db[set]![0]).toMatchObject(saved);
      expect((await m.call(`${C}${tool}`, args)).text).toContain("уже есть");
    }
    expect(m.fake.violations).toEqual([]);
  });

  it("магазину нужен вид розничных цен, складу он не нужен", async () => {
    const m = setup();
    const w = `${C}create_warehouse`;
    expect((await m.call(w, { name: "М", type: "retail" })).text).toContain("retailPriceKind");
    expect((await m.call(w, { name: "М", retailPriceKind: "Розничная" })).isError).toBe(true);
    const shop = await m.call(w, { name: "М", type: "retail", retailPriceKind: "Розничная" });
    expect(shop.payload).toMatchObject({ ТипСклада: "РозничныйМагазин", РозничныйВидЦены_Key: g("e", 1) });
  });

  it("ответ на создание склада потерян: повтор находит его, второго нет", async () => {
    const m = setup();
    const p = await m.call(`${C}create_warehouse`, { name: "Склад" });
    const confirm = { name: "Склад", confirm: true, operationId: p.sc["operationId"] };
    m.fail({ match: (x, s) => x === "POST" && s === "Catalog_Склады", lost: true });
    expect((await m.call(`${C}create_warehouse`, confirm)).isError).toBe(true);
    const r = await m.call(`${C}create_warehouse`, confirm);
    expect(r.isError, r.text).toBe(false);
    expect(m.db["Catalog_Склады"]).toHaveLength(1);
  });
});

describe("read_catalog", () => {
  const read = "read.schema.read_catalog";
  const data = () => {
    const m = base();
    m.db[PERSONS] = [
      { Ref_Key: g("f", 1), Description: "Живой", ИНН: "1", DeletionMark: false },
      { Ref_Key: g("f", 2), Description: "Помеченный", ИНН: "2", DeletionMark: true },
    ];
    return m;
  };

  it("помеченные скрыты, пока их не попросят; отбор и выбранные поля", async () => {
    const m = data();
    const args = { catalog: PERSONS, select: ["Description"] };
    const live = await m.call(read, args);
    expect(live.sc["rows"]).toEqual([{ Description: "Живой" }]);
    expect(String(live.sc["note"])).toContain("includeDeleted");
    expect((await m.call(read, { ...args, includeDeleted: true })).sc["matched"]).toBe(2);
    const one = await m.call(read, {
      ...args,
      includeDeleted: true,
      filters: [{ field: "ИНН", op: "eq", value: "2" }],
    });
    expect(one.sc["rows"]).toEqual([{ Description: "Помеченный" }]);
  });

  it.each([
    [{ catalog: "Document_РеализацияТоваровУслуг", select: ["Ref_Key"] }, "не справочник"],
    [{ catalog: "InformationRegister_КурсыВалют", select: ["Ref_Key"] }, "read_register"],
    [
      { catalog: "Catalog_ФизическиеЛица_КонтактнаяИнформация", select: ["Представление"] },
      "табличная часть",
    ],
    [{ catalog: "Catalog_ФизическиеЛица/Ref_Key", select: ["Ref_Key"] }, "не справочник"],
    [{ catalog: PERSONS, select: ["НетТакого"] }, "нет поля"],
    [{ catalog: PERSONS, select: ["КонтактнаяИнформация"] }, "вложенные или двоичные"],
  ])("%j — отказ с причиной", async (args, reason) => {
    const r = await data().call(read, args);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(reason);
  });

  it("поля с паролями не читаются ни в select, ни в отборе", async () => {
    const m = base();
    const meta = await m.fake.conn.getMetadata();
    meta.entities.get(PERSONS)!.properties.push({ name: "ПарольВхода", type: "Edm.String" } as never);
    const bad = { catalog: PERSONS, select: ["ПарольВхода"] };
    expect((await m.call(read, bad)).text).toContain("похоже на пароль");
    const filter = [{ field: "ПарольВхода", op: "eq", value: "1" }];
    const probe = await m.call(read, { catalog: PERSONS, select: ["Ref_Key"], filters: filter });
    expect(probe.text).toContain("похоже на пароль");
    const nspk = await m.call(read, { catalog: ORGS, select: ["КлючОрганизацииНСПК"] });
    expect(nspk.text).toContain("похоже на пароль");
  });
});
