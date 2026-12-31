import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it, vi } from "vitest";
import { Client, InMemoryTransport } from "@modelcontextprotocol/client";
import { createServer } from "../src/mcp/server.js";
import { fake1C, type FakeQuery, type FakeSchema } from "./helpers/fake-1c.js";

/**
 * Контрагент Управления торговлей принадлежит партнёру: два инструмента — create_partner, затем create_counterparty
 * с partnerRef; каждый вызов — один объект своей операцией журнала. Критерий: подтверждение пишет ровно то, что показал
 * предпросмотр; повтор с тем же operationId не пишет ничего. Значения перечислений — с живой УТ 11.5.
 */

const P = "aaaaaaaa-0000-0000-0000-00000000000a";
const SET = "write.counterparty.create_counterparty";

interface Post {
  set: string;
  body: Record<string, unknown>;
}

function setup(
  o: {
    schema?: FakeSchema;
    env?: Record<string, string>;
    partners?: Record<string, unknown>[];
    counterparties?: Record<string, unknown>[];
  } = {},
) {
  const posts: Post[] = [];
  const partners = [...(o.partners ?? [])];
  const fake = fake1C(
    {
      READ_ONLY: "false",
      ODATA_WRITABLE: "true",
      ODATA_WRITE_JOURNAL_DIR: mkdtempSync(join(tmpdir(), "1c-odata-tcp-")),
      ...o.env,
    },
    {
      schema: o.schema ?? "ut11",
      data: (q: FakeQuery) => {
        if (q.base === "Catalog_Партнеры" && !q.params.get("$filter")) return partners;
        // Тёзки партнёра: отбор по наименованию — как в 1С.
        const byName = /Description eq '((?:[^']|'')*)'/
          .exec(q.params.get("$filter") ?? "")?.[1]
          ?.replace(/''/g, "'");
        if (q.base === "Catalog_Партнеры" && byName !== undefined)
          return partners.filter((p) => p["Description"] === byName && p["DeletionMark"] !== true);
        // Дублей по ИНН нет.
        if (q.base === "Catalog_Контрагенты" && (q.params.get("$filter") ?? "").includes("ИНН eq")) return [];
        if (q.base === "Catalog_Контрагенты" && !q.params.get("$filter") && o.counterparties)
          return o.counterparties;
        return undefined;
      },
    },
  );
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string | URL | Request, init?: RequestInit) => {
    const url = decodeURIComponent(
      typeof input === "string" ? input : input instanceof URL ? input.href : input.url,
    );
    if ((init?.method ?? "GET").toUpperCase() === "POST") {
      const set = /odata\/standard\.odata\/([^?(]+)/.exec(url)?.[1] ?? "";
      posts.push({ set, body: JSON.parse(String(init?.body)) as Record<string, unknown> });
    }
    return inner(input, init);
  });
  const call = async (args: Record<string, unknown>, name = SET) => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer(fake.ctx).connect(a);
    const client = new Client({ name: "t", version: "1" });
    await client.connect(b);
    const r = (await client.callTool({ name, arguments: args })) as {
      isError?: boolean;
      structuredContent: Record<string, unknown>;
      content: { text: string }[];
    };
    return { ...r, sc: r.structuredContent ?? {}, text: r.content.map((c) => c.text).join("") };
  };
  return { call, posts, fake, partners };
}

const base = { name: "ZZ-TEST Ромашка", inn: "7700000001", partnerRef: P };
const PARTNER = "write.counterparty.create_partner";
const withPartner = () => ({
  partners: [{ Ref_Key: P, Description: "ZZ-TEST партнёр", DeletionMark: false }],
});

describe("create_counterparty в Управлении торговлей", () => {
  it("контрагент к партнёру: одна запись, тело — как в предпросмотре; повтор с тем же operationId — ни одной", async () => {
    const s = setup(withPartner());
    const preview = await s.call(base);
    expect(preview.isError, preview.text.slice(0, 400)).toBeFalsy();
    expect(preview.sc["payload"]).toMatchObject({
      Партнер_Key: P,
      ЮрФизЛицо: "ЮрЛицо",
      ЮридическоеФизическоеЛицо: "ЮридическоеЛицо",
      ИНН: base.inn,
    });
    const args = { ...base, confirm: true, operationId: preview.sc["operationId"] };
    const done = await s.call(args);
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    const again = await s.call(args);
    expect(again.sc).toMatchObject({ replayed: true, ref: done.sc["ref"] });
    expect(s.posts.map((p) => p.set)).toEqual(["Catalog_Контрагенты"]);
    expect(s.posts[0]!.body).toMatchObject(preview.sc["payload"] as Record<string, unknown>);
    expect(s.fake.violations).toEqual([]);
  });

  it("без partnerRef — отказ с подсказкой про create_partner, записей нет", async () => {
    const s = setup();
    const r = await s.call({ name: "ZZ-TEST", inn: "7700000001" });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("create_partner");
    expect(s.posts).toEqual([]);
  });

  it.each([
    ["партнёр помечен на удаление", [{ Ref_Key: P, Description: "Старый", DeletionMark: true }], "помечен"],
    [
      "партнёра нет",
      [{ Ref_Key: "bbbbbbbb-0000-0000-0000-00000000000b", Description: "Другой" }],
      "не найден",
    ],
  ] as const)("partnerRef: %s — отказ", async (_, partners, text) => {
    const s = setup({ partners: [...partners] });
    const r = await s.call({ name: "ZZ-TEST", inn: "7700000002", partnerRef: P });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(s.posts).toEqual([]);
  });

  it("ИНН из 12 цифр без legalType — отказ; ИП и частное лицо — свои значения перечислений", async () => {
    const s = setup(withPartner());
    expect((await s.call({ ...base, inn: "770000000012" })).isError).toBe(true);
    const ip = await s.call({ ...base, inn: "770000000012", legalType: "ИндивидуальныйПредприниматель" });
    expect(ip.sc["payload"]).toMatchObject({
      ЮрФизЛицо: "ИндивидуальныйПредприниматель",
      ЮридическоеФизическоеЛицо: "ФизическоеЛицо",
    });
    const person = await s.call({ ...base, inn: undefined, legalType: "ФизическоеЛицо" });
    expect(person.sc["payload"]).toMatchObject({
      ЮрФизЛицо: "ФизЛицо",
      ЮридическоеФизическоеЛицо: "ФизическоеЛицо",
    });
    expect(s.fake.violations).toEqual([]);
  });

  it("в Бухгалтерии — как раньше: без партнёра, ИП — физическое лицо; partnerRef — в notes", async () => {
    const s = setup({ schema: "bp30" });
    const r = await s.call({ ...base, legalType: "ИндивидуальныйПредприниматель" });
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect(r.sc["payload"]).toMatchObject({ ЮридическоеФизическоеЛицо: "ФизическоеЛицо" });
    expect(r.sc["payload"]).not.toHaveProperty("Партнер_Key");
    expect(JSON.stringify(r.sc["notes"])).toContain("partnerRef не применён");
  });

  it("create_partner: компания-клиент, одна запись как в предпросмотре; повтор — ни одной", async () => {
    const s = setup();
    const args = { name: "ZZ-TEST партнёр", relations: ["client"] };
    const preview = await s.call(args, PARTNER);
    expect(preview.isError, preview.text.slice(0, 300)).toBeFalsy();
    expect(preview.sc["willCreate"]).toBe("Catalog_Партнеры");
    expect(preview.sc["payload"]).toMatchObject({
      Description: "ZZ-TEST партнёр",
      ЮрФизЛицо: "Компания",
      Клиент: true,
      Поставщик: false,
      ПрочиеОтношения: false,
    });
    expect(String((preview.sc["payload"] as Record<string, unknown>)["ДатаРегистрации"])).toMatch(
      /T00:00:00$/,
    );
    const confirmArgs = { ...args, confirm: true, operationId: preview.sc["operationId"] };
    const done = await s.call(confirmArgs, PARTNER);
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect((await s.call(confirmArgs, PARTNER)).sc).toMatchObject({ replayed: true, ref: done.sc["ref"] });
    expect(s.posts.map((p) => p.set)).toEqual(["Catalog_Партнеры"]);
    expect(s.posts[0]!.body).toMatchObject(preview.sc["payload"] as Record<string, unknown>);
    expect(s.fake.violations).toEqual([]);
  });

  it("create_partner: частное лицо-поставщик; без relations — отказ схемы; в Бухгалтерии — отказ", async () => {
    const s = setup();
    const r = await s.call(
      { name: "ZZ-TEST", privatePerson: true, relations: ["supplier", "other"] },
      PARTNER,
    );
    expect(r.sc["payload"]).toMatchObject({
      ЮрФизЛицо: "ЧастноеЛицо",
      Клиент: false,
      Поставщик: true,
      ПрочиеОтношения: true,
    });
    expect((await s.call({ name: "ZZ-TEST", relations: [] }, PARTNER)).isError).toBe(true);
    const bp = await setup({ schema: "bp30" }).call({ name: "ZZ-TEST", relations: ["client"] }, PARTNER);
    expect(bp.isError).toBe(true);
    expect(s.posts).toEqual([]);
  });

  it("create_partner: подтверждение после полуночи — дата регистрации дня предпросмотра", async () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    try {
      vi.setSystemTime(new Date(2026, 10, 20, 23, 59, 58));
      const s = setup();
      const args = { name: "ZZ-TEST", relations: ["client"] };
      const preview = await s.call(args, PARTNER);
      vi.setSystemTime(new Date(2026, 10, 21, 0, 0, 5));
      const done = await s.call({ ...args, confirm: true, operationId: preview.sc["operationId"] }, PARTNER);
      expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
      expect(s.posts[0]!.body["ДатаРегистрации"]).toBe("2026-11-20T00:00:00");
    } finally {
      vi.useRealTimers();
    }
  });

  it("update_counterparty в УТ проходит защиту: предпросмотр правки, записей нет", async () => {
    const s = setup();
    const r = await s.call(
      { ref: "cccccccc-0000-0000-0000-00000000000c", name: "ZZ-TEST новое имя" },
      "write.counterparty.update_counterparty",
    );
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect(r.sc["dryRun"]).toBe(true);
    expect(s.posts).toEqual([]);
    expect(s.fake.violations).toEqual([]);
  });

  it.each(["Catalog_Контрагенты", "Catalog_Партнеры"])(
    "mark_for_deletion в УТ: %s — проходит защиту (предпросмотр); подразделения — отказ",
    async (entitySet) => {
      const s = setup();
      const ref = "cccccccc-0000-0000-0000-00000000000c";
      const r = await s.call({ entitySet, ref, mark: true }, "write.entity.mark_for_deletion");
      expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
      expect(r.sc["dryRun"]).toBe(true);
      const other = await s.call(
        { entitySet: "Catalog_СтруктураПредприятия", ref, mark: true },
        "write.entity.mark_for_deletion",
      );
      expect(other.isError).toBe(true);
      expect(other.text).toContain("не поддержан для объекта");
      expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
    },
  );

  const C = "dddddddd-0000-0000-0000-00000000000d";
  const bank = { ownerRef: C, accountNumber: "40702810000000000001", bik: "044525225" };

  it("create_bank_account в УТ: счёт контрагента, банк из классификатора; одна запись", async () => {
    const s = setup();
    const preview = await s.call(bank, "write.counterparty.create_bank_account");
    expect(preview.isError, preview.text.slice(0, 300)).toBeFalsy();
    expect(preview.sc["willCreate"]).toBe("Catalog_БанковскиеСчетаКонтрагентов");
    expect(preview.sc["payload"]).toMatchObject({
      Owner: C,
      Owner_Type: "StandardODATA.Catalog_Контрагенты",
      НомерСчета: bank.accountNumber,
    });
    expect(s.fake.requests.some((q) => q.resource.startsWith("Catalog_КлассификаторБанков"))).toBe(true);
    const done = await s.call(
      { ...bank, confirm: true, operationId: preview.sc["operationId"] },
      "write.counterparty.create_bank_account",
    );
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Catalog_БанковскиеСчетаКонтрагентов"]);
    expect(s.fake.violations).toEqual([]);
  });

  it("create_bank_account в УТ с makeMain — отказ: основного счёта у контрагента УТ нет", async () => {
    const s = setup();
    const r = await s.call({ ...bank, makeMain: true }, "write.counterparty.create_bank_account");
    expect(r.isError).toBe(true);
    expect(r.text).toContain("makeMain");
    expect(s.posts).toEqual([]);
  });

  it("create_contact_person в УТ: владелец — партнёр контрагента; дата связи — день предпросмотра", async () => {
    const s = setup({ counterparties: [{ Ref_Key: C, Партнер_Key: P }] });
    const args = { ownerRef: C, name: "ZZ-TEST Иванов Иван", position: "Директор" };
    const preview = await s.call(args, "write.counterparty.create_contact_person");
    expect(preview.isError, preview.text.slice(0, 300)).toBeFalsy();
    expect(preview.sc["willCreate"]).toBe("Catalog_КонтактныеЛицаПартнеров");
    expect(preview.sc["payload"]).toMatchObject({ Owner_Key: P, ДолжностьПоВизитке: "Директор" });
    const done = await s.call(
      { ...args, confirm: true, operationId: preview.sc["operationId"] },
      "write.counterparty.create_contact_person",
    );
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Catalog_КонтактныеЛицаПартнеров"]);
    expect(s.posts[0]!.body["ДатаРегистрацииСвязи"]).toBe(
      (preview.sc["payload"] as Record<string, unknown>)["ДатаРегистрацииСвязи"],
    );
    expect(s.fake.violations).toEqual([]);
  });

  it("create_contact_person в УТ: ссылка на партнёра тоже подходит; неизвестная — отказ; makeMain — отказ", async () => {
    const s = setup({
      counterparties: [{ Ref_Key: "eeeeeeee-0000-0000-0000-00000000000e", Партнер_Key: P }],
      partners: [{ Ref_Key: P, Description: "Партнёр" }],
    });
    const CP = "write.counterparty.create_contact_person";
    const byPartner = await s.call({ ownerRef: P, name: "ZZ-TEST" }, CP);
    expect(byPartner.isError, byPartner.text.slice(0, 300)).toBeFalsy();
    expect(byPartner.sc["payload"]).toMatchObject({ Owner_Key: P });
    const unknown = await s.call({ ownerRef: "ffffffff-0000-0000-0000-00000000000f", name: "ZZ-TEST" }, CP);
    expect(unknown.isError).toBe(true);
    expect(unknown.text).toContain("не найден");
    expect((await s.call({ ownerRef: P, name: "ZZ-TEST", makeMain: true }, CP)).isError).toBe(true);
    expect(s.posts).toEqual([]);
  });

  it("create_contact_person в УТ: подтверждение после полуночи совпадает с предпросмотром", async () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    try {
      vi.setSystemTime(new Date(2026, 10, 20, 23, 59, 58));
      const s = setup({ counterparties: [{ Ref_Key: C, Партнер_Key: P }] });
      const args = { ownerRef: C, name: "ZZ-TEST Петров" };
      const CP = "write.counterparty.create_contact_person";
      const preview = await s.call(args, CP);
      vi.setSystemTime(new Date(2026, 10, 21, 0, 0, 5));
      const done = await s.call({ ...args, confirm: true, operationId: preview.sc["operationId"] }, CP);
      expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
      expect(s.posts[0]!.body["ДатаРегистрацииСвязи"]).toBe("2026-11-20T00:00:00");
    } finally {
      vi.useRealTimers();
    }
  });

  it.each([
    ["write.counterparty.update_counterparty", { name: "X" }],
    ["write.catalog.update_nomenclature", { name: "X" }],
    ["write.entity.move_to_folder", { entitySet: "Catalog_Номенклатура", folder: P }],
  ] as const)(
    "%s: ref с «/../» — отказ схемы, ничего не отправлено (ревью: обход защиты)",
    async (name, args) => {
      const s = setup();
      const ref = `${P})/../Catalog_Организации(guid'${P}')?x=`;
      const r = await s.call({ ...args, ref, confirm: true }, name);
      expect(r.isError).toBe(true);
      expect(s.fake.requests.filter((q) => q.method !== "GET")).toEqual([]);
    },
  );

  it("create_partner: партнёр с тем же названием есть — предупреждение со ссылкой, запись не блокируется", async () => {
    const s = setup({ partners: [{ Ref_Key: P, Description: "ZZ-TEST тёзка", DeletionMark: false }] });
    const r = await s.call({ name: "ZZ-TEST тёзка", relations: ["client"] }, PARTNER);
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    expect(JSON.stringify(r.sc["notes"])).toContain(P);
    const other = await s.call({ name: "ZZ-TEST другой", relations: ["client"] }, PARTNER);
    expect(JSON.stringify(other.sc["notes"])).not.toContain("уже есть");
  });
});

/**
 * Розница 3.0 и УНФ (живая rtl, 17.12.2026): контрагент — сам себе партнёр, роли — флаги карточки, договор по роли
 * 1С создаёт сама. Запись открыта поимённо: контрагент — да, партнёр и соглашение — отказ с заменой.
 */
describe("create_counterparty в Рознице и УНФ", () => {
  const retail = { name: "ZZ-TEST Ромашка", inn: "7707083893", relations: ["supplier"] };

  it("вид контрагента и роль — флагом; подтверждение пишет предпросмотр; партнёра нет", async () => {
    const s = setup({ schema: "rtl30" });
    const preview = await s.call(retail);
    expect(preview.isError, preview.text.slice(0, 400)).toBeFalsy();
    expect(preview.sc["payload"]).toMatchObject({
      Description: retail.name,
      ИНН: retail.inn,
      ВидКонтрагента: "ЮридическоеЛицо",
      Поставщик: true,
    });
    expect(preview.sc["payload"]).not.toHaveProperty("Партнер_Key");
    expect(preview.sc["payload"]).not.toHaveProperty("Покупатель");
    const done = await s.call({ ...retail, confirm: true, operationId: preview.sc["operationId"] });
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Catalog_Контрагенты"]);
    expect(s.posts[0]!.body).toMatchObject(preview.sc["payload"] as Record<string, unknown>);
    expect(s.fake.violations).toEqual([]);
  });

  it("без relations — отказ: роль решает вид договора, выбирать её за пользователя нельзя", async () => {
    const s = setup({ schema: "rtl30" });
    const r = await s.call({ name: "ZZ-TEST", inn: "7707083893" });
    expect(r.isError).toBe(true);
    expect(r.text).toContain("relations");
    expect(s.posts).toEqual([]);
  });

  it("ИП — своё значение вида, без ИНН из 10 цифр вид обязателен", async () => {
    const s = setup({ schema: "rtl30" });
    const ip = await s.call({ name: "ZZ-TEST ИП", inn: "500100732259", relations: ["client"] });
    expect(ip.isError).toBe(true);
    expect(ip.text).toContain("legalType");
    const ok = await s.call({
      name: "ZZ-TEST ИП",
      inn: "500100732259",
      legalType: "ИндивидуальныйПредприниматель",
      relations: ["client", "other"],
    });
    expect(ok.sc["payload"]).toMatchObject({
      ВидКонтрагента: "ИндивидуальныйПредприниматель",
      Покупатель: true,
      ПрочиеОтношения: true,
    });
    expect(s.posts).toEqual([]);
  });

  it.each([
    ["write.counterparty.create_partner", { name: "ZZ-TEST", relations: ["client"] }, "партнёров нет"],
    [
      "write.catalog.create_agreement",
      { name: "ZZ-TEST", side: "client", counterpartyRef: P },
      "соглашений нет",
    ],
  ])("%s — отказ с заменой, записей нет", async (name, args, says) => {
    const s = setup({ schema: "rtl30" });
    const r = await s.call(args, name);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(says);
    expect(s.posts).toEqual([]);
  });

  it("БП и УТ: relations не применяется и не меняет тело записи", async () => {
    const s = setup(withPartner());
    const plain = await s.call(base);
    const withRel = await s.call({ ...base, relations: ["client"] });
    expect(withRel.sc["payload"]).toEqual({
      ...(plain.sc["payload"] as Record<string, unknown>),
      Комментарий: (withRel.sc["payload"] as Record<string, unknown>)["Комментарий"],
    });
    expect(withRel.text).toContain("relations не применён");
  });
});

describe("create_contract в Рознице и УНФ", () => {
  it("владелец составной, номер и дата — свои поля; руководителя нет — в notes; запись = предпросмотр", async () => {
    const s = setup({ schema: "rtl30" });
    const args = {
      counterpartyRef: P,
      kind: "СПоставщиком",
      number: "ZZ-8",
      date: "2026-12-17",
      headName: "Иванов",
    };
    const preview = await s.call(args, "write.catalog.create_contract");
    expect(preview.isError, preview.text.slice(0, 400)).toBeFalsy();
    expect(preview.sc["payload"]).toMatchObject({
      Owner: P,
      Owner_Type: "StandardODATA.Catalog_Контрагенты",
      НомерДоговора: "ZZ-8",
      ДатаДоговора: "2026-12-17T00:00:00",
      ВидДоговора: "СПоставщиком",
    });
    expect(preview.sc["payload"]).not.toHaveProperty("Owner_Key");
    expect(preview.sc["payload"]).not.toHaveProperty("Номер");
    expect(preview.text).toContain("headName");
    const done = await s.call(
      { ...args, confirm: true, operationId: preview.sc["operationId"] },
      "write.catalog.create_contract",
    );
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Catalog_ДоговорыКонтрагентов"]);
    expect(s.posts[0]!.body).toMatchObject(preview.sc["payload"] as Record<string, unknown>);
    expect(s.fake.violations).toEqual([]);
  });
});

describe("банковский счёт и контактное лицо в Рознице и УНФ", () => {
  it("счёт: валюта — из карточки контрагента, вид «Расчетный», основной — «счёт по умолчанию»", async () => {
    const s = setup({ schema: "rtl30" });
    const args = { ownerRef: P, accountNumber: "40702810900000000002", bik: "044525350", makeMain: true };
    const preview = await s.call(args, "write.counterparty.create_bank_account");
    expect(preview.isError, preview.text.slice(0, 400)).toBeFalsy();
    expect(preview.sc["payload"]).toMatchObject({
      Owner: P,
      Owner_Type: "StandardODATA.Catalog_Контрагенты",
      ВидСчета: "Расчетный",
    });
    expect((preview.sc["payload"] as Record<string, unknown>)["ВалютаДенежныхСредств_Key"]).toBeTruthy();
    const done = await s.call(
      { ...args, confirm: true, operationId: preview.sc["operationId"] },
      "write.counterparty.create_bank_account",
    );
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.fake.requests.filter((q) => q.method === "PATCH").map((q) => q.resource)).toEqual([
      "Catalog_Контрагенты",
    ]);
    expect(s.fake.violations).toEqual([]);
  });

  it("контактное лицо: без makeMain — отказ (связь — неопубликованный регистр), записей нет", async () => {
    const s = setup({ schema: "rtl30" });
    const r = await s.call(
      { ownerRef: P, name: "ZZ-TEST Петров" },
      "write.counterparty.create_contact_person",
    );
    expect(r.isError).toBe(true);
    expect(r.text).toContain("makeMain");
    expect(s.posts).toEqual([]);
  });

  it("контактное лицо с makeMain: подтверждение совпадает с предпросмотром (метка в комментарии), должности нет — в notes", async () => {
    const s = setup({ schema: "rtl30", env: { ODATA_WRITE_OPERATION_MARKER: "true" } });
    const args = { ownerRef: P, name: "ZZ-TEST Петров", position: "Директор", makeMain: true };
    const preview = await s.call(args, "write.counterparty.create_contact_person");
    expect(preview.isError, preview.text.slice(0, 400)).toBeFalsy();
    expect(preview.text).toContain("position");
    const done = await s.call(
      { ...args, confirm: true, operationId: preview.sc["operationId"] },
      "write.counterparty.create_contact_person",
    );
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Catalog_КонтактныеЛица"]);
    const { Ref_Key: _ref, ...body } = s.posts[0]!.body;
    expect(body).toEqual(preview.sc["payload"]);
    expect(String(body["Комментарий"])).toMatch(/\[op:/);
    expect(s.fake.violations).toEqual([]);
  });
});

describe("номенклатура в Рознице и УНФ", () => {
  it("товар: тип Запас, признак Товар, ставка «20%» → Общая; запись = предпросмотр", async () => {
    const s = setup({ schema: "rtl30" });
    const args = { name: "ZZ-TEST фурнитура", article: "ZZ-1", vatRate: "20%", accountsFromRef: P };
    const preview = await s.call(args, "write.catalog.create_nomenclature");
    expect(preview.isError, preview.text.slice(0, 400)).toBeFalsy();
    expect(preview.sc["payload"]).toMatchObject({
      Description: "ZZ-TEST фурнитура",
      Артикул: "ZZ-1",
      ТипНоменклатуры: "Запас",
      ПризнакПредметаРасчета: "Товар",
      ВидСтавкиНДС: "Общая",
    });
    expect(preview.sc["payload"]).not.toHaveProperty("Услуга");
    const done = await s.call(
      { ...args, confirm: true, operationId: preview.sc["operationId"] },
      "write.catalog.create_nomenclature",
    );
    expect(done.isError, done.text.slice(0, 300)).toBeFalsy();
    expect(s.posts.map((p) => p.set)).toEqual(["Catalog_Номенклатура"]);
    expect(s.fake.violations).toEqual([]);
  });

  it("услуга без НДС; неизвестная ставка — отказ без записи", async () => {
    const s = setup({ schema: "rtl30" });
    const svc = await s.call(
      { name: "ZZ-TEST услуга", isService: true, vatRate: "Без НДС", accountsFromRef: P },
      "write.catalog.create_nomenclature",
    );
    expect(svc.sc["payload"]).toMatchObject({
      ТипНоменклатуры: "Услуга",
      ПризнакПредметаРасчета: "Услуга",
      ВидСтавкиНДС: "БезНДС",
    });
    const bad = await s.call(
      { name: "ZZ", vatRate: "18%", accountsFromRef: P },
      "write.catalog.create_nomenclature",
    );
    expect(bad.isError).toBe(true);
    expect(bad.text).toContain("не распознана");
    expect(s.posts).toEqual([]);
  });
});

describe("счета учёта номенклатуры Розницы (план счетов в OData не публикуется)", () => {
  it("без папки и образца — отказ с просьбой accountsFromRef, записей нет", async () => {
    const s = setup({ schema: "rtl30" });
    const r = await s.call({ name: "ZZ-TEST" }, "write.catalog.create_nomenclature");
    expect(r.isError).toBe(true);
    expect(r.text).toContain("accountsFromRef");
    expect(s.posts).toEqual([]);
  });

  it("образец: его счета — в теле записи", async () => {
    const s = setup({ schema: "rtl30" });
    const r = await s.call({ name: "ZZ-TEST", accountsFromRef: P }, "write.catalog.create_nomenclature");
    expect(r.isError, r.text.slice(0, 300)).toBeFalsy();
    const payload = r.sc["payload"] as Record<string, unknown>;
    expect(payload["СчетУчетаЗапасов_Key"]).toBeTruthy();
    expect(payload["СчетУчетаЗатрат_Key"]).toBeTruthy();
  });

  it("БП и УТ: accountsFromRef — отказ (счета там ставит 1С)", async () => {
    const s = setup();
    const r = await s.call(
      { name: "ZZ-TEST", accountsFromRef: P, kind: "Товар" },
      "write.catalog.create_nomenclature",
    );
    expect(r.isError).toBe(true);
    expect(r.text).toContain("только для Розницы");
  });
});
