import { afterEach, describe, expect, it, vi } from "vitest";
import { withAllowedOnly } from "../src/odata/allowed-only.js";
import { fromHttpStatus } from "../src/odata/errors.js";
import { parseConfig } from "../src/config/env.js";
import { callServer } from "./helpers/call-tool.js";
import { fake1C, type FakeSchema } from "./helpers/fake-1c.js";
import { CREATE_CASES } from "./helpers/metadata-snapshot.js";
import { argsFor, manifest } from "./helpers/tool-args.js";

/** Доступ на уровне записей (RLS): ответы — как у живой КА 2.6 (02.01.2027) под пользователем одной организации. */
const DENIED = JSON.stringify({
  "odata.error": { code: "20", message: { lang: "ru", value: "Доступ запрещен" } },
});
const ALLOWED_SCHEMAS: FakeSchema[] = ["bp30", "ut11", "ka26", "rtl30"];

/** 1С с RLS: список и виртуальная таблица без allowedOnly — 401, $inlinecount вместе с ним — 500; по ключу — как обычно. */
function rls(schema: FakeSchema, env: Record<string, string> = {}) {
  const fake = fake1C({ READ_ONLY: "true", ODATA_RETRIES: "0", ...env }, { schema });
  const inner = globalThis.fetch;
  const paths: string[] = [];
  vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) => {
    const at = decodeURIComponent(String(url));
    const path = at.replace(/^.*?standard\.odata\//, "");
    if ((init?.method ?? "GET") !== "GET" || path.startsWith("$metadata") || path.startsWith("?"))
      return inner(url, init);
    paths.push(path);
    const resource = path.split("?")[0]!;
    const list = !resource.endsWith(")") || resource.includes("/");
    const allowed = /[?&]allowedOnly=true/.test(path);
    if (list && !allowed) return new Response(DENIED, { status: 401 });
    if (allowed && path.includes("$inlinecount"))
      return new Response(DENIED.replace("20", "-1"), { status: 500 });
    return inner(String(url).replace(/[?&]allowedOnly=true/, ""), init);
  });
  return { ...fake, paths };
}
const textOf = (r: { content?: Array<{ text: string }> }) => (r.content ?? []).map((c) => c.text).join("\n");
afterEach(() => vi.unstubAllGlobals());

it("параметр добавляется к спискам и виртуальным таблицам, но не к объекту по ключу и схеме", () => {
  expect(withAllowedOnly("Catalog_Склады?$format=json")).toBe("Catalog_Склады?$format=json&allowedOnly=true");
  expect(withAllowedOnly("Catalog_Склады")).toBe("Catalog_Склады?allowedOnly=true");
  expect(withAllowedOnly("AccumulationRegister_Х/Balance(Period=datetime'2026-01-01')?$top=1")).toBe(
    "AccumulationRegister_Х/Balance(Period=datetime'2026-01-01')?$top=1&allowedOnly=true",
  );
  expect(withAllowedOnly("Catalog_Склады?$top=1&$inlinecount=allpages")).toBe(
    "Catalog_Склады?$top=1&allowedOnly=true",
  );
  for (const same of ["Catalog_Склады(guid'x')?$format=json", "$metadata", "?$format=json"])
    expect(withAllowedOnly(same)).toBe(same);
});

describe("401 «нет прав» — не «неверный пароль»", () => {
  it("тело с ошибкой OData — права, пустое — пароль", () => {
    const rights = fromHttpStatus(401, "u", DENIED);
    expect(rights).toMatchObject({ kind: "auth", denied: true });
    expect(rights.message).toContain("логин и пароль верны");
    for (const body of ["", undefined, "<html>401</html>"])
      expect(fromHttpStatus(401, "u", body)).toMatchObject({ kind: "auth", denied: false });
  });

  it("без режима отказ называет объект, причину и настройку", async () => {
    const { ctx } = rls("ut11");
    const r = await callServer(ctx, "read.catalog.list_warehouses", {});
    expect(r.isError).toBe(true);
    expect(textOf(r)).toContain("Нет прав в 1С");
    expect(textOf(r)).toContain("ALLOWED_ONLY=true");
    expect(textOf(r)).toMatch(/Catalog_Склады/);
  });
});

const ON = { ODATA_ALLOWED_ONLY: "true" };
const reads = manifest.tools.filter((t) => t.name.startsWith("read."));
const NO_ROWS = /system\.(list_databases|health_check)|schema\.(list_entities|describe_entity)/;

describe.each(ALLOWED_SCHEMAS)("режим включён, %s", (schema) => {
  it.each(reads.map((t) => [t.name, t] as const))(
    "%s: каждый список — с allowedOnly, ответ это называет",
    async (name, tool) => {
      const plain = await callServer(fake1C({ READ_ONLY: "true" }, { schema }).ctx, name, argsFor(tool));
      vi.unstubAllGlobals();
      const { ctx, paths } = rls(schema, ON);
      const r = await callServer(ctx, name, argsFor(tool));
      // Отказ по другой причине (не та конфигурация) — одинаковый в обоих режимах.
      expect(!!r.isError, textOf(r).slice(0, 300)).toBe(!!plain.isError);
      for (const p of paths) expect(p, "счёт строк").not.toContain("$inlinecount");
      if (r.isError) return;
      const named = /Показаны только записи, доступные подключению/.test(textOf(r));
      expect(named, textOf(r).slice(0, 300)).toBe(!NO_ROWS.test(name));
      if (named) expect(r.structuredContent?.["allowedOnly"]).toBe(true);
    },
  );
});

it("выключен: ни параметра, ни заметки", async () => {
  const fake = fake1C({ READ_ONLY: "true" }, { schema: "ut11" });
  const r = await callServer(fake.ctx, "read.catalog.list_warehouses", {});
  expect(textOf(r)).not.toContain("Показаны только записи");
  expect(JSON.stringify(fake.requests)).not.toContain("allowedOnly");
});

it("проверки записи читают без режима: скрытый дубль не пропускается молча", async () => {
  for (const [name, args] of CREATE_CASES) {
    const { ctx, paths } = rls("bp30", ON);
    await callServer(ctx, name, args);
    expect(
      paths.filter((p) => p.includes("allowedOnly")),
      name,
    ).toEqual([]);
  }
});

it("прочитанное под RLS не попадает в проверки записи через кэш", async () => {
  const { ctx, paths } = rls("bp30", ON);
  await callServer(ctx, "read.system.list_organizations", {});
  const before = paths.length;
  const [name, args] = CREATE_CASES.find(([n]) => n === "write.sales.create_invoice")!;
  await callServer(ctx, name, { ...args, organization: "Synthetic" });
  const organizations = paths.slice(before).filter((p) => p.startsWith("Catalog_Организации?"));
  expect(organizations.length).toBeGreaterThan(0);
});

it("настройка: своя у каждой базы, опечатка и общая при нескольких базах названы", () => {
  const db = (n: string) => ({
    [`ODATA_DB_${n}_BASE_URL`]: "https://h.invalid/a/",
    [`ODATA_DB_${n}_USERNAME`]: n,
  });
  const cfg = parseConfig({
    ...db("SKLAD"),
    ...db("BUH"),
    ODATA_DB_SKLAD_ALLOWED_ONLY: "true",
    ODATA_DB_BUH_ALLOWED_ONLY: "да",
    ODATA_ALLOWED_ONLY: "true",
  });
  expect(Object.fromEntries(cfg.connections.map((c) => [c.name, !!c.allowedOnly]))).toEqual({
    sklad: true,
    buh: false,
  });
  expect(cfg.warnings.join("\n")).toContain("ODATA_DB_BUH_ALLOWED_ONLY=да");
  expect(cfg.warnings.join("\n")).toContain("ODATA_ALLOWED_ONLY не действует");
});

describe("находки ревью", () => {
  const ORG = (name: string, n: number) => ({
    Ref_Key: `11111111-0000-4000-8000-00000000000${n}`,
    Description: name,
  });
  const reading = (rows: () => object[]) =>
    fake1C({ READ_ONLY: "true", ...ON }, {
      data: (q: { base: string; fn?: string }) =>
        q.base === "Catalog_Организации" && !q.fn ? rows() : undefined,
    } as never);

  it("логин 1С в ответах не называется", async () => {
    const r = await callServer(reading(() => [ORG("Альфа", 1)]).ctx, "read.system.list_organizations", {});
    expect(textOf(r)).toContain("доступные подключению «");
    expect(JSON.stringify(r)).not.toMatch(/доступн[^.]*пользовател/);
  });

  it("«не найдено» под ограничением предупреждает, что объект мог быть закрыт", async () => {
    const r = await callServer(reading(() => [ORG("Альфа", 1)]).ctx, "read.analytics.get_cash_balance", {
      organization: "Бета",
    });
    expect(r.isError).toBe(true);
    expect(textOf(r)).toContain("«не найдено» и «всё в порядке» относятся только к ним");
  });

  it("неизвестная база — обычный отказ, заметка его не роняет", async () => {
    const r = await callServer(reading(() => []).ctx, "read.system.list_organizations", {
      database: "нет-такой",
    });
    expect(textOf(r)).toContain("не настроена");
    expect(textOf(r)).not.toContain("доступные подключению");
  });

  it("организацию открыли — находится через полминуты, а не через 10 минут; сброс кэша задевает оба режима", async () => {
    const { lookupWithRefresh, cached, invalidate } = await import("../src/odata/cache.js");
    const { withRestrictedReads } = await import("../src/odata/allowed-only.js");
    const owner = { cfg: { allowedOnly: true } };
    let rows = ["Альфа"];
    let at = 0;
    const find = () =>
      withRestrictedReads(() =>
        lookupWithRefresh(
          owner,
          "orgs",
          async () => rows,
          (v) => v.includes("Бета"),
          (found) => !found,
          () => at,
        ),
      );
    expect(await find()).toBe(false);
    rows = ["Альфа", "Бета"];
    at = 31_000;
    expect(await find()).toBe(true);
    const read = () => cached(owner, "orgs", async () => rows.join());
    invalidate(owner, "orgs");
    rows = ["Гамма"];
    expect([await read(), await withRestrictedReads(read)]).toEqual(["Гамма", "Гамма"]);
  });

  it("data_freshness по всем базам предупреждает, даже если ограничена не база по умолчанию", async () => {
    const db = (n: string) => ({
      [`ODATA_DB_${n}_BASE_URL`]: "https://fake-1c.invalid/odata/standard.odata/",
      [`ODATA_DB_${n}_USERNAME`]: n,
      [`ODATA_DB_${n}_PASSWORD`]: "p",
    });
    const fake = fake1C({ READ_ONLY: "true" });
    const { ServerContext } = await import("../src/context.js");
    const ctx = new ServerContext(parseConfig({ ...db("A"), ...db("B"), ODATA_DB_B_ALLOWED_ONLY: "true" }));
    expect(fake.violations).toEqual([]);
    expect(textOf(await callServer(ctx, "read.system.data_freshness", {}))).toContain(
      "доступные подключению «b»",
    );
  });
});

it("отказ в правах узнаётся в JSON и XML, на любом языке; страница прокси — нет", () => {
  const xml =
    '<m:error xmlns:m="http://schemas.microsoft.com/ado/2007/08/dataservices/metadata"><m:code>20</m:code><m:message>Доступ запрещен</m:message></m:error>';
  for (const body of [DENIED, xml, DENIED.replace("Доступ запрещен", "Access denied")])
    expect(fromHttpStatus(401, "u", body).denied, body).toBe(true);
  for (const body of ["", "<html><body>Error 401: Доступ запрещен</body></html>", "Unauthorized"])
    expect(fromHttpStatus(401, "u", body).denied, body).toBe(false);
});
