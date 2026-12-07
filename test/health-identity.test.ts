import { afterEach, describe, expect, it, vi } from "vitest";
import { publicationOf } from "../src/tools/meta.js";
import { callTool } from "./helpers/call-tool.js";

/**
 * Какая это база и под каким пользователем: интеграция (бот) переходит с тестовой публикации на рабочую и должна
 * убедиться, что подключилась к ожидаемой, — по имени публикации, логину и ИНН организаций.
 */
afterEach(() => vi.unstubAllGlobals());

const ORGS = [
  { Ref_Key: "33333333-3333-4333-8333-333333333331", Description: "ООО «Пример»", ИНН: "7700000001" },
  { Ref_Key: "33333333-3333-4333-8333-333333333332", Description: "ИП Образцов", ИНН: "" },
];

describe("health_check: публикация, логин, организации", () => {
  it("отдаёт логин без пароля и организации с ИНН", async () => {
    const { result } = await callTool("read.system.health_check", {}, (q) =>
      q.base === "Catalog_Организации" ? ORGS : undefined,
    );
    expect(result.isError).toBeFalsy();
    const s = result.structuredContent!;
    expect(s["login"]).toBe("u");
    expect(JSON.stringify(s)).not.toMatch(/password|пароль/i);
    expect(s["organizations"]).toEqual([
      { name: "ООО «Пример»", inn: "7700000001" },
      { name: "ИП Образцов" },
    ]);
  });

  it("сбой справочника организаций — проверка соединения всё равно проходит, без organizations", async () => {
    const { result } = await callTool("read.system.health_check", {}, undefined, undefined, [
      "Catalog_Организации",
    ]);
    expect(result.isError).toBeFalsy();
    expect(result.structuredContent).not.toHaveProperty("organizations");
    expect(result.structuredContent!["status"]).toBe("ok");
  });

  it.each([
    ["http://10.0.0.1/utm/odata/standard.odata/", "utm"],
    ["https://host.example/base/Торговля/odata/standard.odata", "Торговля"],
    ["https://host.example/%D0%A3%D0%A2/odata/standard.odata/", "УТ"],
    ["https://fake-1c.invalid/odata/standard.odata/", undefined],
    ["не адрес", undefined],
  ])("publicationOf(%s) = %s", (url, name) => {
    expect(publicationOf(url)).toBe(name);
  });
});
