import { afterEach, describe, expect, it, vi } from "vitest";
import { runCheck } from "../src/cli/check.js";
import { parseConfig } from "../src/config/env.js";
import { runtimeNotice } from "../src/runtime.js";
import { callServer, callTool } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF } from "./helpers/metadata-snapshot.js";

const base = (tag: string) => ({
  [`ODATA_DB_${tag}_BASE_URL`]: `https://1c.example/${tag}/odata/standard.odata/`,
  [`ODATA_DB_${tag}_USERNAME`]: "u",
  [`ODATA_DB_${tag}_PASSWORD`]: "p",
});
const two = { ...base("IP"), ...base("OOO") };

afterEach(() => vi.unstubAllGlobals());

describe("сомнительные настройки", () => {
  it("называются, а запуск и поведение прежние", () => {
    const cfg = parseConfig({
      ...two,
      ODATA_DEFAULT_DB: "opp",
      ODATA_BASE_URL: "https://1c.example/old/odata/standard.odata/",
      ODATA_DB_IP_WRITABLE: "True",
    });
    expect(cfg.defaultName).toBe("ip");
    expect(cfg.connections.map((c) => [c.name, c.writable])).toEqual([
      ["ip", false],
      ["ooo", false],
    ]);
    expect(cfg.warnings).toEqual([
      expect.stringContaining("ODATA_DEFAULT_DB=opp: такой базы нет (есть: ip, ooo)"),
      expect.stringContaining("ODATA_BASE_URL не действует"),
      expect.stringContaining("ODATA_DB_IP_WRITABLE=True"),
    ]);
  });

  it("верные и пустые значения предупреждений не дают", () => {
    const cfg = parseConfig({
      ...two,
      ODATA_DEFAULT_DB: "OOO",
      ODATA_BASE_URL: "",
      ODATA_DB_IP_WRITABLE: "true",
      ODATA_DB_OOO_WRITABLE: "",
    });
    expect(cfg.warnings).toEqual([]);
    expect(cfg.defaultName).toBe("ooo");
  });

  it("--check и health_check их показывают", async () => {
    const lines: string[] = [];
    vi.stubGlobal("fetch", async () => {
      throw new TypeError("fetch failed", { cause: { code: "ECONNREFUSED" } });
    });
    await runCheck(["--check"], { ...two, ODATA_DEFAULT_DB: "opp", ODATA_RETRIES: "0" }, (l) =>
      lines.push(l),
    );
    const text = lines.join("\n");
    expect(text).toContain("Внимание: ODATA_DEFAULT_DB=opp");
    expect(text).toContain("соединение отклонено");
    vi.unstubAllGlobals();
    const fake = fake1C({ READ_ONLY: "true", ODATA_WRITABLE: "yes" });
    const r = await callServer(fake.ctx, "read.system.health_check", {});
    expect(r.structuredContent?.["configWarnings"]).toEqual([expect.stringContaining("ODATA_WRITABLE=yes")]);
  });
});

describe("версия Node.js", () => {
  it("на 22 — предупреждение с датой, на 24 и новее его нет", () => {
    expect(runtimeNotice("22.12.0")).toContain("30.04.2027");
    expect(runtimeNotice("24.0.0")).toBeUndefined();
    expect(runtimeNotice("26.1.0")).toBeUndefined();
  });
});

describe("нет связи с 1С", () => {
  it.each([
    ["ENOTFOUND", "имя сервера не найдено"],
    ["ECONNREFUSED", "соединение отклонено"],
    ["DEPTH_ZERO_SELF_SIGNED_CERT", "сертификат сервера не принят"],
  ])("%s: причина словами и что делать, без адреса базы", async (code, text) => {
    const fake = fake1C({ READ_ONLY: "true", ODATA_RETRIES: "0" });
    vi.stubGlobal("fetch", async () => {
      throw new TypeError("fetch failed", { cause: { code } });
    });
    const r = await callServer(fake.ctx, "read.system.health_check", {});
    expect(r.isError).toBe(true);
    const message = r.content![0]!.text;
    expect(message).toContain(text);
    expect(message).toContain("--check");
    expect(message).not.toMatch(/fetch failed|https?:/);
  });
});

describe("параметры Бухгалтерии в Управлении торговлей", () => {
  it("реализация: отброшенные счета названы в заметке", async () => {
    const ref = SNAPSHOT_REF;
    const { result } = await callTool(
      "write.sales.create_shipment",
      {
        counterpartyRef: ref,
        contractRef: ref,
        agreementRef: ref,
        warehouse: ref,
        vatTaxation: "ПродажаНеОблагаетсяНДС",
        incomeAccount: "90.01.1",
        lines: [{ nomenclatureRef: ref, quantity: 1, price: 10, expenseAccount: "90.02.1" }],
      },
      undefined,
      "ut11",
    );
    expect(result.isError, result.content?.[0]?.text).toBeFalsy();
    const notes = (result.structuredContent!["notes"] as string[]).join("\n");
    expect(notes).toContain("Не применены: incomeAccount, lines[].expenseAccount");
  });
});
