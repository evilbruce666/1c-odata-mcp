import { afterEach, describe, expect, it, vi } from "vitest";
import { callServer } from "./helpers/call-tool.js";
import { fake1C, linkedRef } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF } from "./helpers/metadata-snapshot.js";
import { argsFor, manifest } from "./helpers/tool-args.js";

/**
 * «Данных нет» и «такого объекта нет» — разные ответы. Каждому инструменту чтения в каждый параметр-ссылку подставляется
 * объект, которого в базе нет: ответ обязан отказать или назвать его. Ноль без пояснения модель примет за факт.
 */
const DEAD = "deadbeef-0000-4000-8000-00000000dead";
const SETS: Record<string, string> = {
  counterpartyRef: "Catalog_Контрагенты",
  contractRef: "Catalog_ДоговорыКонтрагентов",
  partner: "Catalog_Партнеры",
  partners: "Catalog_Партнеры",
  items: "Catalog_Номенклатура",
  warehouses: "Catalog_Склады",
  managers: "Catalog_Пользователи",
  departments: "Catalog_СтруктураПредприятия",
  priceKinds: "Catalog_ВидыЦен",
  organizationRef: "Catalog_Организации",
};
const NAMED =
  /не наш[её]л|не найд|нет в базе|не проверено, есть ли|"(notFound|missing)":\[?|Под исключение не попала/;

const link = (value: unknown, name: string): unknown =>
  value === SNAPSHOT_REF
    ? linkedRef(SETS[name] ?? name)
    : Array.isArray(value)
      ? value.map((v) => link(v, name))
      : value;

afterEach(() => vi.unstubAllGlobals());
const reads = manifest.tools.filter((t) => t.name.startsWith("read."));

describe.each(["bp30", "ut11", "rtl30"] as const)("несуществующая ссылка названа: %s", (schema) => {
  it.each(reads.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
    const props = (tool.inputSchema.properties ?? {}) as Record<string, { type?: string }>;
    const base = Object.fromEntries(Object.entries(argsFor(tool)).map(([k, v]) => [k, link(v, k)]));
    const silent: string[] = [];
    for (const [param, s] of Object.entries(props)) {
      const list = param in SETS && s.type === "array";
      if (!list && !(param in SETS) && !/Ref$/.test(param)) continue;
      const fake = fake1C({ READ_ONLY: "true" }, { linked: true, schema });
      const r = await callServer(fake.ctx, name, { ...base, [param]: list ? [DEAD] : DEAD });
      const text = (r.content ?? []).map((c) => c.text).join("");
      if (!r.isError && !NAMED.test(text)) silent.push(param);
    }
    expect(silent, "ответ не отличить от «данных нет»").toEqual([]);
  });
});
