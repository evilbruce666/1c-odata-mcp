import { afterEach, describe, expect, it, vi } from "vitest";
import { callServer } from "./helpers/call-tool.js";
import { fake1C, linkedRef, ORG_ACCOUNT, type Family, type FakeSchema } from "./helpers/fake-1c.js";
import { CREATE_CASES, SNAPSHOT_REF } from "./helpers/metadata-snapshot.js";
import { argsFor, manifest, TRADE_CASES } from "./helpers/tool-args.js";

/**
 * Поддельная 1С с двумя независимыми семьями объектов: у каждой свои контрагент, договор, счёт, организация и документы
 * (FakeOptions.linked). Во всякий параметр-ссылку всякого инструмента записи подставляется объект второй семьи.
 * Принят — либо ошибка, либо строка в ANY_OWNER с причиной.
 *
 * Раньше у всех объектов подделки была одна ссылка: владелец совпадал всегда, и чужой договор тесты увидеть не могли.
 */
const ANY_OWNER: Record<string, string> = {
  agreementRef: "предупреждение, а не отказ: 1С такое проводит (trade-ownership.test.ts)",
  seriesRef: "серия — характеристика товара, владельца-контрагента у неё нет",
  characteristicRef: "проверяется по товару: test/characteristic",
  baseDocumentRef: "организация, контрагент и договор берутся из самого основания",
  partnerRef: "в Бухгалтерии не применяется и назван",
};

const targets = (schema: FakeSchema): Record<string, string> => {
  const trade = schema === "ut11" || schema === "ka26";
  return {
    organization: "Catalog_Организации",
    counterpartyRef: "Catalog_Контрагенты",
    ownerRef: "Catalog_Контрагенты",
    contractRef: "Catalog_ДоговорыКонтрагентов",
    nomenclatureRef: "Catalog_Номенклатура",
    warehouse: schema === "rtl30" ? "Catalog_СтруктурныеЕдиницы" : "Catalog_Склады",
    partnerRef: "Catalog_Партнеры",
    agreementRef: "Catalog_СоглашенияСКлиентами",
    cashflowItemRef: "Catalog_СтатьиДвиженияДенежныхСредств",
    cashflowItem: "Catalog_СтатьиДвиженияДенежныхСредств",
    orgBankAccount: trade ? "Catalog_БанковскиеСчетаОрганизаций" : ORG_ACCOUNT,
    counterpartyAccountRef: "Catalog_БанковскиеСчета",
    supplierBankAccountRef: "Catalog_БанковскиеСчета",
    characteristicRef: "Catalog_ХарактеристикиНоменклатуры",
    seriesRef: "Catalog_СерииНоменклатуры",
    dealRef: "Catalog_СделкиСКлиентами",
    basisRef: "Document",
    baseDocumentRef: "Document",
    inventoryRef: "Document",
    invoiceRef: "Document",
    orderRef: "Document",
  };
};
/** Параметры, у которых есть владелец. Склад, статья и номенклатура общие для всех. */
const OWNED = [
  "contractRef",
  "orgBankAccount",
  "counterpartyAccountRef",
  "supplierBankAccountRef",
  "agreementRef",
  "basisRef",
  "baseDocumentRef",
  "inventoryRef",
  "invoiceRef",
  "orderRef",
  "dealRef",
  "characteristicRef",
  "seriesRef",
  "partnerRef",
];
const SUPPLIER = /purchase|to_supplier/;

type Row = Record<string, unknown>;
function link(schema: FakeSchema, tool: string, value: unknown, name = ""): unknown {
  if (value === SNAPSHOT_REF) return refFor(schema, tool, name, 1);
  if (Array.isArray(value)) return value.map((v) => link(schema, tool, v, name));
  if (value && typeof value === "object")
    return Object.fromEntries(Object.entries(value).map(([k, v]) => [k, link(schema, tool, v, k)]));
  return value;
}
const refFor = (schema: FakeSchema, tool: string, name: string, n: Family): string =>
  linkedRef(
    name === "agreementRef" && SUPPLIER.test(tool)
      ? "Catalog_СоглашенияСПоставщиками"
      : (targets(schema)[name] ?? name),
    n,
  );

async function run(schema: FakeSchema, name: string, args: Row) {
  const fake = fake1C({ READ_ONLY: "true" }, { linked: true, schema });
  const r = await callServer(fake.ctx, name, args);
  return { error: !!r.isError, text: r.content?.map((c) => c.text).join("") ?? "" };
}

afterEach(() => vi.unstubAllGlobals());
const writes = manifest.tools.filter((t) => t.name.startsWith("write."));
const create = Object.fromEntries(CREATE_CASES) as Record<string, Row>;
/** Обязаны дойти до предпросмотра со своими объектами — иначе отказ на чужих ничего не доказывает. */
const MUST: Record<string, readonly string[]> = {
  bp30: CREATE_CASES.map(([name]) => name),
  ut11: [
    "write.sales.create_invoice",
    "write.sales.create_shipment",
    "write.sales.create_customer_order",
    "write.purchase.create_purchase",
    "write.purchase.create_supplier_order",
    "write.warehouse.create_return_from_customer",
    "write.warehouse.create_return_to_supplier",
    "write.money.create_payment",
    "write.money.create_bank_writeoff",
  ],
};

describe.each(["bp30", "ut11"] as const)("чужой объект не принимается молча: %s", (schema) => {
  it.each(writes.map((t) => [t.name, t] as const))("%s", async (name, tool) => {
    const props = (tool.inputSchema.properties ?? {}) as Record<string, { items?: { properties?: Row } }>;
    const raw = (schema === "ut11" ? TRADE_CASES[name] : undefined) ?? create[name] ?? argsFor(tool);
    const base: Row = {
      ...(link(schema, name, raw) as Row),
      ...("organization" in props ? { organization: linkedRef("Catalog_Организации") } : {}),
    };
    const own = await run(schema, name, base);
    if (own.error) {
      expect(MUST[schema], own.text.slice(0, 250)).not.toContain(name);
      return;
    }
    const accepted: string[] = [];
    const places = [
      ...Object.keys(props).map((k) => ["", k] as const),
      ...Object.keys(props["lines"]?.items?.properties ?? {}).map((k) => ["lines[].", k] as const),
    ].filter(([, k]) => OWNED.includes(k) && !(k in ANY_OWNER));
    for (const [where, param] of places) {
      const foreign = refFor(schema, name, param, 2);
      const args = where
        ? { ...base, lines: (base["lines"] as Row[]).map((l) => ({ ...l, [param]: foreign })) }
        : { ...base, [param]: foreign };
      const r = await run(schema, name, args);
      // Не применённый параметр назван — чужого в документе нет.
      const named = /Не применены: [^—]*/.exec(r.text)?.[0].includes(param);
      if (!r.error && !named) accepted.push(`${where}${param}`);
    }
    expect(accepted, "чужой объект принят").toEqual([]);
  });
});
