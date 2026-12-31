import { afterEach, describe, expect, it, vi } from "vitest";
import { MONEY_DOCS } from "../src/tools/trade-money.js";
import { SALES_DOCS } from "../src/tools/trade-sales.js";
import { STOCK_DOCS } from "../src/tools/trade-warehouse.js";
import { gateRow } from "./helpers/gate-matrix.js";

/**
 * Отказ записи называет настоящую причину. Прежние тесты проверяли запись на полной схеме, а отказ — на базе чужой
 * конфигурации; своя конфигурация без одного объекта (#77) не проверялась, и отказ «только для Бухгалтерии» прошёл.
 * Здесь каждый нужный объект прячется по очереди, а инструменты берутся все, какие есть в сервере.
 */
const NOT_SUPPORTED =
  /поддерживается только для Бухгалтерии|для неё не поддержан|не поддержан для объекта|Управление нашей фирмой пока не поддержан/;
const ABSENT = /отсутствуют в доступной OData-схеме|не опубликован/;
const STOCK_AND_SALES = [
  "AccumulationRegister_ТоварыНаСкладах",
  "AccumulationRegister_ВыручкаИСебестоимостьПродаж",
];
const TRADE = [
  "Catalog_Контрагенты",
  "Catalog_Партнеры",
  "Catalog_Номенклатура",
  "Catalog_ВидыНоменклатуры",
  "Catalog_УпаковкиЕдиницыИзмерения",
  "Catalog_ВидыЦен",
  "Document_УстановкаЦенНоменклатуры",
  "Document_СборкаТоваров",
  "Document_ВзаимозачетЗадолженности",
  "Document_АвансовыйОтчет",
  "Document_ОтчетКомитенту",
  "Document_КорректировкаРеализации",
  "Document_КорректировкаПриобретения",
  ...Object.values(SALES_DOCS),
  ...Object.values(MONEY_DOCS),
  ...Object.values(STOCK_DOCS),
];
const RETAIL = [
  "Catalog_Контрагенты",
  "Catalog_Номенклатура",
  "Catalog_ДоговорыКонтрагентов",
  "Catalog_БанковскиеСчета",
  "Catalog_КонтактныеЛица",
  "Document_УстановкаЦенНоменклатуры",
  "Catalog_ВидыЦен",
  "InformationRegister_ЦеныНоменклатуры",
  "Document_КомплектацияЗапасов",
  "Document_ПриходнаяНакладная",
  "Document_РасходнаяНакладная",
  "Document_ЗаказПокупателя",
  "Document_СчетНаОплату",
  "Document_ПоступлениеВКассу",
  "Document_РасходСоСчета",
  "Document_ПеремещениеЗапасов",
];
/** Общие инструменты: сам спрятанный объект и один всегда опубликованный — чтобы видеть и чужие отказы. */
const setsFor = (hidden: string, control: string) => [...new Set([hidden, control])];

afterEach(() => vi.restoreAllMocks());

describe("каждый нужный объект спрятан по очереди: отказ называет его, а не конфигурацию", () => {
  const cases = [
    ...TRADE.flatMap((h) => [
      ["ut11", h, [] as string[]] as const,
      ["ut11", h, STOCK_AND_SALES] as const,
      ["ka26", h, [] as string[]] as const,
      ["ka26", h, ["AccountingRegister_Хозрасчетный"]] as const,
    ]),
    ...RETAIL.map((h) => ["rtl30", h, [] as string[]] as const),
  ];
  it.each(cases)("%s без %s (ещё нет: %j)", async (schema, hidden, more) => {
    const control = schema === "rtl30" ? "Document_СписаниеЗапасов" : "Document_ЗаказКлиента";
    const sets = setsFor(hidden, control);
    const full = await gateRow(schema, [], sets);
    const row = await gateRow(schema, [hidden, ...more], sets);
    const wrong: string[] = [];
    let named = 0;
    for (const [key, cell] of Object.entries(row)) {
      expect(cell.writes, key).toBe(0);
      if (NOT_SUPPORTED.test(cell.text) && !NOT_SUPPORTED.test(full[key]!.text)) wrong.push(key);
      if (cell.isError && ABSENT.test(cell.text) && cell.text.includes(hidden)) named++;
    }
    expect(wrong).toEqual([]);
    expect(named).toBeGreaterThan(0);
  });
});

describe("объект опубликован, но устроен иначе (другой релиз): отказ называет поля", () => {
  it.each([
    ["ut11", "Document_СчетНаОплатуКлиенту", "Партнер_Key", "write.sales.create_invoice"],
    ["ka26", "Document_СчетНаОплатуКлиенту", "Партнер_Key", "write.sales.create_invoice"],
    ["ut11", "Document_РеализацияТоваровУслуг", "Статус", "write.sales.create_shipment"],
    [
      "ut11",
      "Document_ПоступлениеБезналичныхДенежныхСредств",
      "ПроведеноБанком",
      "write.money.create_payment",
    ],
    ["ut11", "Document_ПеремещениеТоваров_Товары", "КоличествоУпаковок", "write.warehouse.create_transfer"],
    ["ut11", "Catalog_Контрагенты", "Партнер_Key", "write.counterparty.create_counterparty"],
    ["ut11", "Catalog_ВидыЦен", "ВалютаЦены_Key", "write.pricing.create_price_setting"],
    ["ut11", "Document_АвансовыйОтчет", "ПодотчетноеЛицо_Key", "write.money.create_advance_report"],
    ["rtl30", "InformationRegister_ЦеныНоменклатуры", "Актуальность", "write.pricing.create_price_setting"],
  ] as const)("%s: у %s нет %s — %s", async (schema, set, field, tool) => {
    const row = await gateRow(schema, [], ["Document_ЗаказКлиента"], { set, fields: [field] });
    const cell = row[tool]!;
    expect(cell.isError).toBe(true);
    expect(cell.writes).toBe(0);
    expect(cell.text).toContain("устроен не так");
    expect(cell.text).toContain(field);
    expect(cell.text).toContain("Ничего не записано");
    expect(cell.text).not.toMatch(NOT_SUPPORTED);
  });
});

describe("чужая конфигурация: отказ прежний, без совета что-то опубликовать", () => {
  it("УТ и КА: группа контрагентов и настройка счетов — инструмент не для них", async () => {
    for (const schema of ["ut11", "ka26"] as const) {
      const row = await gateRow(schema, [], ["Document_ЗаказКлиента"]);
      for (const name of ["write.counterparty.create_group", "write.accounting.set_settlement_settings"]) {
        expect(row[name]!.isError, `${schema} ${name}`).toBe(true);
        expect(row[name]!.text).toMatch(NOT_SUPPORTED);
        expect(row[name]!.text).not.toContain("опубликуйте");
      }
    }
  });

  // Ревью 25.12: отказ советовал опубликовать заявку ради инструмента, который в УТ откажет и с ней.
  it.each([
    [
      "write.money.create_payout_order",
      "Document_ЗаявкаНаРасходованиеДенежныхСредств",
      "create_payment_request",
    ],
    ["write.sales.create_services_act", "Document_РеализацияТоваровУслуг", "create_act"],
    ["write.purchase.create_supplier_invoice", "Document_ПриобретениеТоваровУслуг", "create_purchase"],
  ])("%s в УТ и КА без %s: называет замену, а не публикацию", async (tool, hidden, instead) => {
    for (const schema of ["ut11", "ka26"] as const) {
      const cell = (await gateRow(schema, [hidden], ["Document_ЗаказКлиента"]))[tool]!;
      expect(cell.isError).toBe(true);
      expect(cell.text).toContain(instead);
      expect(cell.text).not.toMatch(ABSENT);
      expect(cell.writes).toBe(0);
    }
  });

  it("Бухгалтерия без регистра бухгалтерии: отказ называет регистр и не принимает её за УТ", async () => {
    const row = await gateRow("bp30", ["AccountingRegister_Хозрасчетный"], ["Document_СчетФактураВыданный"]);
    // Часть инструментов отказывает сама, до или после защиты (номер ГТД, цены Бухгалтерии) — здесь отказы защиты.
    const gate = Object.entries(row).filter(([, c]) => NOT_SUPPORTED.test(c.text));
    expect(gate.length).toBeGreaterThan(30);
    for (const [key, cell] of gate) {
      expect(cell.isError, key).toBe(true);
      expect(cell.text, key).toContain("не опубликован регистр бухгалтерии «Хозрасчётный»");
      expect(cell.text, key).not.toContain("Управление торговлей");
    }
    expect(Object.values(row).filter((c) => c.writes)).toEqual([]);
  });

  // Ревью 26.12: общая правка справочников УТ открылась и здесь — матрица подавала ей пустые поля и только предпросмотр.
  it("Бухгалтерия без регистра бухгалтерии: подтверждённая правка справочника ничего не пишет", async () => {
    const sets = [
      "Catalog_Организации",
      "Catalog_Контрагенты",
      "Catalog_ДоговорыКонтрагентов",
      "Catalog_Номенклатура",
      "Catalog_ФизическиеЛица",
      "Catalog_Склады",
      "Catalog_ВидыНоменклатуры",
      "Catalog_НомераГТД",
    ];
    const hidden = ["AccountingRegister_Хозрасчетный", "AccountingRegister_Хозрасчетный_RecordType"];
    const row = await gateRow("bp30", hidden, sets, undefined, true);
    for (const set of sets) {
      const cell = row[`write.entity.update_entity ${set}`]!;
      expect(cell.isError, set).toBe(true);
      expect(cell.text, set).toMatch(NOT_SUPPORTED);
      expect(cell.writes, set).toBe(0);
    }
  });

  // Допуск и проверка реквизитов решают по одному признаку: УТ и КА с неполным «Составом OData» — тоже УТ и КА.
  it.each([
    ["ut11", STOCK_AND_SALES],
    ["ka26", ["AccountingRegister_Хозрасчетный"]],
    ["ka26", ["AccountingRegister_Хозрасчетный", ...STOCK_AND_SALES]],
  ] as const)("%s без %j: ИНН организации общей правкой не записать", async (schema, hidden) => {
    const row = await gateRow(schema, hidden, ["Catalog_Организации"], undefined, true);
    const cell = row["write.entity.update_entity Catalog_Организации"]!;
    expect(cell.text).toContain("update_organization");
    expect(cell.writes).toBe(0);
  });
});
