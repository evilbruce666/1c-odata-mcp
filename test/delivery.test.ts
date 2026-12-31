import { afterEach, describe, expect, it, vi } from "vitest";
import { EMPTY, g, mini1C, type Row } from "./helpers/mini-1c.js";

/**
 * Точки доставки и доставка в документах (#77). Поля и правила — с живой КА 2.6 (31.12.2026): без варианта планирования
 * 1С документ не записывает; если доставку планирует сам документ, не проводит без точки, зоны, точки и зоны склада.
 */
afterEach(() => vi.unstubAllGlobals());

const POINTS = "Catalog_ТочкиДоставки";
const CREATE = "write.catalog.create_delivery_point";
const EDIT = "write.entity.update_entity";
const ORDER = "write.sales.create_customer_order";
const SHIP = "write.sales.create_shipment";
const [ORG, WH, PARTNER, OTHER, CP, CARRIER] = [1, 2, 3, 4, 5, 6].map((n) => g("a", n)) as [
  string,
  string,
  string,
  string,
  string,
  string,
];
const [AGR, ITEM, RATE, RUB, ZONE, ZONE2] = [1, 2, 3, 4, 5, 6].map((n) => g("b", n)) as [
  string,
  string,
  string,
  string,
  string,
  string,
];
const [HOME, FOREIGN, DEPOT, DEPOT2] = [1, 2, 3, 4].map((n) => g("c", n)) as [string, string, string, string];
const point = (ref: string, owner: string, set: string, more: Row = {}): Row => ({
  Ref_Key: ref,
  Owner: owner,
  Owner_Type: `StandardODATA.${set}`,
  Description: `Точка ${ref.slice(-1)}`,
  Адрес: `г. Тестовый, д. ${ref.slice(-1)}`,
  ОсновнаяТочка: false,
  НеИспользуется: false,
  ЗонаДоставки_Key: ZONE,
  DeletionMark: false,
  ...more,
});

function base(
  change: (db: Record<string, Row[]>) => void = () => undefined,
  schema: "ka26" | "ut11" = "ka26",
) {
  const live = { DeletionMark: false, IsFolder: false };
  const db: Record<string, Row[]> = {
    Catalog_Организации: [{ Ref_Key: ORG, Description: "ТЕСТ", ...live }],
    Catalog_Склады: [{ Ref_Key: WH, Description: "Основной", ...live }],
    Catalog_Партнеры: [PARTNER, OTHER, CARRIER].map((r) => ({
      Ref_Key: r,
      Description: `Партнёр ${r.slice(-1)}`,
      ВариантПланированияДоставки: "",
      ...live,
    })),
    Catalog_Контрагенты: [{ Ref_Key: CP, Description: "Клиент", Партнер_Key: PARTNER, ...live }],
    Catalog_СоглашенияСКлиентами: [
      {
        Ref_Key: AGR,
        Description: "Соглашение",
        Партнер_Key: PARTNER,
        Организация_Key: ORG,
        Статус: "Действует",
        ВариантПланированияДоставки: "",
        ...live,
      },
    ],
    Catalog_Номенклатура: [{ Ref_Key: ITEM, Description: "Товар", ТипНоменклатуры: "Товар", ...live }],
    Catalog_СтавкиНДС: [{ Ref_Key: RATE, Description: "Без НДС", ...live }],
    Catalog_Валюты: [{ Ref_Key: RUB, Code: "643", Description: "руб.", ...live }],
    Catalog_ЗоныДоставки: [
      { Ref_Key: ZONE, Description: "Север", ...live },
      { Ref_Key: ZONE2, Description: "Юг", ...live },
    ],
    [POINTS]: [
      point(HOME, PARTNER, "Catalog_Партнеры"),
      point(FOREIGN, OTHER, "Catalog_Партнеры"),
      point(DEPOT, WH, "Catalog_Склады"),
    ],
    Document_ЗаказКлиента: [],
    Document_РеализацияТоваровУслуг: [],
  };
  change(db);
  return mini1C(schema, db);
}
const sale = (delivery?: Row): Row => ({
  organization: ORG,
  counterpartyRef: CP,
  agreementRef: AGR,
  warehouse: WH,
  vatTaxation: "ПродажаНеОблагаетсяНДС",
  lines: [{ nomenclatureRef: ITEM, quantity: 1, price: 100, vatRate: "БезНДС" }],
  ...(delivery ? { delivery } : {}),
});

describe("создание точки доставки", () => {
  const NEW = { counterpartyRef: CP, address: "г. Новый, ул. Примерная, д. 4" };

  it("клиенту: владелец — партнёр контрагента, адрес строкой и в формате 1С", async () => {
    const m = base();
    const r = await m.run(CREATE, { ...NEW, zone: "Юг" });
    expect(r.isError, r.text).toBe(false);
    expect(r.sc["verified"]).toBe(true);
    const saved = m.db[POINTS]!.at(-1)!;
    expect(saved).toMatchObject({
      Owner: PARTNER,
      Owner_Type: "StandardODATA.Catalog_Партнеры",
      Description: NEW.address,
      Адрес: NEW.address,
      ЗонаДоставки_Key: ZONE2,
      ОсновнаяТочка: false,
    });
    expect(JSON.parse(String(saved["АдресЗначение"]))).toMatchObject({
      value: NEW.address,
      type: "Адрес",
      addressType: "ВСвободнойФорме",
    });
    expect(m.fake.violations).toEqual([]);
  });

  it("складу и по Ref_Key партнёра; без зоны — предупреждение", async () => {
    const m = base();
    const depot = await m.call(CREATE, {
      warehouse: "Основной",
      address: "д. 9",
      name: "Ворота",
      main: true,
    });
    expect(depot.payload).toMatchObject({
      Owner: WH,
      Owner_Type: "StandardODATA.Catalog_Склады",
      Description: "Ворота",
      ОсновнаяТочка: true,
    });
    expect(depot.notes).toContain("без зоны не проведёт");
    expect((await m.call(CREATE, { ...NEW, counterpartyRef: PARTNER })).payload).toMatchObject({
      Owner: PARTNER,
    });
    expect(m.writes).toEqual([]);
  });

  it("тот же адрес у того же владельца — отказ, у другого и у помеченной — нет", async () => {
    const m = base();
    const again = { counterpartyRef: CP, address: " Г. Тестовый,  д. 1 " };
    const r = await m.call(CREATE, again);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(HOME);
    expect((await m.call(CREATE, { ...again, counterpartyRef: OTHER })).isError).toBe(false);
    m.db[POINTS]![0]!["DeletionMark"] = true;
    expect((await m.call(CREATE, again)).isError).toBe(false);
  });

  it("повтор подтверждения не создаёт вторую точку", async () => {
    const m = base();
    const p = await m.call(CREATE, NEW);
    const confirm = { ...NEW, confirm: true, operationId: p.sc["operationId"] };
    expect((await m.call(CREATE, confirm)).isError).toBe(false);
    const r = await m.call(CREATE, confirm);
    expect(r.isError, r.text).toBe(false);
    expect(m.db[POINTS]).toHaveLength(4);
  });

  it("ответ на создание потерян: повтор находит точку, второй нет", async () => {
    const m = base();
    const p = await m.call(CREATE, NEW);
    const confirm = { ...NEW, confirm: true, operationId: p.sc["operationId"] };
    const inner = globalThis.fetch;
    let lost = false;
    vi.stubGlobal("fetch", async (input: string | URL, init?: RequestInit) => {
      const res = await inner(input, init);
      if (init?.method === "POST" && !lost) {
        lost = true;
        throw new TypeError("обрыв связи");
      }
      return res;
    });
    expect((await m.call(CREATE, confirm)).isError).toBe(true);
    expect(lost).toBe(true);
    const r = await m.call(CREATE, confirm);
    expect(r.isError, r.text).toBe(false);
    expect(m.db[POINTS]).toHaveLength(4);
  });

  it("дубль отключённой точки: отказ говорит, как её вернуть", async () => {
    const m = base((db) => (db[POINTS]![0]!["НеИспользуется"] = true));
    const again = { counterpartyRef: CP, address: "г. Тестовый, д. 1" };
    expect((await m.call(CREATE, again)).text).toContain("Она отключена");
    m.db[POINTS]![0]!["НеИспользуется"] = false;
    expect((await m.call(CREATE, again)).text).not.toContain("отключена");
  });

  it("контрагент без партнёра — не «не найден»", async () => {
    const m = base((db) => (db["Catalog_Контрагенты"]![0]!["Партнер_Key"] = EMPTY));
    const r = await m.call(CREATE, NEW);
    expect(r.isError).toBe(true);
    expect(r.text).toContain("не указан партнёр");
    expect(r.text).not.toContain("не найден");
  });

  it("вторая основная — предупреждение с именем первой", async () => {
    const m = base((db) => (db[POINTS]![0]!["ОсновнаяТочка"] = true));
    expect((await m.call(CREATE, { ...NEW, main: true })).notes).toContain(HOME);
    expect((await m.call(CREATE, NEW)).notes).not.toContain(HOME);
  });

  it.each([
    [{ address: "д. 1" }, "одно из двух"],
    [{ address: "д. 1", counterpartyRef: CP, warehouse: WH }, "одно из двух"],
    [{ address: "д. 1", counterpartyRef: g("f", 1) }, "не найден"],
    [{ address: "д. 7", counterpartyRef: CP, zone: "Запад" }, "Зона доставки"],
  ])("%j — отказ", async (args, text) => {
    const m = base();
    const r = await m.call(CREATE, args);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
  });

  it("справочник не опубликован — отказ называет «Доставку 2.5»", async () => {
    const r = await base(undefined, "ut11").call(CREATE, NEW);
    expect(r.isError).toBe(true);
    expect(r.text).toContain("Доставка 2.5");
    expect(r.text).not.toContain("только для Бухгалтерии");
  });

  it("общая правка: имя и зона меняются, адрес и владелец — нет", async () => {
    const m = base();
    const edit = (fields: Row) => m.run(EDIT, { entitySet: POINTS, ref: HOME, fields });
    expect((await edit({ Description: "Дом", НеИспользуется: true, ЗонаДоставки_Key: ZONE2 })).isError).toBe(
      false,
    );
    for (const fields of [
      { Адрес: "д. 5" },
      { АдресЗначение: "{}" },
      { Owner: OTHER },
      { "Owner@odata.bind": `Catalog_Партнеры(guid'${OTHER}')` },
    ]) {
      const r = await edit(fields);
      expect(r.isError).toBe(true);
      expect(r.text).toContain("create_delivery_point");
    }
    const mark = await m.run("write.entity.mark_for_deletion", { entitySet: POINTS, ref: HOME });
    expect(mark.isError, mark.text).toBe(false);
    expect(m.db[POINTS]![0]).toMatchObject({
      Description: "Дом",
      Адрес: "г. Тестовый, д. 1",
      DeletionMark: true,
    });
  });
});

describe.each([
  [ORDER, "Document_ЗаказКлиента", { СпособУказанияДоставки: "НаВесьДокумент" }],
  [SHIP, "Document_РеализацияТоваровУслуг", {}],
] as const)("доставка в документе: %s", (tool, set, own) => {
  it("точка, зона, способ и точка склада — в шапке, как их записала 1С", async () => {
    const m = base();
    const r = await m.run(
      tool,
      sale({ pointRef: HOME, timeFrom: "10:00", timeTo: "18:30", info: "Домофон 4" }),
    );
    expect(r.isError, r.text).toBe(false);
    expect(m.db[set]![0]).toMatchObject({
      ТребуетсяДоставка: true,
      ВариантПланированияДоставки: "ТекущимДокументом",
      СпособДоставки25: "НашимиСилами",
      ТочкаДоставки_Key: HOME,
      ЗонаДоставки_Key: ZONE,
      ВремяДоставкиС: "0001-01-01T10:00:00",
      ВремяДоставкиПо: "0001-01-01T18:30:00",
      ДополнительнаяИнформацияПоДоставке: "Домофон 4",
      СкладыСведенияДоставки: [{ Склад_Key: WH, ТочкаСклада_Key: DEPOT, ЗонаСклада_Key: ZONE }],
      ...own,
    });
    expect(r.notes).not.toContain("не проведёт");
    expect(m.fake.violations).toEqual([]);
  });

  it("без delivery полей доставки в запросе нет", async () => {
    const r = await base().call(tool, sale());
    expect(r.isError, r.text).toBe(false);
    expect(Object.keys(r.payload).filter((k) => /оставк/.test(k))).toEqual([]);
  });

  it("способы доставки дают разные значения, перевозчик — только со своим способом", async () => {
    const m = base();
    const method = async (d: Row) => (await m.call(tool, sale({ pointRef: HOME, ...d }))).payload;
    expect(await method({ method: "courier" })).toMatchObject({ СпособДоставки25: "НашКурьер" });
    expect(await method({ method: "service" })).toMatchObject({
      СпособДоставки25: "ОпределяетСлужбаДоставки",
    });
    expect(await method({ method: "carrier", carrierRef: CARRIER })).toMatchObject({
      СпособДоставки25: "СиламиПеревозчика",
      ПеревозчикПартнер_Key: CARRIER,
    });
    for (const d of [{ method: "carrier" }, { carrierRef: CARRIER }])
      expect((await m.call(tool, sale({ pointRef: HOME, ...d }))).text).toContain("carrierRef");
  });

  it("зона: указанная важнее зоны точки", async () => {
    const r = await base().call(tool, sale({ pointRef: HOME, zone: "Юг" }));
    expect(r.payload["ЗонаДоставки_Key"]).toBe(ZONE2);
  });

  it("чего 1С не хватит для проведения — названо, документ всё равно создаётся", async () => {
    const m = base((db) => {
      db[POINTS]![0]!["ЗонаДоставки_Key"] = EMPTY;
      db[POINTS]!.push(point(DEPOT2, WH, "Catalog_Склады"));
    });
    const r = await m.call(tool, sale({ pointRef: HOME }));
    expect(r.isError, r.text).toBe(false);
    expect(r.notes).toContain("без зоны доставки");
    expect(r.notes).toContain("отметьте одну");
    expect(r.notes).toContain(DEPOT2);
    expect(r.notes).not.toContain("create_delivery_point");
    expect(r.payload["СкладыСведенияДоставки"]).toBeUndefined();
    m.db[POINTS]!.at(-1)!["ОсновнаяТочка"] = true;
    const main = await m.call(tool, sale({ pointRef: HOME }));
    expect(main.payload["СкладыСведенияДоставки"]).toMatchObject([{ ТочкаСклада_Key: DEPOT2 }]);
  });

  it("планирование: явное → соглашение → клиент → сам документ", async () => {
    const m = base();
    const planned = async (d: Row = {}) =>
      (await m.call(tool, sale({ pointRef: HOME, ...d }))).payload["ВариантПланированияДоставки"];
    expect(await planned()).toBe("ТекущимДокументом");
    m.db["Catalog_Партнеры"]![0]!["ВариантПланированияДоставки"] = "ОтдельнымДокументом";
    expect(await planned()).toBe("ОтдельнымДокументом");
    m.db["Catalog_СоглашенияСКлиентами"]![0]!["ВариантПланированияДоставки"] = "ТекущимДокументом";
    expect(await planned()).toBe("ТекущимДокументом");
    expect(await planned({ planning: "separate" })).toBe("ОтдельнымДокументом");
  });

  it("без точки — только при планировании отдельным документом", async () => {
    const m = base();
    expect((await m.call(tool, sale({}))).text).toContain("pointRef");
    const r = await m.call(tool, sale({ planning: "separate" }));
    expect(r.isError, r.text).toBe(false);
    expect(r.payload["ТочкаДоставки_Key"]).toBeUndefined();
    expect(r.notes).not.toContain("не проведёт");
  });

  it.each([
    [{ pointRef: FOREIGN }, {}, "другого клиента"],
    [{ pointRef: g("f", 1) }, {}, "не найдена"],
    [{ pointRef: HOME }, { DeletionMark: true }, "помечена на удаление"],
    [{ pointRef: HOME }, { НеИспользуется: true }, "неиспользуемая"],
    [{ pointRef: HOME, timeFrom: "18:00", timeTo: "10:00" }, {}, "позже"],
  ])("%j %j — отказ до записи", async (d, change, text) => {
    const m = base((db) => Object.assign(db[POINTS]![0]!, change));
    const r = await m.call(tool, sale(d));
    expect(r.isError).toBe(true);
    expect(r.text).toContain(text);
    expect(m.writes).toEqual([]);
  });
});

it("УТ 11.5: поле называется «ВидПланированияДоставки»", async () => {
  const { deliveryHead } = await import("../src/tools/delivery.js");
  const m = base();
  const meta = await m.fake.conn.getMetadata();
  const order = meta.entities.get("Document_ЗаказКлиента")!;
  const renamed = {
    ...order,
    properties: order.properties.map((p) =>
      p.name === "ВариантПланированияДоставки" ? { ...p, name: "ВидПланированияДоставки" } : p,
    ),
  };
  vi.spyOn(m.fake.conn, "getMetadata").mockResolvedValue({
    ...meta,
    entities: new Map([...meta.entities, ["Document_ЗаказКлиента", renamed]]),
  });
  const { head } = await deliveryHead(
    m.fake.conn,
    "Document_ЗаказКлиента",
    { method: "own", pointRef: HOME },
    { partner: PARTNER, warehouse: WH },
  );
  expect(head["ВидПланированияДоставки"]).toBe("ТекущимДокументом");
  expect(head).not.toHaveProperty("ВариантПланированияДоставки");
});

it("реализация по заказу с доставкой: напоминание, что доставка сама не переносится", async () => {
  const ref = g("d", 1);
  const m = base((db) => {
    db["Document_ЗаказКлиента"] = [
      {
        Ref_Key: ref,
        Number: "1",
        Posted: true,
        DeletionMark: false,
        Статус: "КОбеспечению",
        ТребуетсяДоставка: true,
        Партнер_Key: PARTNER,
        Контрагент_Key: CP,
        Организация_Key: ORG,
        Соглашение_Key: AGR,
        Товары: [
          {
            LineNumber: "1",
            КодСтроки: "1",
            Номенклатура_Key: ITEM,
            Количество: 1,
            ВариантОбеспечения: "Отгрузить",
          },
        ],
      },
    ];
  });
  const r = await m.call(SHIP, { ...sale(), orderRef: ref });
  expect(r.isError, r.text).toBe(false);
  expect(r.notes).toContain("передайте delivery");
  expect((await m.call(SHIP, { ...sale({ pointRef: HOME }), orderRef: ref })).notes).not.toContain(
    "передайте delivery",
  );
});

it("Бухгалтерия: delivery — отказ, а не молчаливый пропуск", async () => {
  const m = mini1C("bp30", {});
  const r = await m.call(SHIP, {
    counterpartyRef: CP,
    lines: [{ nomenclatureRef: ITEM, quantity: 1, price: 1 }],
    delivery: { pointRef: HOME },
  });
  expect(r.isError).toBe(true);
  expect(r.text).toContain("delivery");
});

it("справочник, который коннектор в УТ не пишет: отказ не отправляет искать настройку (#77)", async () => {
  const r = await base().call(EDIT, {
    entitySet: "Catalog_ЗоныДоставки",
    ref: ZONE,
    fields: { Описание: "1" },
  });
  expect(r.isError).toBe(true);
  expect(r.text).toContain("не поддержан для объекта");
  expect(r.text).toContain("Catalog_ЗоныДоставки");
  expect(r.text).not.toContain("только для Бухгалтерии");
});

it("склад без точек — совет создать её, а не отметить основную", async () => {
  const m = base((db) => (db[POINTS] = db[POINTS]!.filter((p) => p["Owner"] !== WH)));
  const r = await m.call(SHIP, sale({ pointRef: HOME }));
  expect(r.notes).toContain("create_delivery_point");
  expect(r.notes).not.toContain("отметьте одну");
});

it("реализация по заказу: расхождение доставки с заказом названо, совпадение — нет", async () => {
  const ref = g("d", 2);
  const m = base((db) => {
    db["Document_ЗаказКлиента"] = [
      {
        Ref_Key: ref,
        Number: "2",
        Posted: true,
        DeletionMark: false,
        Статус: "КОбеспечению",
        ТребуетсяДоставка: true,
        ВариантПланированияДоставки: "ОтдельнымДокументом",
        СпособДоставки25: "СиламиПеревозчика",
        ПеревозчикПартнер_Key: CARRIER,
        ТочкаДоставки_Key: HOME,
        ЗонаДоставки_Key: EMPTY,
        Партнер_Key: PARTNER,
        Контрагент_Key: CP,
        Организация_Key: ORG,
        Соглашение_Key: AGR,
        Товары: [
          {
            LineNumber: "1",
            КодСтроки: "1",
            Номенклатура_Key: ITEM,
            Количество: 1,
            ВариантОбеспечения: "Отгрузить",
          },
        ],
      },
    ];
  });
  const notes = async (d: Row) => (await m.call(SHIP, { ...sale(d), orderRef: ref })).notes;
  const other = await notes({ pointRef: HOME });
  expect(other).toContain("расходится с заказом");
  for (const word of ["СиламиПеревозчика", "ОтдельнымДокументом", CARRIER]) expect(other).toContain(word);
  expect(other).not.toContain("точка —");
  expect(other).not.toContain("зона —");
  const same = { pointRef: HOME, method: "carrier", carrierRef: CARRIER, planning: "separate" };
  expect(await notes(same)).not.toContain("расходится");
});

it("Розница: точек доставки нет — отказ по замыслу", async () => {
  const r = await mini1C("rtl30", {}).call(CREATE, { counterpartyRef: CP, address: "д. 1" });
  expect(r.isError).toBe(true);
  expect(r.text).toContain("В Рознице и УНФ справочника «Точки доставки» нет");
});

it("договор кредита в УТ без опубликованных партнёров: отказ называет «Состав OData»", async () => {
  const { tradeNeeds } = await import("../src/mcp/write-needs.js");
  const needs = await tradeNeeds(base().fake.conn, "Catalog_ДоговорыКредитовИДепозитов");
  expect(needs.flatMap((n) => n.sets)).toEqual(
    expect.arrayContaining(["Catalog_ДоговорыКредитовИДепозитов", "Catalog_Контрагенты", "Catalog_Партнеры"]),
  );
});
