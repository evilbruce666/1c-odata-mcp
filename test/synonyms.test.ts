import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { CATALOGS, DOCUMENTS, REGISTERS } from "../src/config/mapping.js";
import { SYNONYMS } from "../src/config/synonyms.js";
import { describeObject, publicationHelp } from "../src/odata/publication.js";

/**
 * Имена-кандидаты других релизов и конфигураций: ни в одной из проверенных баз их нет, поэтому и названия взять
 * неоткуда. Новый объект в коде без названия сюда не добавляют молча — название снимают из базы.
 */
const UNVERIFIED = new Set([
  // Закрытие месяца УТ: имена — из бота, сверявшего форму; названия в «Составе» увидим после публикации в тестовой базе.
  "InformationRegister_ВыполнениеОперацийЗакрытияМесяца",
  "InformationRegister_ЗаданияКРасчетуСебестоимости",
  "Catalog_ОперацииЗакрытияМесяца",
  // Документы производства ERP 2: базы нет, имена нужны только для признака ERP.
  "InformationRegister_ОтражениеДокументовВРеглУчете",
  "Document_ЭтапПроизводства2_2",
  "Document_ЗаказНаПроизводство2_2",
  "Document_ЗаказНаПроизводство",
  // Известен по схеме КА 2.6 (технические имена); название в «Составе» с живой базы не снято.
  "Catalog_ХарактеристикиНоменклатурыДляЦенообразования",
  // УТ и КА: технические имена с живых баз, названия в «Составе» не сняты.
  "Document_ВводОстатков",
  "Document_ВводОстатковВзаиморасчетов",
  "Document_ВводОстатковТоваров",
  "Document_ВводОстатковДенежныхСредств",
  // Розница: то же.
  "Document_ВводНачальныхОстатков",
  "AccumulationRegister_ДенежныеСредстваУПодотчетныхЛиц",
  "AccumulationRegister_ТоварыКОформлениюОтчетовКомитенту",
  "AccumulationRegister_УслугиКОформлениюОтчетовПринципалу",
  "Catalog_ВидыЗапасов",
  "Catalog_СделкиСКлиентамиПрисоединенныеФайлы",
  "Document_АктСверкиВзаиморасчетов",
  "Document_ВнутреннееПотребление",
  "Document_КорректировкаПриобретения",
  "Document_ОтчетКомитенту",
  // CRM в КА 2.6: технические имена с живой базы, названия в «Составе» не сняты.
  "Catalog_ВидыСделокСКлиентами",
  "Catalog_ПричиныПроигрышаСделок",
  "Catalog_СостоянияПроцессов",
  "InformationRegister_СтатистикаСделокСКлиентами",
  "Catalog_ОтветственныеЛицаОрганизаций",
  "Catalog_ГруппыФинансовогоУчетаНоменклатуры",
  "Catalog_РегистрацииВНалоговомОргане",
  "Catalog_Договор",
  "Catalog_Договоры",
  "Catalog_СкладыМеста",
  "Catalog_ТипыЦен",
  "Document_ПоступлениеТоваровИУслуг",
  "Document_РеализацияТоваровИУслуг",
  "Document_СчетПокупателю",
  "InformationRegister_ОтветственныеЛицаОрганизации",
]);

const ENTITY =
  /["'`]((?:Catalog|Document|InformationRegister|AccumulationRegister|AccountingRegister|ChartOfAccounts|ChartOfCharacteristicTypes)_[А-Яа-яЁёA-Za-z0-9_]+)["'`]/g;

function sources(dir: string): string[] {
  return readdirSync(dir, { withFileTypes: true }).flatMap((e) => {
    const path = join(dir, e.name);
    if (e.isDirectory()) return e.name === "scripts" ? [] : sources(path);
    return path.endsWith(".ts") && !path.endsWith("synonyms.ts") ? [path] : [];
  });
}

describe("названия объектов для подсказки о «Составе OData»", () => {
  it("у каждого объекта, названного в коде, есть проверенное название или явная отметка «не проверено»", () => {
    const names = new Set(
      sources("src").flatMap((f) =>
        [...readFileSync(f, "utf8").matchAll(ENTITY)].map((m) => m[1]!.replace(/_RecordType$/, "")),
      ),
    );
    expect(names.size).toBeGreaterThan(100);
    expect([...names].filter((n) => !SYNONYMS[n] && !UNVERIFIED.has(n))).toEqual([]);
    expect([...UNVERIFIED].filter((n) => SYNONYMS[n] || !names.has(n))).toEqual([]);
  });

  it("в каждой группе кандидатов хотя бы одно имя с названием", () => {
    const groups = [CATALOGS, DOCUMENTS, REGISTERS].flatMap((g) => Object.entries<readonly string[]>(g));
    const bare = groups.filter(([, c]) => !c.some((n) => SYNONYMS[n.replace(/_RecordType$/, "")]));
    expect(bare.map(([k]) => k)).toEqual([]);
  });

  it("регистр называется как в «Составе», без таблицы записей и с отличием в УТ", () => {
    expect(describeObject("InformationRegister_РасчетНалогаУСН_RecordType")).not.toContain("_RecordType");
    expect(describeObject("InformationRegister_НастройкиСистемыНалогообложения")).toBe(
      "регистр сведений «Система налогообложения» (в Управлении торговлей — «Настройки системы налогообложения») " +
        "[InformationRegister_НастройкиСистемыНалогообложения]",
    );
  });

  it("без проверенного названия остаётся техническое имя", () => {
    expect(describeObject("Catalog_ТипыЦен")).toBe("Catalog_ТипыЦен");
    expect(describeObject("Catalog_НетТакого")).toBe("Catalog_НетТакого");
  });

  it("подсказка не повторяет объект дважды из-за таблицы записей", () => {
    const reg = "AccountingRegister_Хозрасчетный";
    const text = publicationHelp([{ label: "Проводки", candidates: [reg, `${reg}_RecordType`] }]);
    expect(text.match(/\[AccountingRegister_Хозрасчетный\]/g)).toHaveLength(1);
  });
});
