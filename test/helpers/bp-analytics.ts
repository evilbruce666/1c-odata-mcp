import type { FakeQuery } from "./fake-1c.js";

/**
 * План счетов, виды субконто и справочники аналитики затрат для тестов записи Бухгалтерии на поддельной 1С
 * (поступление услуг, авансовый отчёт, требование-накладная): счёт 26 со статьёй затрат, 20.01 с группой и статьёй,
 * 97.21 с расходами будущих периодов (его коннектор не заполняет), группа 44, счета НДС и расчётов.
 */
export const g = (p: string, n: number) => `${p.repeat(8)}-0000-0000-0000-${String(n).padStart(12, "0")}`;
export const A26 = g("a", 26);
export const A2001 = g("a", 20);
export const A4401 = g("a", 44);
export const A9721 = g("a", 97);
export const A4402 = g("a", 45);
export const A1904 = g("a", 19);
export const A1903 = g("a", 18);
export const A1001 = g("a", 10);
export const A1006 = g("a", 16);
export const A6001 = g("a", 60); // 60.01 — счёт расчётов по умолчанию
export const K_COST = g("b", 1);
export const K_GROUP = g("b", 2);
export const K_RBP = g("b", 3);
export const COST = g("c", 1);
export const COST2 = g("c", 2);
export const GROUP = g("c", 3);
export const DEPT = g("c", 4);
export const SVC = g("d", 1);
export const CP = g("e", 1);
export const DOC = g("f", 1);

export const kind = (n: number, key: string) => ({ LineNumber: String(n), ExtDimensionType_Key: key });
export const ACCOUNTS = [
  { Ref_Key: A26, Code: "26", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [kind(1, K_COST)] },
  {
    Ref_Key: A2001,
    Code: "20.01",
    ЗапретитьИспользоватьВПроводках: false,
    ExtDimensionTypes: [kind(2, K_COST), kind(1, K_GROUP)],
  },
  {
    Ref_Key: A4401,
    Code: "44.01",
    ЗапретитьИспользоватьВПроводках: false,
    ExtDimensionTypes: [kind(1, K_COST)],
  },
  {
    Ref_Key: A9721,
    Code: "97.21",
    ЗапретитьИспользоватьВПроводках: false,
    ExtDimensionTypes: [kind(1, K_RBP)],
  },
  { Ref_Key: A4402, Code: "44.02", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [] },
  { Ref_Key: g("a", 1), Code: "44", ЗапретитьИспользоватьВПроводках: true, ExtDimensionTypes: [] },
  { Ref_Key: A1904, Code: "19.04", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [] },
  { Ref_Key: A1903, Code: "19.03", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [] },
  { Ref_Key: A1001, Code: "10.01", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [] },
  { Ref_Key: A1006, Code: "10.06", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [] },
  { Ref_Key: A6001, Code: "60.01", ЗапретитьИспользоватьВПроводках: false, ExtDimensionTypes: [] },
  // Счёт расчётов из настроек договора подделки (синтетическая ссылка).
  {
    Ref_Key: "11111111-1111-4111-8111-111111111111",
    Code: "60.01",
    ЗапретитьИспользоватьВПроводках: false,
    ExtDimensionTypes: [],
  },
];
export const KINDS = [
  { Ref_Key: K_COST, PredefinedDataName: "СтатьиЗатрат", Description: "Статьи затрат" },
  { Ref_Key: K_GROUP, PredefinedDataName: "НоменклатурныеГруппы", Description: "Номенклатурные группы" },
  { Ref_Key: K_RBP, PredefinedDataName: "РасходыБудущихПериодов", Description: "Расходы будущих периодов" },
];
export const CATALOG: Record<string, Array<Record<string, unknown>>> = {
  Catalog_СтатьиЗатрат: [
    { Ref_Key: COST, Description: "Аренда", Code: "00001", DeletionMark: false },
    { Ref_Key: COST2, Description: "Связь", Code: "00002", DeletionMark: false },
  ],
  Catalog_НоменклатурныеГруппы: [{ Ref_Key: GROUP, Description: "Основная", Code: "1", DeletionMark: false }],
  Catalog_ПодразделенияОрганизаций: [{ Ref_Key: DEPT, Description: "Офис", Code: "1", DeletionMark: false }],
};

/** Отбор справочника, как в 1С: по ссылке, коду или названию. */
export function byFilter(rows: Array<Record<string, unknown>>, q: FakeQuery) {
  const f = q.params.get("$filter") ?? "";
  const ref = /Ref_Key eq guid'([^']+)'/.exec(f)?.[1];
  const code = /Code eq '([^']*)'/.exec(f)?.[1];
  const name = /Description eq '([^']*)'/.exec(f)?.[1];
  const part = /substringof\('([^']*)',\s*Description\)/.exec(f)?.[1];
  return rows.filter(
    (r) =>
      (!ref || r["Ref_Key"] === ref) &&
      (code === undefined || r["Code"] === code) &&
      (name === undefined || r["Description"] === name) &&
      (part === undefined || String(r["Description"]).toLowerCase().includes(part.toLowerCase())),
  );
}
