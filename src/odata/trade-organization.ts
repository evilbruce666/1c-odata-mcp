import type { Connection } from "../context.js";
import type { ODataEntity } from "../types/odata.js";
import { readByRefs, resolveNames } from "./accounting.js";
import { fetchAll } from "./pagination.js";
import { and, cmp, odataGuid } from "./query.js";

/**
 * Счета, ответственные лица и регистрация в налоговой своей организации в Управлении торговлей, КА 2 и ERP 2. Там это
 * отдельные справочники с владельцем-организацией, а не регистр и «Банковские счета» Бухгалтерии: карточка читала
 * только их и в УТ и КА не показывала ни счёта, ни директора.
 */

const ACCOUNTS = "Catalog_БанковскиеСчетаОрганизаций";
const BANKS = "Catalog_КлассификаторБанков";
const OFFICERS = "Catalog_ОтветственныеЛицаОрганизаций";
const REGISTRATIONS = "Catalog_РегистрацииВНалоговомОргане";
const PERSONS = "Catalog_ФизическиеЛица";
const CURRENCIES = "Catalog_Валюты";
const EMPTY = "00000000-0000-0000-0000-000000000000";
const MAX = 200;

const real = (v: unknown): string | undefined => (v && v !== EMPTY ? String(v) : undefined);
const text = (v: unknown): string | undefined => String(v ?? "").trim() || undefined;
const low = (v: unknown): string => String(v ?? "").toLowerCase();
const day = (v: unknown): string | undefined => {
  const s = String(v ?? "").slice(0, 10);
  return s && s !== "0001-01-01" ? s : undefined;
};
const defined = <T extends object>(o: T): T =>
  Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined)) as T;

export interface OrgAccount {
  ref: string;
  label?: string | undefined;
  accountNumber?: string | undefined;
  bank?: { name: string; bik: string } | undefined;
  /** Банк записан в самом счёте, а не взят из классификатора. */
  bankDetailsManual?: true | undefined;
  currency?: { name: string; code: string } | undefined;
  main?: true | undefined;
  closed?: true | undefined;
}
export interface OrgOfficer {
  ref: string;
  role: string;
  fullName?: string | undefined;
  position?: string | undefined;
  from?: string | undefined;
  to?: string | undefined;
}
export interface TradeOrganization {
  accounts: OrgAccount[];
  officers: OrgOfficer[];
  registration?: ODataEntity | undefined;
  entrepreneur?: string | undefined;
  notes: string[];
}

const HELP = "добавьте его в «Состав OData» и вызовите read.system.health_check — он перечитывает схему";

async function readAccounts(conn: Connection, org: ODataEntity): Promise<OrgAccount[]> {
  const props = new Set((await conn.getMetadata()).entities.get(ACCOUNTS)?.properties.map((p) => p.name));
  const wanted = [
    "Ref_Key",
    "Description",
    "НомерСчета",
    "Банк_Key",
    "ВалютаДенежныхСредств_Key",
    "РучноеИзменениеРеквизитовБанка",
    "БИКБанка",
    "НаименованиеБанка",
    "Закрыт",
  ];
  const { rows } = await fetchAll<ODataEntity>(
    conn.client,
    ACCOUNTS,
    {
      select: wanted.filter((f) => props.has(f)),
      filter: and(
        cmp("Owner_Key", "eq", odataGuid(String(org["Ref_Key"]))),
        "DeletionMark eq false",
        props.has("IsFolder") ? "IsFolder eq false" : undefined,
      ),
    },
    MAX,
    MAX,
  );
  const available = await conn.available();
  const refs = (f: string) => [...new Set(rows.flatMap((r) => real(r[f]) ?? []))];
  const lookup = async (set: string, keys: string[]) =>
    available.has(set) && keys.length
      ? new Map(
          [...(await readByRefs(conn, set, keys, ["Ref_Key", "Description", "Code"]))].map(([k, v]) => [
            low(k),
            v,
          ]),
        )
      : new Map<string, ODataEntity>();
  const banks = await lookup(BANKS, refs("Банк_Key"));
  const currencies = await lookup(CURRENCIES, refs("ВалютаДенежныхСредств_Key"));
  const main = low(org["ОсновнойБанковскийСчет_Key"]);
  return rows
    .map((r): OrgAccount => {
      const bank = banks.get(low(r["Банк_Key"]));
      const manual = r["РучноеИзменениеРеквизитовБанка"] === true;
      const currency = currencies.get(low(r["ВалютаДенежныхСредств_Key"]));
      return defined({
        ref: String(r["Ref_Key"]),
        label: text(r["Description"]),
        accountNumber: text(r["НомерСчета"]),
        bank:
          bank && !manual
            ? { name: text(bank["Description"]) ?? "", bik: text(bank["Code"]) ?? "" }
            : text(r["БИКБанка"])
              ? { name: text(r["НаименованиеБанка"]) ?? "", bik: text(r["БИКБанка"])! }
              : undefined,
        bankDetailsManual: manual ? (true as const) : undefined,
        currency: currency && {
          name: text(currency["Description"]) ?? "",
          code: text(currency["Code"]) ?? "",
        },
        main: low(r["Ref_Key"]) === main ? (true as const) : undefined,
        closed: r["Закрыт"] === true ? (true as const) : undefined,
      });
    })
    .sort(
      (a, b) => Number(!!b.main) - Number(!!a.main) || (a.label ?? "").localeCompare(b.label ?? "", "ru"),
    );
}

async function readOfficers(conn: Connection, orgRef: string, today: string): Promise<OrgOfficer[]> {
  const { rows } = await fetchAll<ODataEntity>(
    conn.client,
    OFFICERS,
    {
      select: [
        "Ref_Key",
        "ОтветственноеЛицо",
        "ФизическоеЛицо_Key",
        "Должность",
        "ДатаНачала",
        "ДатаОкончания",
      ],
      filter: and(cmp("Owner_Key", "eq", odataGuid(orgRef)), "DeletionMark eq false"),
    },
    MAX,
    MAX,
  );
  const current = rows.filter((r) => (day(r["ДатаОкончания"]) ?? "9999-12-31") >= today);
  const people = current.flatMap((r) => real(r["ФизическоеЛицо_Key"]) ?? []);
  const names =
    people.length && (await conn.available()).has(PERSONS)
      ? new Map([...(await resolveNames(conn, PERSONS, people))].map(([k, v]) => [low(k), v]))
      : new Map<string, string>();
  return current
    .map((r) =>
      defined({
        ref: String(r["Ref_Key"]),
        role: String(r["ОтветственноеЛицо"] ?? ""),
        fullName: names.get(low(r["ФизическоеЛицо_Key"])),
        position: text(r["Должность"]),
        from: day(r["ДатаНачала"]),
        to: day(r["ДатаОкончания"]),
      }),
    )
    .sort((a, b) => a.role.localeCompare(b.role, "ru") || (b.from ?? "").localeCompare(a.from ?? ""));
}

/** Действующее на день лицо с этой ролью: назначенный на будущее ещё не подписывает документы. */
export const officerOn = (
  officers: readonly OrgOfficer[],
  role: string,
  today: string,
): OrgOfficer | undefined => officers.find((o) => o.role === role && o.fullName && (o.from ?? "") <= today);

/** Сбой одной части (права, релиз) не лишает остальных реквизитов: он называется в notes. */
export async function readTradeOrganization(
  conn: Connection,
  org: ODataEntity,
  today: string,
): Promise<TradeOrganization> {
  const available = await conn.available();
  const notes: string[] = [];
  const part = async <T>(set: string, label: string, empty: T, load: () => Promise<T>): Promise<T> => {
    if (!available.has(set)) {
      notes.push(`Справочник «${label}» не опубликован в OData: ${HELP}.`);
      return empty;
    }
    try {
      return await load();
    } catch (e) {
      notes.push(`Справочник «${label}» не прочитан: ${e instanceof Error ? e.message : String(e)}`);
      return empty;
    }
  };
  const registrationKey = real(org["РегистрацияВНалоговомОргане_Key"]);
  const personKey = real(org["ИндивидуальныйПредприниматель_Key"]);
  return {
    accounts: await part(ACCOUNTS, "Банковские счета организаций", [], () => readAccounts(conn, org)),
    officers: await part(OFFICERS, "Ответственные лица организаций", [], () =>
      readOfficers(conn, String(org["Ref_Key"]), today),
    ),
    registration: registrationKey
      ? await part<ODataEntity | undefined>(
          REGISTRATIONS,
          "Регистрации в налоговом органе",
          undefined,
          async () =>
            [
              ...(
                await readByRefs(
                  conn,
                  REGISTRATIONS,
                  [registrationKey],
                  [
                    "Ref_Key",
                    "Code",
                    "НаименованиеИФНС",
                    "КПП",
                    "КодПоОКТМО",
                    "КодПоОКАТО",
                    "ДатаПостановкиНаУчет",
                  ],
                )
              ).values(),
            ][0],
        )
      : undefined,
    entrepreneur: personKey
      ? await part<string | undefined>(
          PERSONS,
          "Физические лица",
          undefined,
          async () => [...(await resolveNames(conn, PERSONS, [personKey])).values()][0],
        )
      : undefined,
    notes,
  };
}
