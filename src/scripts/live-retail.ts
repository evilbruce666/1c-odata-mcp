/**
 * Живая сверка Розницы 3.0 и УНФ — часть live-read, только чтение. Ответы инструментов против прямого чтения регистров
 * и документов той же базы: остатки, стоимость запасов, деньги, продажи, движение денег, закупки, расчёты, цены, заказы
 * поставщикам. Срабатывает только на базе, которую коннектор узнаёт как Розницу или УНФ. Период — полгода до последнего
 * проведённого отчёта о розничных продажах или расходной накладной: в демо-базе данные кончаются 2022 годом.
 */
import type { Connection, ServerContext } from "../context.js";
import { unfRetail } from "../odata/configuration.js";
import type { ODataEntity } from "../types/odata.js";

type Json = Record<string, unknown>;
type Run = (name: string, args: Json) => Promise<{ err: boolean; sc: Json; text: string }>;
type Check = (name: string, ok: boolean, detail?: string) => void;

const num = (v: unknown) => Number(v ?? 0) || 0;
/** Суммы и количества сравниваются с точностью до сотой: так их округляют инструменты. */
const same = (a: number, b: number) => Math.abs(a - b) < 0.006;
const show = (n: number) => String(Math.round(n * 1000) / 1000);

async function rows(conn: Connection, path: string): Promise<ODataEntity[]> {
  const sep = path.includes("?") ? "&" : "?";
  return (await conn.client.getCollection<ODataEntity>(`${path}${sep}$format=json`)).value ?? [];
}

const sum = (rs: readonly ODataEntity[], f: string) => rs.reduce((t, r) => t + num(r[f]), 0);

/** Последняя дата проведённых продаж (отчёт о рознице или расходная накладная) — конец периода сверки. */
async function lastSaleDay(conn: Connection): Promise<string | undefined> {
  const days: string[] = [];
  for (const set of ["Document_ОтчетОРозничныхПродажах", "Document_РасходнаяНакладная"]) {
    if (!(await conn.available()).has(set)) continue;
    const r = await rows(
      conn,
      `${set}?$top=1&$orderby=Date desc&$select=Date&$filter=${encodeURIComponent("Posted eq true")}`,
    );
    if (typeof r[0]?.["Date"] === "string") days.push((r[0]["Date"] as string).slice(0, 10));
  }
  return days.sort().at(-1);
}

function monthsBefore(day: string, n: number): string {
  const d = new Date(`${day.slice(0, 7)}-01T00:00:00Z`);
  d.setUTCMonth(d.getUTCMonth() - n);
  return d.toISOString().slice(0, 10);
}

export async function checkRetail(
  ctx: ServerContext,
  db: string,
  run: Run,
  check: Check,
  line: (s: string) => void,
): Promise<void> {
  const conn = ctx.db(db);
  if (!(await unfRetail(conn))) return;
  const to = await lastSaleDay(conn);
  if (!to) {
    line(`  ${db}: Розница — проведённых продаж нет, сверка пропущена`);
    return;
  }
  const from = monthsBefore(to, 5);
  const period = { from, to };
  const tag = (s: string) => `${db}: Розница — ${s}`;
  const compare = async (
    name: string,
    tool: () => Promise<number | undefined>,
    raw: () => Promise<number>,
  ) => {
    try {
      const [a, b] = [await tool(), await raw()];
      check(
        tag(name),
        a !== undefined && same(a, b),
        `инструмент ${a === undefined ? "ошибка" : show(a)}, 1С ${show(b)}`,
      );
    } catch (e) {
      check(tag(name), false, e instanceof Error ? e.message.slice(0, 200) : String(e));
    }
  };
  const field = async (name: string, args: Json, f: string) => {
    const r = await run(name, { database: db, ...args });
    if (r.err) line(`  ${name}: ${r.text.slice(0, 200)}`);
    return r.err ? undefined : num(r.sc[f]);
  };
  const dateFilter = `Date ge datetime'${from}T00:00:00' and Date le datetime'${to}T23:59:59'`;
  const docs = async (set: string, extra = "") =>
    sum(
      await rows(
        conn,
        `${set}?$select=СуммаДокумента&$filter=${encodeURIComponent(`Posted eq true and ${dateFilter}${extra}`)}`,
      ),
      "СуммаДокумента",
    );

  await compare(
    "остатки на складах",
    () => field("read.analytics.get_warehouse_stock", {}, "totalInStock"),
    async () =>
      sum(
        await rows(conn, "AccumulationRegister_ЗапасыНаСкладах/Balance?$select=КоличествоBalance"),
        "КоличествоBalance",
      ),
  );
  await compare(
    "стоимость запасов",
    () => field("read.analytics.get_inventory", {}, "totalAmount"),
    async () =>
      sum(await rows(conn, "AccumulationRegister_Запасы/Balance?$select=СуммаBalance"), "СуммаBalance"),
  );
  await compare(
    "деньги: счета, кассы, ККМ, в пути",
    async () => {
      const r = await run("read.analytics.get_cash_balance", { database: db });
      return r.err ? undefined : num(r.sc["available"]) + num(r.sc["inTransit"]);
    },
    async () => {
      let t = 0;
      for (const reg of [
        "ДенежныеСредства",
        "ДенежныеСредстваВКассахККМ",
        "ДенежныеСредстваКПоступлению",
        "РасчетыПоЭквайрингу",
      ])
        if ((await conn.available()).has(`AccumulationRegister_${reg}`))
          t += sum(
            await rows(conn, `AccumulationRegister_${reg}/Balance?$select=СуммаBalance`),
            "СуммаBalance",
          );
      return t;
    },
  );
  await compare(
    `продажи ${from}…${to}`,
    () => field("read.analytics.get_sales", period, "total"),
    async () =>
      sum(
        await rows(
          conn,
          `AccumulationRegister_Продажи/Turnovers(StartPeriod=datetime'${from}T00:00:00',EndPeriod=datetime'${to}T23:59:59',Dimensions='Организация')?$select=СуммаTurnover`,
        ),
        "СуммаTurnover",
      ),
  );
  await compare(
    `поступления денег ${from}…${to}`,
    () => field("read.analytics.get_cashflow", period, "inflow"),
    async () => (await docs("Document_ПоступлениеНаСчет")) + (await docs("Document_ПоступлениеВКассу")),
  );
  await compare(
    `закупки по накладным ${from}…${to}`,
    () => field("read.analytics.get_purchases_breakdown", { ...period, groupBy: "total" }, "total"),
    () => docs("Document_ПриходнаяНакладная", " and ВидОперации eq 'ПоступлениеОтПоставщика'"),
  );
  await compare(
    "долг покупателей",
    () => field("read.analytics.get_partner_settlements", { side: "clients" }, "debt"),
    async () =>
      sum(
        (
          await rows(
            conn,
            "AccumulationRegister_РасчетыСПокупателями/Balance?$select=ТипРасчетов,СуммаBalance",
          )
        ).filter((r) => r["ТипРасчетов"] === "Долг"),
        "СуммаBalance",
      ),
  );
  await compare(
    "заказано у поставщиков, не поступило",
    () => field("read.analytics.get_open_supplier_orders", {}, "totalNotReceived"),
    async () =>
      sum(
        await rows(conn, "AccumulationRegister_ЗаказыПоставщикам/Balance?$select=КоличествоBalance"),
        "КоличествоBalance",
      ),
  );
  await compare(
    "действующих цен",
    async () => {
      const r = await run("read.analytics.get_prices", { database: db, limit: 1 });
      return r.err ? undefined : num(r.sc["count"]);
    },
    async () =>
      (await rows(conn, "InformationRegister_ЦеныНоменклатуры/SliceLast?$select=Актуальность")).filter(
        (r) => r["Актуальность"] !== false,
      ).length,
  );
}
