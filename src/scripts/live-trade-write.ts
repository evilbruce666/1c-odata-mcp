/**
 * Живой прогон записи Управления торговлей против НАСТОЯЩЕЙ, лучше тестовой базы (копии рабочей): тестовые объекты
 * ZZ-TEST и документы склада, денег, продаж и закупок через инструменты — создание (предпросмотр → подтверждение),
 * проведение со сверкой движений, отмена проведения, пометка удаления. Данные базы в скрипте не зашиты: организация
 * и склады — параметрами, статьи, вид цен и подразделение — из последних проведённых документов того же вида.
 *
 *   npm run test:live:ut -- --db <база> --org <организация> --warehouse <склад> --yes [--warehouse2 <склад>]
 *                            [--cash <касса>] [--bank <банковский счёт организации>] [--kind <вид номенклатуры>]
 *                            [--vat <налогообложение>] [--flow-in <статья ДДС>] [--flow-out <статья ДДС>]
 *                            [--price-kind <вид цен>] — для пустой базы, где взять их не из чего
 *                            [--more [--income-item <статья доходов>] [--expense-item <статья расходов>] [--mechanism legacy|2.5]] — остальные документы
 *
 * Тестовые справочники (партнёр, контрагент, договоры, соглашения, номенклатура «ZZ-TEST live …») находятся по
 * наименованию и создаются, только если их нет; их не помечает (номенклатуру УТ 11.5 через OData пометить нельзя).
 * Документы — организации из --org с комментарием «ZZ-TEST live …»; все помечаются на удаление в конце.
 * Журнал операций — во временном каталоге. Код возврата 1 — если хоть одна проверка не прошла.
 */
import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

process.env["ODATA_WRITE_JOURNAL_DIR"] = mkdtempSync(join(tmpdir(), "1c-odata-live-ut-"));

type Json = Record<string, unknown>;
type Result = { err: boolean; sc: Json; text: string };
type Tool = {
  inputSchema: { safeParse: (v: unknown) => { success: boolean; data?: Json; error?: unknown } };
  handler: (
    a: Json,
    e: Json,
  ) => Promise<{ isError?: boolean; structuredContent?: Json; content?: Array<{ text?: string }> }>;
};

const arg = (name: string): string | undefined => {
  const i = process.argv.indexOf(`--${name}`);
  return i >= 0 ? process.argv[i + 1] : undefined;
};
const line = (s = "") => process.stdout.write(`${s}\n`);
const EMPTY = /^0{8}-/;
const q = (s: string) => s.replace(/'/g, "''");

async function main(): Promise<number> {
  const db = arg("db");
  const orgName = arg("org");
  const warehouse = arg("warehouse");
  if (!db || !orgName || !warehouse || !process.argv.includes("--yes")) {
    line(
      "Пишет в базу Управления торговлей. Запуск: npm run test:live:ut -- --db <база> --org <организация> --warehouse <склад> --yes",
    );
    return 2;
  }
  const { loadConfig } = await import("../config/env.js");
  const { ServerContext } = await import("../context.js");
  const { createServer } = await import("../mcp/server.js");
  const cfg = loadConfig();
  const ctx = new ServerContext(cfg);
  const conn = ctx.db(db);
  if (cfg.behavior.readOnly || !conn.cfg.writable) {
    line(`База "${db}" недоступна для записи: нужны READ_ONLY=false и WRITABLE для базы.`);
    return 2;
  }
  const tools = (createServer(ctx) as unknown as { _registeredTools: Record<string, Tool> })._registeredTools;
  const get = async (path: string) => (await conn.client.getCollection(path)).value as Json[];
  /** Подтверждение без operationId сначала делает предпросмотр: без него запись отказывает. */
  const run = async (name: string, a: Json): Promise<Result> => {
    if (a["confirm"] !== true || a["operationId"] !== undefined) return once(name, a);
    const p = await once(name, { ...a, confirm: false });
    return p.err ? p : once(name, { ...a, operationId: p.sc["operationId"] });
  };
  const once = async (name: string, a: Json): Promise<Result> => {
    const t = tools[name];
    if (!t) return { err: true, sc: {}, text: `нет инструмента ${name}` };
    const parsed = t.inputSchema.safeParse({ database: db, ...a });
    if (!parsed.success)
      return { err: true, sc: {}, text: `входные данные: ${JSON.stringify(parsed.error)}` };
    const r = await t.handler(parsed.data!, {});
    return { err: !!r.isError, sc: r.structuredContent ?? {}, text: r.content?.[0]?.text ?? "" };
  };
  /** Предпросмотр → подтверждение; «Код/Номер не уникально» (нумератор копии отстаёт) — новый предпросмотр. */
  const apply = async (name: string, a: Json): Promise<Result> => {
    for (let i = 0; i < 30; i++) {
      const p = await run(name, a);
      if (p.err) return p;
      const c = await run(name, {
        ...a,
        confirm: true,
        ...(p.sc["operationId"] ? { operationId: p.sc["operationId"] } : {}),
      });
      if (!c.err || !/не уникально/.test(c.text)) return c;
    }
    return { err: true, sc: {}, text: "30 попыток: номер или код занят" };
  };

  const rows: Array<[string, boolean, string]> = [];
  const check = (name: string, ok: boolean, detail = "") => rows.push([name, ok, detail]);
  const tag = `ZZ-TEST live ${new Date().toISOString().slice(0, 16)}`;
  const org = (
    await get(`Catalog_Организации?$format=json&$filter=Description eq '${q(orgName)}'&$select=Ref_Key`)
  )[0];
  if (!org) {
    line(`Организация «${orgName}» не найдена.`);
    return 2;
  }
  const orgRef = String(org["Ref_Key"]);
  const first = async (set: string, select: string, filter = "") =>
    (
      await get(
        `${set}?$format=json&$top=1&$orderby=Date desc&$filter=Posted eq true${filter}&$select=${select}`,
      ).catch(() => [] as Json[])
    )[0];

  // --- тестовые справочники: найти по наименованию или создать
  const find = async (set: string, name: string) =>
    (
      await get(
        `${set}?$format=json&$filter=Description eq '${q(name)}' and DeletionMark eq false&$select=Ref_Key`,
      )
    )[0]?.["Ref_Key"] as string | undefined;
  const ensure = async (label: string, set: string, name: string, tool: string, a: Json) => {
    const have = await find(set, name);
    if (have) return have;
    const r = await apply(tool, a);
    check(`справочник: ${label}`, !r.err, r.err ? r.text.slice(0, 160) : "");
    return r.err ? undefined : String(r.sc["ref"]);
  };
  const NAME = "ZZ-TEST live контрагент коннектора";
  const partner = await ensure("партнёр", "Catalog_Партнеры", NAME, "write.counterparty.create_partner", {
    name: NAME,
    relations: ["client", "supplier"],
  });
  const cp = partner
    ? await ensure("контрагент", "Catalog_Контрагенты", NAME, "write.counterparty.create_counterparty", {
        name: NAME,
        legalType: "ЮридическоеЛицо",
        partnerRef: partner,
      })
    : undefined;
  const contract = async (kind: string, name: string) =>
    cp
      ? ensure(name, "Catalog_ДоговорыКонтрагентов", name, "write.catalog.create_contract", {
          organization: orgName,
          counterpartyRef: cp,
          kind,
          name,
        })
      : undefined;
  const ctrClient = await contract("СПокупателем", "ZZ-TEST live договор с покупателем");
  const ctrSupplier = await contract("СПоставщиком", "ZZ-TEST live договор с поставщиком");
  const agreement = async (side: string, set: string, name: string) =>
    cp
      ? ensure(name, set, name, "write.catalog.create_agreement", {
          organization: orgName,
          side,
          counterpartyRef: cp,
          name,
        })
      : undefined;
  const agrClient = await agreement(
    "client",
    "Catalog_СоглашенияСКлиентами",
    "ZZ-TEST live соглашение с клиентом",
  );
  await agreement("supplier", "Catalog_СоглашенияСПоставщиками", "ZZ-TEST live соглашение с поставщиком");
  // Вид номенклатуры — из --kind (пустая база) или как у позиции последнего приобретения (обычный товар этой базы).
  const lastPurchase = await first("Document_ПриобретениеТоваровУслуг", "Товары");
  const sampleItem = ((lastPurchase?.["Товары"] as Json[] | undefined) ?? [])[0]?.["Номенклатура_Key"];
  const kind = arg("kind")
    ? arg("kind")
    : sampleItem
      ? (
          await conn.client.getEntity(
            `Catalog_Номенклатура(guid'${String(sampleItem)}')?$format=json&$select=ВидНоменклатуры_Key`,
          )
        )["ВидНоменклатуры_Key"]
      : undefined;
  const item = kind
    ? await ensure(
        "номенклатура",
        "Catalog_Номенклатура",
        "ZZ-TEST live товар коннектора",
        "write.catalog.create_nomenclature",
        {
          name: "ZZ-TEST live товар коннектора",
          kind,
        },
      )
    : undefined;
  if (!cp || !ctrClient || !ctrSupplier || !item) {
    for (const [name, ok, detail] of rows) line(`${ok ? "✓" : "✗"} ${name.padEnd(52)} ${detail}`);
    line("Тестовые справочники не готовы — документы не создаются.");
    return 1;
  }

  // --- документы: создать → провести со сверкой → (в конце) отменить → пометить
  const made: Array<[string, string, string]> = [];
  const doc = async (label: string, set: string, tool: string, a: Json) => {
    const r = await apply(tool, { comment: tag, ...a });
    if (r.err) return void check(`${label}: создание`, false, r.text.slice(0, 160));
    const ref = String(r.sc["ref"]);
    made.push([label, set, ref]);
    const p = await apply("write.document.post_document", { entitySet: set, ref, post: true });
    check(
      `${label}: проведение со сверкой`,
      !p.err && p.sc["verified"] !== false && p.sc["movementsVerified"] !== false,
      p.err ? p.text.slice(0, 160) : String(p.sc["movementsNote"] ?? "").slice(0, 100),
    );
    return ref;
  };
  const L = (n: number, price: number) => [{ nomenclatureRef: item, quantity: n, price }];
  const party = { organization: orgName, counterpartyRef: cp };
  const vat = arg("vat") ? { vatTaxation: arg("vat") } : {};
  const pur = await doc(
    "приобретение",
    "Document_ПриобретениеТоваровУслуг",
    "write.purchase.create_purchase",
    {
      ...party,
      contractRef: ctrSupplier,
      warehouse,
      lines: L(10, 10),
    },
  );
  const shipment = await doc("реализация", "Document_РеализацияТоваровУслуг", "write.sales.create_shipment", {
    ...party,
    ...vat,
    contractRef: ctrClient,
    ...(agrClient ? { agreementRef: agrClient } : {}),
    warehouse,
    lines: L(1, 100),
  });
  if (pur)
    await doc(
      "возврат поставщику",
      "Document_ВозвратТоваровПоставщику",
      "write.warehouse.create_return_to_supplier",
      {
        ...party,
        contractRef: ctrSupplier,
        warehouse,
        basisRef: pur,
        lines: L(1, 10),
      },
    );
  const order = await doc("заказ клиента", "Document_ЗаказКлиента", "write.sales.create_customer_order", {
    ...party,
    ...vat,
    contractRef: ctrClient,
    ...(agrClient ? { agreementRef: agrClient } : {}),
    warehouse,
    lines: L(1, 100),
  });
  // Счёт клиенту на основании заказа (baseDocumentEntity): основание — именно заказ, 1С принимает и проводит.
  if (order) {
    const invRef = await doc(
      "счёт клиенту на основании заказа",
      "Document_СчетНаОплатуКлиенту",
      "write.sales.create_invoice",
      {
        ...party,
        contractRef: ctrClient,
        lines: L(1, 100),
        basisRef: order,
        baseDocumentEntity: "Document_ЗаказКлиента",
      },
    );
    if (invRef) {
      const inv = await conn.client.getEntity(
        `Document_СчетНаОплатуКлиенту(guid'${invRef}')?$format=json&$select=ДокументОснование,ДокументОснование_Type`,
      );
      check(
        "счёт клиенту: основание — заказ",
        inv["ДокументОснование"] === order &&
          String(inv["ДокументОснование_Type"]).endsWith("Document_ЗаказКлиента"),
        `${String(inv["ДокументОснование_Type"])}`,
      );
    }
  }
  // Реализация по заказу (orderRef): шапка и строки ссылаются на заказ, у строки — код строки заказа; 1С проводит.
  if (order) {
    const byOrder = await doc(
      "реализация по заказу",
      "Document_РеализацияТоваровУслуг",
      "write.sales.create_shipment",
      { ...party, contractRef: ctrClient, warehouse, orderRef: order, lines: L(1, 100) },
    );
    if (byOrder) {
      const SET = "Document_РеализацияТоваровУслуг";
      const linked = async () => {
        const s = await conn.client.getEntity(`${SET}(guid'${byOrder}')?$format=json`);
        const goods = (s["Товары"] as Json[] | undefined) ?? [];
        return {
          ok:
            s["ЗаказКлиента"] === order &&
            goods.length > 0 &&
            goods.every((r) => r["ЗаказКлиента"] === order && !!r["КодСтроки"]),
          detail: `строк ${goods.length}, код ${String(goods[0]?.["КодСтроки"] ?? "—")}, цена ${String(goods[0]?.["Цена"] ?? "—")}`,
        };
      };
      const initial = await linked();
      check("реализация по заказу: заказ в шапке и строках", initial.ok, initial.detail);
    }
  }
  // Счёт-фактура выданный на реализацию; повторный предпросмотр на ту же реализацию предупреждает о дубле.
  if (shipment) {
    const sf = await doc(
      "счёт-фактура выданный",
      "Document_СчетФактураВыданный",
      "write.sales.create_issued_invoice",
      { baseDocumentRef: shipment },
    );
    if (sf) {
      const again = await run("write.sales.create_issued_invoice", {
        baseDocumentRef: shipment,
        comment: tag,
      });
      check(
        "счёт-фактура: повтор на ту же реализацию — предупреждение",
        !again.err && JSON.stringify(again.sc).includes("уже есть счёт-фактура"),
        again.err ? again.text.slice(0, 160) : "",
      );
    }
  }
  const warehouse2 = arg("warehouse2");
  if (warehouse2)
    await doc("перемещение", "Document_ПеремещениеТоваров", "write.warehouse.create_transfer", {
      organization: orgName,
      fromWarehouse: warehouse,
      toWarehouse: warehouse2,
      lines: [{ nomenclatureRef: item, quantity: 1, price: 10 }],
    });
  const surplusSample = await first("Document_ОприходованиеИзлишковТоваров", "ВидЦены_Key,СтатьяДоходов_Key");
  const priceKind = arg("price-kind") ?? surplusSample?.["ВидЦены_Key"];
  if (priceKind && !EMPTY.test(String(priceKind)))
    await doc(
      "оприходование излишков",
      "Document_ОприходованиеИзлишковТоваров",
      "write.warehouse.create_surplus",
      {
        organization: orgName,
        warehouse,
        priceKind: String(priceKind),
        ...(arg("income-item")
          ? { incomeItem: arg("income-item") }
          : surplusSample?.["СтатьяДоходов_Key"]
            ? { incomeItem: String(surplusSample["СтатьяДоходов_Key"]) }
            : {}),
        lines: L(1, 10),
      },
    );
  else
    check(
      "оприходование излишков",
      true,
      "пропущено: в базе нет проведённых оприходований — не из чего взять вид цен",
    );

  // Деньги: статьи ДДС — из последнего проведённого документа той же операции.
  const cashName =
    arg("cash") ??
    ((
      await get(
        `Catalog_Кассы?$format=json&$filter=Owner_Key eq guid'${orgRef}' and DeletionMark eq false&$select=Description`,
      )
    )[0]?.["Description"] as string | undefined);
  const bankName =
    arg("bank") ??
    ((
      await get(
        `Catalog_БанковскиеСчетаОрганизаций?$format=json&$filter=Owner_Key eq guid'${orgRef}' and DeletionMark eq false&$select=Description`,
      )
    )[0]?.["Description"] as string | undefined);
  const cf = async (set: string, op: string) => {
    const given = arg(op === "ОплатаПоставщику" ? "flow-out" : "flow-in");
    if (given) return given;
    const d = await first(
      set,
      "РасшифровкаПлатежа,СтатьяДвиженияДенежныхСредств_Key",
      ` and ХозяйственнаяОперация eq '${op}'`,
    );
    const r = ((d?.["РасшифровкаПлатежа"] as Json[] | undefined) ?? [])[0];
    const v = r?.["СтатьяДвиженияДенежныхСредств_Key"] ?? d?.["СтатьяДвиженияДенежныхСредств_Key"];
    return v && !EMPTY.test(String(v)) ? String(v) : undefined;
  };
  if (cashName) {
    const item = await cf("Document_ПриходныйКассовыйОрдер", "ПоступлениеОплатыОтКлиента");
    await doc("ПКО от клиента", "Document_ПриходныйКассовыйОрдер", "write.money.create_cash_receipt", {
      ...party,
      contractRef: ctrClient,
      operationKind: "ПоступлениеОплатыОтКлиента",
      amount: 10,
      cash: cashName,
      ...(item ? { cashflowItem: item } : {}),
    });
  } else check("ПКО от клиента", true, "пропущено: у организации нет кассы");
  if (bankName) {
    const item = await cf("Document_СписаниеБезналичныхДенежныхСредств", "ОплатаПоставщику");
    await doc(
      "списание безналичных поставщику",
      "Document_СписаниеБезналичныхДенежныхСредств",
      "write.money.create_bank_writeoff",
      {
        ...party,
        contractRef: ctrSupplier,
        operationKind: "ОплатаПоставщику",
        amount: 10,
        orgBankAccount: bankName,
        ...(item ? { cashflowItem: item } : {}),
      },
    );
    // Оплата несколькими строками (settlementLines): поставщику — по двум закупкам, от клиента — по реализации и заказу.
    // Проведение разносит расчёты по объектам расчётов документов-оснований.
    const byObject = async (set: string, ref: string, register: string, bases: string[]) => {
      const objs = await Promise.all(
        bases.map(async (b) => {
          for (const t of [
            "Document_ПриобретениеТоваровУслуг",
            "Document_РеализацияТоваровУслуг",
            "Document_ЗаказКлиента",
          ]) {
            const o = (
              await get(
                `Catalog_ОбъектыРасчетов?$format=json&$filter=Объект eq cast(guid'${b}', '${t}')&$select=Ref_Key`,
              )
            )[0];
            if (o) return String(o["Ref_Key"]);
          }
          return "";
        }),
      );
      const rs =
        (
          (await conn.client
            .getEntity(`${register}(Recorder='${ref}', Recorder_Type='StandardODATA.${set}')?$format=json`)
            .catch(() => ({ RecordSet: [] }))) as { RecordSet?: Json[] }
        ).RecordSet ?? [];
      return objs.map(
        (o) =>
          Math.round(
            rs.filter((r) => r["ОбъектРасчетов_Key"] === o).reduce((t, r) => t + Number(r["Сумма"] ?? 0), 0) *
              100,
          ) / 100,
      );
    };
    const pur2 = pur
      ? await doc("приобретение 2", "Document_ПриобретениеТоваровУслуг", "write.purchase.create_purchase", {
          ...party,
          contractRef: ctrSupplier,
          warehouse,
          lines: L(1, 20),
        })
      : undefined;
    if (pur && pur2) {
      const split = await doc(
        "оплата поставщику по двум закупкам",
        "Document_СписаниеБезналичныхДенежныхСредств",
        "write.money.create_bank_writeoff",
        {
          ...party,
          contractRef: ctrSupplier,
          operationKind: "ОплатаПоставщику",
          amount: 30,
          orgBankAccount: bankName,
          ...(item ? { cashflowItem: item } : {}),
          settlementLines: [
            { basisRef: pur, amount: 10 },
            { basisRef: pur2, amount: 20 },
          ],
        },
      );
      if (split) {
        const got = await byObject(
          "Document_СписаниеБезналичныхДенежныхСредств",
          split,
          "AccumulationRegister_РасчетыСПоставщиками",
          [pur, pur2],
        );
        check(
          "две строки поставщику: расчёты по каждой закупке",
          got[0] === 10 && got[1] === 20,
          JSON.stringify(got),
        );
      }
    }
    if (shipment && order) {
      const inItem = await cf("Document_ПоступлениеБезналичныхДенежныхСредств", "ПоступлениеОплатыОтКлиента");
      const split = await doc(
        "поступление от клиента по реализации и заказу",
        "Document_ПоступлениеБезналичныхДенежныхСредств",
        "write.money.create_payment",
        {
          ...party,
          contractRef: ctrClient,
          operationKind: "ПоступлениеОплатыОтКлиента",
          amount: 15,
          orgBankAccount: bankName,
          ...(inItem ? { cashflowItem: inItem } : {}),
          settlementLines: [
            { basisRef: shipment, amount: 10 },
            { basisRef: order, amount: 5 },
          ],
        },
      );
      if (split) {
        const got = await byObject(
          "Document_ПоступлениеБезналичныхДенежныхСредств",
          split,
          "AccumulationRegister_РасчетыСКлиентами",
          [shipment, order],
        );
        check(
          "две строки от клиента: расчёты по каждому документу",
          got[0] === 10 && got[1] === 5,
          JSON.stringify(got),
        );
      }
    }
    const reqItem = await cf("Document_ЗаявкаНаРасходованиеДенежныхСредств", "ОплатаПоставщику");
    await doc(
      "заявка на расходование",
      "Document_ЗаявкаНаРасходованиеДенежныхСредств",
      "write.money.create_payment_request",
      {
        ...party,
        contractRef: ctrSupplier,
        operationKind: "ОплатаПоставщику",
        payForm: "bank",
        amount: 10,
        orgBankAccount: bankName,
        ...(reqItem ? { cashflowItem: reqItem } : {}),
      },
    );
  } else check("деньги по банку", true, "пропущено: у организации нет банковского счёта");

  // --- ответственный (responsibleRef): действующий пользователь из list_users. Списание безналичных — в
  // «Ответственный», счёт клиенту — в «Менеджер»; у ПКО только «Автор» — отказ до записи.
  const user = (
    (await run("read.catalog.list_users", { limit: 1 })).sc["items"] as Json[] | undefined
  )?.[0]?.["ref"];
  if (typeof user !== "string") check("ответственный", false, "list_users не вернул пользователя");
  else {
    const field = async (set: string, ref: string | undefined, name: string) =>
      ref
        ? String((await conn.client.getEntity(`${set}(guid'${ref}')?$format=json&$select=${name}`))[name])
        : "";
    if (bankName) {
      const item = await cf("Document_СписаниеБезналичныхДенежныхСредств", "ОплатаПоставщику");
      const ref = await doc(
        "списание с ответственным",
        "Document_СписаниеБезналичныхДенежныхСредств",
        "write.money.create_bank_writeoff",
        {
          ...party,
          contractRef: ctrSupplier,
          operationKind: "ОплатаПоставщику",
          amount: 1,
          orgBankAccount: bankName,
          ...(item ? { cashflowItem: item } : {}),
          responsibleRef: user,
        },
      );
      check(
        "ответственный → «Ответственный» списания",
        (await field("Document_СписаниеБезналичныхДенежныхСредств", ref, "Ответственный_Key")) === user,
      );
    }
    const inv = await apply("write.sales.create_invoice", {
      ...party,
      contractRef: ctrClient,
      lines: L(1, 1),
      comment: tag,
      responsibleRef: user,
    });
    if (!inv.err)
      made.push(["счёт клиенту с ответственным", "Document_СчетНаОплатуКлиенту", String(inv.sc["ref"])]);
    check(
      "ответственный → «Менеджер» счёта клиенту",
      !inv.err &&
        (await field("Document_СчетНаОплатуКлиенту", String(inv.sc["ref"]), "Менеджер_Key")) === user,
      inv.err ? inv.text.slice(0, 160) : "",
    );
    if (cashName) {
      const pkoItem = await cf("Document_ПриходныйКассовыйОрдер", "ПоступлениеОплатыОтКлиента");
      const pko = await run("write.money.create_cash_receipt", {
        ...party,
        contractRef: ctrClient,
        operationKind: "ПоступлениеОплатыОтКлиента",
        amount: 1,
        cash: cashName,
        ...(pkoItem ? { cashflowItem: pkoItem } : {}),
        responsibleRef: user,
      });
      check(
        "ответственный в ПКО (только «Автор») — отказ",
        pko.err && pko.text.includes("«Ответственный» или «Менеджер»"),
      );
    }
  }

  // --- документы, которых нет в первой части: возврат клиента, списание, пересчёт, сборка, выдача из кассы, заказ
  // поставщику, полученный счёт-фактура, взаимозачёт, цены, услуги, правка строк и копия. Запуск — с --more.
  if (process.argv.includes("--more")) {
    if (shipment)
      await doc(
        "возврат от клиента",
        "Document_ВозвратТоваровОтКлиента",
        "write.warehouse.create_return_from_customer",
        { ...party, ...vat, contractRef: ctrClient, warehouse, basisRef: shipment, lines: L(1, 100) },
      );
    // Доставка 2.5: только если точки доставки опубликованы. Зону заводят в 1С; нет её — планирование отдельным документом.
    if ((await conn.available()).has("Catalog_ТочкиДоставки")) {
      const zone = await find("Catalog_ЗоныДоставки", "ZZ-TEST зона").catch(() => undefined);
      const place = (name: string, owner: Json) =>
        ensure(name, "Catalog_ТочкиДоставки", name, "write.catalog.create_delivery_point", {
          ...owner,
          name,
          address: `г. Тестовый, ${name}`,
          ...(zone ? { zone } : {}),
        });
      const point = await place("ZZ-TEST live точка клиента", { counterpartyRef: cp });
      const depot = await place("ZZ-TEST live точка склада", { warehouse });
      if (point && depot)
        for (const [label, set, tool] of [
          ["заказ с доставкой", "Document_ЗаказКлиента", "write.sales.create_customer_order"],
          ["реализация с доставкой", "Document_РеализацияТоваровУслуг", "write.sales.create_shipment"],
        ] as const) {
          // Точку склада задаёт основная или единственная: у склада с несколькими без основной 1С документ не проведёт.
          const ref = await doc(label, set, tool, {
            ...party,
            ...vat,
            contractRef: ctrClient,
            warehouse,
            lines: L(1, 100),
            delivery: { pointRef: point, planning: zone ? "document" : "separate" },
          });
          if (!ref) continue;
          const saved = await conn.client.getEntity(`${set}(guid'${ref}')?$format=json`);
          check(
            `${label}: точка и адрес записаны`,
            saved["ТочкаДоставки_Key"] === point && !!saved["АдресДоставки"],
            String(saved["СпособДоставки25"]),
          );
        }
    }
    if (arg("expense-item"))
      await doc("списание недостач", "Document_СписаниеНедостачТоваров", "write.warehouse.create_writeoff", {
        organization: orgName,
        warehouse,
        expenseItem: arg("expense-item"),
        lines: L(1, 10),
      });
    await doc("пересчёт", "Document_ПересчетТоваров", "write.warehouse.create_inventory", {
      organization: orgName,
      warehouse,
      lines: [{ nomenclatureRef: item, factQuantity: 1, accountingQuantity: 1, price: 10 }],
    });
    const kit = kind
      ? await ensure(
          "комплект",
          "Catalog_Номенклатура",
          "ZZ-TEST live комплект коннектора",
          "write.catalog.create_nomenclature",
          { name: "ZZ-TEST live комплект коннектора", kind },
        )
      : undefined;
    if (kit)
      await doc("сборка", "Document_СборкаТоваров", "write.warehouse.create_assembly", {
        organization: orgName,
        warehouse,
        kitRef: kit,
        quantity: 1,
        components: [{ nomenclatureRef: item, quantity: 1 }],
      });
    if (cashName) {
      const out = await cf("Document_РасходныйКассовыйОрдер", "ОплатаПоставщику");
      await doc("РКО поставщику", "Document_РасходныйКассовыйОрдер", "write.money.create_cash_payment", {
        ...party,
        contractRef: ctrSupplier,
        operationKind: "ОплатаПоставщику",
        amount: 5,
        cash: cashName,
        ...(out ? { cashflowItem: out } : {}),
      });
    }
    await doc("заказ поставщику", "Document_ЗаказПоставщику", "write.purchase.create_supplier_order", {
      ...party,
      contractRef: ctrSupplier,
      warehouse,
      lines: L(2, 10),
    });
    if (pur)
      await doc(
        "счёт-фактура полученный",
        "Document_СчетФактураПолученный",
        "write.purchase.create_received_invoice",
        { baseDocumentRef: pur, incomingNumber: "ZZ-1", incomingDate: new Date().toISOString().slice(0, 10) },
      );
    await doc("взаимозачёт", "Document_ВзаимозачетЗадолженности", "write.money.create_debt_adjustment", {
      organization: orgName,
      operation: "offset",
      debtor: { counterpartyRef: cp, lines: [{ contractRef: ctrClient, amount: 5 }] },
      creditor: { counterpartyRef: cp, lines: [{ contractRef: ctrSupplier, amount: 5 }] },
    });
    if (priceKind)
      await doc("установка цен", "Document_УстановкаЦенНоменклатуры", "write.pricing.create_price_setting", {
        priceKind: String(priceKind),
        ...(arg("mechanism") ? { mechanism: arg("mechanism") } : {}),
        lines: [{ itemRef: item, price: 150 }],
      });
    const draft = await apply("write.sales.create_shipment", {
      ...party,
      ...vat,
      contractRef: ctrClient,
      warehouse,
      lines: L(1, 100),
      comment: tag,
    });
    if (draft.err) check("черновик реализации", false, draft.text.slice(0, 160));
    else {
      const SET = "Document_РеализацияТоваровУслуг";
      const ref = String(draft.sc["ref"]);
      made.push(["черновик реализации", SET, ref]);
      const sum = async (r: string) =>
        Number(
          (await conn.client.getEntity(`${SET}(guid'${r}')?$format=json&$select=СуммаДокумента`))[
            "СуммаДокумента"
          ],
        );
      const step = async (name: string, tool: string, a: Json, want: number) => {
        const r = await apply(tool, { entitySet: SET, ref, ...a });
        const got = r.err ? NaN : await sum(ref);
        check(name, got === want, r.err ? r.text.slice(0, 200) : `сумма ${got}`);
      };
      await step(
        "замена строк",
        "write.document.update_document_lines",
        { lines: [{ nomenclatureRef: item, quantity: 2, price: 100 }] },
        200,
      );
      await step(
        "добавление строки",
        "write.document.add_document_line",
        { line: { nomenclatureRef: item, quantity: 1, price: 50 } },
        250,
      );
      await step("удаление строки", "write.document.remove_document_line", { lineNumber: 1 }, 50);
      const up = await apply("write.entity.update_entity", {
        entitySet: SET,
        ref,
        fields: { Комментарий: `${tag} правка` },
      });
      check("правка комментария", !up.err, up.err ? up.text.slice(0, 160) : "");
      const copy = await apply("write.document.copy_document", { entitySet: SET, ref });
      if (!copy.err) made.push(["копия реализации", SET, String(copy.sc["ref"])]);
      check("копия реализации", !copy.err, copy.err ? copy.text.slice(0, 160) : "");
    }
  }

  // --- отмена проведения (в обратном порядке) и пометка удаления
  for (const [label, set, ref] of [...made].reverse()) {
    const posted = await conn.client.getEntity(`${set}(guid'${ref}')?$format=json&$select=Posted`);
    if (posted["Posted"] === true) {
      const u = await apply("write.document.post_document", { entitySet: set, ref, post: false });
      check(
        `${label}: отмена проведения, движений нет`,
        !u.err && u.sc["movementsVerified"] !== false,
        u.err ? u.text.slice(0, 120) : "",
      );
    }
    const m = await run("write.entity.mark_for_deletion", { entitySet: set, ref, mark: true, confirm: true });
    check(`${label}: пометка удаления`, !m.err, m.err ? m.text.slice(0, 120) : "");
  }

  line();
  for (const [name, ok, detail] of rows) line(`${ok ? "✓" : "✗"} ${name.padEnd(52)} ${detail}`);
  const failed = rows.filter(([, ok]) => !ok).length;
  line(`\nИтог: ${rows.length - failed} из ${rows.length} прошли.`);
  return failed === 0 ? 0 : 1;
}

main()
  .then((code) => process.exit(code))
  .catch((e: unknown) => {
    process.stderr.write(`${e instanceof Error ? (e.stack ?? e.message) : String(e)}\n`);
    process.exit(1);
  });
