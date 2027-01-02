import { afterEach, describe, expect, it, vi } from "vitest";
import { callServer, callTool, type ToolResult } from "./helpers/call-tool.js";
import { fake1C } from "./helpers/fake-1c.js";
import { SNAPSHOT_REF as id } from "./helpers/metadata-snapshot.js";
import { EMPTY, g } from "./helpers/mini-1c.js";

/**
 * Банковский счёт по Ref_Key, который принадлежит другому получателю, поставщику или организации: отказ до записи. Через
 * OData 1С такой счёт принимает, и платёж ушёл бы не туда.
 */
afterEach(() => vi.unstubAllGlobals());

type Args = Record<string, unknown>;
const ACCOUNTS = "Catalog_БанковскиеСчета";
const [ACCOUNT, OTHER] = [g("a", 1), g("b", 2)];
const text = (r: ToolResult) => r.content?.[0]?.text ?? "";

const line = { nomenclatureRef: id, quantity: 1, price: 10 };
const payout = { counterpartyRef: id, amount: 10, number: "1", purposeText: "x", recipientText: "x" };
const invoice = { counterpartyRef: id, lines: [line] };

const CASES: Array<[string, string, Args]> = [
  ["write.money.create_payout_order", "counterpartyAccountRef", payout],
  ["write.money.create_payout_order", "orgBankAccount", payout],
  ["write.purchase.create_supplier_invoice", "supplierBankAccountRef", invoice],
  ["write.sales.create_invoice", "orgBankAccount", invoice],
  ["write.sales.create_shipment", "orgBankAccount", { ...invoice, contractRef: id }],
];

/** Один вызов; account — поля карточки счёта ACCOUNT. */
async function call(name: string, args: Args, account: Args, hidden: string[] = []) {
  const { result, fake } = await callTool(
    name,
    args,
    (q) => (q.base === ACCOUNTS ? [{ Ref_Key: ACCOUNT, ...account }] : undefined),
    undefined,
    hidden,
  );
  return { result, requests: fake.requests };
}

/** Вызов, в котором 1С на чтение карточки счёта отвечает ошибкой. */
async function callWithError(name: string, args: Args, status: number, message: string) {
  const fake = fake1C({ READ_ONLY: "true", ODATA_RETRIES: "0" });
  const inner = globalThis.fetch;
  vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) =>
    decodeURIComponent(String(url)).includes(`${ACCOUNTS}(guid'${ACCOUNT}')`)
      ? new Response(JSON.stringify({ "odata.error": { code: "-1", message: { value: message } } }), {
          status,
        })
      : inner(url, init),
  );
  return callServer(fake.ctx, name, args);
}

describe("банковский счёт другого владельца — отказ в предпросмотре", () => {
  it.each(CASES)("%s: %s", async (name, param, args) => {
    const { result, requests } = await call(name, { ...args, [param]: ACCOUNT }, { Owner: OTHER });
    expect(result.isError, text(result)).toBe(true);
    expect(text(result)).toContain(`Счёт ${param} принадлежит не `);
    expect(text(result)).toContain("Ничего не записано");
    expect(requests.filter((r) => r.method !== "GET")).toEqual([]);
  });

  it.each(CASES)("%s: %s — свой счёт проходит, в документ пишется он", async (name, param, args) => {
    for (const ref of [ACCOUNT, ACCOUNT.toUpperCase()]) {
      const { result } = await call(name, { ...args, [param]: ref }, { Owner: id });
      expect(result.isError, text(result)).toBeFalsy();
      expect(text(result)).toContain(ref);
      expect(text(result)).not.toContain("не проверен");
    }
  });
});

describe("у кого сверка не мешает", () => {
  it.each(
    CASES.flatMap(([name, param, args]) => [
      [name, param, args, 403, "Доступ запрещён"] as const,
      [name, param, args, 500, "Нарушение прав доступа!"] as const,
    ]),
  )(
    "%s: %s — нет прав на справочник (%#): документ создаётся, владелец назван непроверенным",
    async (name, param, args, status, message) => {
      const r = await callWithError(name, { ...args, [param]: ACCOUNT }, status, message);
      expect(r.isError, text(r)).toBeFalsy();
      expect(text(r)).toContain(`владелец счёта ${param} не проверен`);
    },
  );

  it("справочник не опубликован или владелец у счёта не заполнен — как раньше", async () => {
    const args = { ...payout, counterpartyAccountRef: ACCOUNT };
    const hidden = await call("write.money.create_payout_order", args, { Owner: OTHER }, [ACCOUNTS]);
    expect(hidden.result.isError, text(hidden.result)).toBeFalsy();
    const empty = await call("write.money.create_payout_order", args, { Owner: EMPTY });
    expect(empty.result.isError, text(empty.result)).toBeFalsy();
  });

  it("нулевая ссылка — счёт не задан, а не «не найден»", async () => {
    const r = await call("write.money.create_payout_order", { ...payout, counterpartyAccountRef: EMPTY }, {});
    expect(r.result.isError, text(r.result)).toBeFalsy();
  });

  it("счёт не задан — справочник ради сверки не читается", async () => {
    const { requests } = await call("write.purchase.create_supplier_invoice", invoice, { Owner: OTHER });
    expect(requests.filter((r) => r.resource === ACCOUNTS)).toEqual([]);
  });
});

it("счёта с такой ссылкой нет — отказ, а не битая ссылка в документе", async () => {
  const args = { ...payout, counterpartyAccountRef: ACCOUNT };
  const r = await callWithError("write.money.create_payout_order", args, 404, "Экземпляр сущности не найден");
  expect(r.isError, text(r)).toBe(true);
  expect(text(r)).toContain("[not_found]");
});
