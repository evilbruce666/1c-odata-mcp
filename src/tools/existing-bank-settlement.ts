import { traits } from "./traits.js";
import type { McpServer } from "@modelcontextprotocol/server";
import type { ServerContext } from "../context.js";
import { z } from "zod";
import {
  alignBankPaymentAmounts,
  alignBankPaymentInput,
  applyBankSettlementSettings,
  bankSettlementInput,
} from "../odata/existing-bank-settlement.js";
import { databaseField, guard, ok } from "./_shared.js";
export function registerExistingBankSettlementTools(server: McpServer, ctx: ServerContext): void {
  server.registerTool(
    "write.document.apply_bank_settlement_settings",
    {
      title: "Применить счета расчётов к существующему банковскому документу",
      _meta: traits({ write: "once", destructive: true, receipt: true }),
      description:
        "Применяет унаследованные счета расчётов/авансов и выбранный договор к существующему НЕПРОВЕДЁННОМУ банковскому документу с точной expectedDataVersion/If-Match. Явная сторона supplier/customer обязательна, включая договор Прочее. Необязательный counterpartyRef заполняет только нулевую ссылку контрагента документа; требует существующий неудалённый элемент и точного владельца договора. Замена заполненного контрагента и подбор по названию/договору запрещены. Поддерживает опубликованные GUID и составной тип контрагента. Контрольное чтение проверяет договор, оба счёта, суммы платежа, налог и аналитику; пересчитанные курс, кратность и сумма взаиморасчётов не сравниваются с прежними. Условные единицы с иной валютой документа пока не поддержаны, курс не угадывается; несколько строк отклоняются. Предпросмотр связан с payload, документом, явно выбранным контрагентом, договором и результатом подбора. Отмена проведения и проведение выполняются отдельными вызовами; unknown удерживается без повторной записи.",
      inputSchema: z.object({
        database: databaseField,
        ...bankSettlementInput,
        confirm: z.boolean().default(false),
      }),
      outputSchema: z.object({}).passthrough(),
    },
    (args) =>
      guard("write.document.apply_bank_settlement_settings", async () =>
        ok(await applyBankSettlementSettings(ctx.db(args.database), args, args.confirm)),
      ),
  );

  server.registerTool(
    "write.document.align_bank_payment_amounts",
    {
      title: "Выровнять сумму расшифровки банковского документа",
      _meta: traits({ write: "once", destructive: true, receipt: true }),
      description:
        "Выравнивает строки «Расшифровки платежа» существующего НЕПРОВЕДЁННОГО банковского поступления или списания по сумме документа: сумма платежа и сумма взаиморасчётов = сумма документа (одна строка), курс и кратность 1, НДС по ставке строки. Для случая, когда сумма в шапке есть, а в строке пусто или другая — иначе 1С проведёт документ с неверными проводками по расчётам. Несколько строк (оплата по нескольким договорам) — каждая по своей сумме: lineAmounts (суммы по строкам, в сумме — сумма документа) или уже стоящие в строках суммы, если они сходятся с документом; как разнести сумму, не угадывается. Только рубли и договоры в рублях без условных единиц; валюта и неизвестная ставка НДС — отказ. Нужна точная expectedDataVersion; предпросмотр показывает «было → станет», остальные поля сохраняются, контрольное чтение после записи. Проведение — отдельным вызовом post_document.",
      inputSchema: z.object({
        database: databaseField,
        ...alignBankPaymentInput,
        confirm: z.boolean().default(false),
      }),
      outputSchema: z.object({}).passthrough(),
    },
    (args) =>
      guard("write.document.align_bank_payment_amounts", async () =>
        ok(await alignBankPaymentAmounts(ctx.db(args.database), args, args.confirm)),
      ),
  );
}
