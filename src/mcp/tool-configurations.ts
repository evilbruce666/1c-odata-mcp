/**
 * Инструменты, которые в конфигурации всегда отказывают. С настройкой TOOLS_CONFIGURATIONS сервер их не показывает:
 * меньше описаний в контексте модели и меньше похожих имён. Настройка явная, а не по базе: список инструментов нужен
 * клиенту до первого ответа 1С, а база в этот момент может не отвечать.
 *
 * Здесь только то, что инструмент отказывает из-за самой конфигурации, а не из-за аргументов или состава OData. Сверка с
 * настоящими отказами на схемах четырёх конфигураций — test/tool-configurations.test.ts.
 */
export const CONFIGURATIONS = ["bp", "ut", "ka", "erp", "rtl", "unf"] as const;
export type Configuration = (typeof CONFIGURATIONS)[number];

const BP = ["bp"] as const;
const UT = ["ut"] as const;
const KA = ["ka", "erp"] as const;
/** Розница 3.0 и УНФ устроены одинаково. */
const RETAIL = ["rtl", "unf"] as const;

const USELESS: ReadonlyArray<[readonly Configuration[], readonly string[]]> = [
  [
    BP,
    [
      "write.counterparty.create_partner",
      "write.catalog.create_agreement",
      "write.catalog.create_characteristic",
      "write.catalog.create_warehouse",
      "write.catalog.create_cash_desk",
      "write.catalog.create_nomenclature_kind",
      "write.catalog.create_delivery_point",
      "write.organization.create_organization",
      "write.organization.update_organization",
      "write.organization.create_bank_account",
      "write.organization.update_bank_account",
      "write.organization.set_responsible_person",
      "write.sales.create_customer_order",
      "write.purchase.create_supplier_order",
      "write.money.create_payment_request",
      "write.money.create_opening_settlements",
      "write.money.create_opening_cash",
      "write.warehouse.create_opening_stock",
      "write.crm.create_deal",
      "write.crm.update_deal",
      "write.crm.move_deal",
      "read.crm.get_deals",
      "read.accounting.get_item_group_accounts",
      "read.analytics.get_open_customer_orders",
      "read.analytics.get_open_supplier_orders",
      "read.analytics.get_last_purchase_prices",
      "read.analytics.get_purchases_report",
      "read.analytics.get_partner_settlements",
      "read.analytics.get_sales_register",
      "read.analytics.get_warehouse_stock",
    ],
  ],
  [
    [...UT, ...KA],
    [
      "write.accounting.set_contract_settlement_settings",
      "write.accounting.set_settlement_settings",
      "read.accounting.get_contract_settlement_settings",
      "read.accounting.get_settlement_settings",
      "write.document.apply_bank_settlement_settings",
      "write.document.align_bank_payment_amounts",
      "write.counterparty.create_group",
      "write.counterparty.set_group",
      "write.counterparty.create_reconciliation_act",
      "write.sales.create_services_act",
      "write.purchase.create_supplier_invoice",
      "write.money.create_payout_order",
      "read.accounting.get_tax_calendar",
      "read.analytics.get_unpaid_invoices",
    ],
  ],
  [
    [...UT, ...RETAIL],
    [
      "read.accounting.get_account_turnover",
      "read.accounting.get_account_card",
      "read.accounting.get_balance_origin",
      "read.accounting.get_document_postings",
      "read.accounting.check_month_close",
      "read.accounting.get_item_group_accounts",
      "read.analytics.get_debtors",
      "read.analytics.get_creditors",
      "read.counterparty.get_reconciliation",
    ],
  ],
  [
    RETAIL,
    [
      "write.counterparty.create_partner",
      "write.catalog.create_agreement",
      "write.catalog.create_warehouse",
      "write.catalog.create_cash_desk",
      "write.catalog.create_nomenclature_kind",
      "write.catalog.create_delivery_point",
      "write.organization.create_organization",
      "write.organization.update_organization",
      "write.organization.create_bank_account",
      "write.organization.update_bank_account",
      "write.organization.set_responsible_person",
      "write.accounting.set_contract_settlement_settings",
      "write.accounting.set_settlement_settings",
      "read.accounting.get_contract_settlement_settings",
      "read.accounting.get_settlement_settings",
      "write.document.apply_bank_settlement_settings",
      "write.document.align_bank_payment_amounts",
      "write.document.create_correction",
      "write.document.update_document_lines",
      "write.counterparty.create_reconciliation_act",
      "write.warehouse.create_requisition",
      "write.sales.create_act",
      "write.sales.create_services_act",
      "write.sales.create_commission_report",
      "write.money.create_payout_order",
      "write.money.create_payment_request",
      "write.crm.create_deal",
      "write.crm.update_deal",
      "write.crm.move_deal",
      "read.crm.get_deals",
      "read.analytics.get_commission_pending",
      "read.accounting.get_tax_calendar",
    ],
  ],
];

/** Инструмент отказал бы во всех перечисленных конфигурациях. */
export function uselessFor(name: string, configurations: readonly Configuration[]): boolean {
  return configurations.every((c) =>
    USELESS.some(([where, names]) => where.includes(c) && names.includes(name)),
  );
}
/** Имена из таблицы — чтобы тест заметил переименованный инструмент. */
export const TABLED_TOOLS: readonly string[] = [...new Set(USELESS.flatMap(([, names]) => names))];
