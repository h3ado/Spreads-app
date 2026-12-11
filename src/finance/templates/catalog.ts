/**
 * The template list for menus, without the builders (those load with the finance
 * tools when a template is opened). Ids match src/finance/templates/index.ts.
 */
export const TEMPLATE_CATALOG = [
  { id: 'dcf', title: 'DCF valuation' },
  { id: 'lbo', title: 'LBO model' },
  { id: 'three-statement', title: 'Three-statement model' },
  { id: 'loan', title: 'Loan amortisation' },
  { id: 'dated-cash-flows', title: 'Dated cash flows (XIRR)' },
] as const

export type TemplateId = typeof TEMPLATE_CATALOG[number]['id']

/** The command that opens a template as a new workbook (registered by installFinance). */
export const templateCommandId = (id: string): string => `finance.template.${id}`
