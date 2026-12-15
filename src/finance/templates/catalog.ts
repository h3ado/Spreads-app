/**
 * The template list for menus, without the builders (those load with the finance
 * tools when a template is opened). Ids match src/finance/templates/index.ts.
 */
export const TEMPLATE_CATALOG = [
  { id: 'dcf', title: 'DCF valuation' },
  { id: 'comps', title: 'Trading comparables' },
  { id: 'lbo', title: 'LBO model' },
  { id: 'three-statement', title: 'Three-statement model' },
  { id: 'loan', title: 'Loan amortisation' },
  { id: 'dated-cash-flows', title: 'Dated cash flows (XIRR)' },
] as const

export type TemplateId = typeof TEMPLATE_CATALOG[number]['id']

/** The command that opens a template as a new workbook (registered by installFinance). */
export const templateCommandId = (id: string): string => `finance.template.${id}`

/** Templates that open a guided builder instead of a fixed workbook (the builder's dialog). */
export const BUILDER_TEMPLATES: ReadonlySet<string> = new Set(['three-statement', 'dcf', 'comps', 'lbo'])

/** The command that opens the three-statement model builder (Finance › Build Model). */
export const BUILD_THREE_STATEMENT_COMMAND = 'finance.build.three-statement'

/** Finance › Build Model › Debt Schedule… and Distribution Waterfall… (src/finance/blocks). */
export const BUILD_DEBT_COMMAND = 'finance.build.debt'
export const BUILD_WATERFALL_COMMAND = 'finance.build.waterfall'
/** Commands of the valuation builders (Finance › Build Model › DCF… / Trading Comps… / LBO…). */
export const BUILD_DCF_COMMAND = 'finance.build.dcf'
export const BUILD_COMPS_COMMAND = 'finance.build.comps'
export const BUILD_LBO_COMMAND = 'finance.build.lbo'

let launcher: ((id: string) => void) | null = null

/** Set by installFinance: opens a builder's dialog on the active workbook. */
export function setModelBuilderLauncher(next: ((id: string) => void) | null): void {
  launcher = next
}

/** Opens a builder's dialog (false before the finance tools are installed). */
export function launchModelBuilder(id: string): boolean {
  if (!launcher) return false
  launcher(id)
  return true
}
