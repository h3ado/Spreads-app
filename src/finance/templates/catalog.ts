/**
 * The template list for menus, without the builders (those load with the finance
 * tools when a template is opened). Ids match src/finance/templates/index.ts.
 */
export const TEMPLATE_CATALOG = [
  { id: 'dcf', title: 'DCF valuation' },
  { id: 'comps', title: 'Trading comparables' },
  { id: 'lbo', title: 'LBO model' },
  { id: 'portfolio', title: 'Portfolio tracker' },
  { id: 'three-statement', title: 'Three-statement model' },
  { id: 'loan', title: 'Loan amortisation' },
  { id: 'dated-cash-flows', title: 'Dated cash flows (XIRR)' },
] as const

export type TemplateId = typeof TEMPLATE_CATALOG[number]['id']

/** The command that opens a template as a new workbook (registered by installFinance). */
export const templateCommandId = (id: string): string => `finance.template.${id}`

/** Templates that open a guided builder instead of a fixed workbook (the builder's dialog). */
export const BUILDER_TEMPLATES: ReadonlySet<string> = new Set(['three-statement', 'dcf', 'comps', 'lbo', 'portfolio'])

/** The command that opens the three-statement model builder (Finance › Build Model). */
export const BUILD_THREE_STATEMENT_COMMAND = 'finance.build.three-statement'

/** Finance › Build Model › Debt Schedule… and Distribution Waterfall… (src/finance/blocks). */
export const BUILD_DEBT_COMMAND = 'finance.build.debt'
export const BUILD_WATERFALL_COMMAND = 'finance.build.waterfall'
/** Commands of the valuation builders (Finance › Build Model › DCF… / Trading Comps… / LBO…). */
export const BUILD_DCF_COMMAND = 'finance.build.dcf'
export const BUILD_COMPS_COMMAND = 'finance.build.comps'
export const BUILD_LBO_COMMAND = 'finance.build.lbo'
/** Finance › Build Model › Portfolio Tracker…: the portfolio tracker builder (src/finance/portfolio). */
export const BUILD_PORTFOLIO_COMMAND = 'finance.build.portfolio'
/** Finance › Build Model › Consolidation… (src/finance/consolidation). */
export const BUILD_CONSOLIDATION_COMMAND = 'finance.build.consolidation'
/** Finance › Build Model › Schedules ▸: the app's menu of the four schedules. */
export const SCHEDULES_MENU_COMMAND = 'finance.menu.schedules'
/** Finance › Build Model › Schedules ▸ … (src/finance/schedules): command id → builder id. */
export const SCHEDULE_COMMANDS = [
  ['finance.build.depreciation', 'depreciation', 'Depreciation…', 'Asset register (cost, in-service date, life, salvage; straight line, declining balance, double declining with a switch to straight line, sum of the years’ digits; full, mid-period or half-year convention): depreciation and net book value per period and a capex roll-forward'],
  ['finance.build.lease', 'lease', 'Leases…', 'IFRS 16 or ASC 842 lease: payment schedule, lease liability (interest, payments, current and non-current), right-of-use asset; ASC 842 operating leases as one straight-line cost'],
  ['finance.build.deferred-revenue', 'deferred-revenue', 'Deferred Revenue…', 'Contracts billed and recognised straight-line by day or month: revenue per period and the deferred revenue roll-forward'],
  ['finance.build.cap-table', 'cap-table', 'Cap Table…', 'Founders, option pool, priced rounds and SAFEs or convertible notes (cap and discount): shares and fully diluted ownership after each round, and an exit waterfall for 1x non-participating preferred'],
] as const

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
