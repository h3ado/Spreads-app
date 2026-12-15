// @ts-check
/**
 * =FUNDAMENTAL(ticker, field, [period], [fiscal_year]) on the server: what every provider shares.
 *
 * A provider turns its statements into `StatementRow`s (one per fiscal period, any fields it
 * has, numbers already checked) and `pickFundamental` chooses the row and field:
 *
 * - `annual` / `quarter`: the newest row, or with a fiscal year the row of that year (for
 *   quarters, that year's last quarter the service has);
 * - `ttm`: the provider's own trailing-twelve-months row if it has one, else the four newest
 *   quarters: flows (revenue, profits, EPS, free cash flow) summed, balances (assets, debt, cash,
 *   shares) from the newest quarter. Four quarters that do not follow each other (a gap) are refused.
 *
 * Fiscal year = the calendar year the fiscal year ends in (as the timelines' FY), unless the
 * service says otherwise. A field a row lacks is `no-data`, which the cell shows as #N/A.
 */
import { FUNDAMENTAL_FIELDS, FUNDAMENTAL_PERIODS, MarketError } from './provider.mjs'

/**
 * @typedef {import('./provider.mjs').FundamentalField} Field
 * @typedef {import('./provider.mjs').FundamentalPeriod} Period
 * @typedef {import('./provider.mjs').Fundamental} Fundamental
 * @typedef {{ fiscalYear: number | null, period: string, periodEnd: string, currency: string | null, values: Partial<Record<Field, number>> }} StatementRow
 */

/** Summed over four quarters for a trailing twelve months. */
export const FLOW_FIELDS = new Set(/** @type {Field[]} */ (['revenue', 'gross_profit', 'ebitda', 'operating_income', 'net_income', 'eps', 'free_cash_flow']))
/** Taken from the newest quarter. */
export const BALANCE_FIELDS = new Set(/** @type {Field[]} */ (['shares_out', 'total_assets', 'total_debt', 'cash']))
/** Market values (price-based): from the service's valuation data, not statements. */
export const VALUATION_FIELDS = new Set(/** @type {Field[]} */ (['market_cap', 'pe', 'ev', 'ev_ebitda']))

/** Most statement rows a provider answer is read for. */
export const MAX_ROWS = 200

/** @param {unknown} value @returns {value is Field} */
export const isField = (value) => typeof value === 'string' && /** @type {readonly string[]} */ (FUNDAMENTAL_FIELDS).includes(value)
/** @param {unknown} value @returns {value is Period} */
export const isPeriod = (value) => typeof value === 'string' && /** @type {readonly string[]} */ (FUNDAMENTAL_PERIODS).includes(value)

const DAY = 86_400_000
const dayOf = (/** @type {string} */ iso) => Date.parse(`${iso}T00:00:00Z`) / DAY

/** Newest first, at most MAX_ROWS. @param {StatementRow[]} rows */
export const newestFirst = (rows) => [...rows].sort((a, b) => (a.periodEnd < b.periodEnd ? 1 : a.periodEnd > b.periodEnd ? -1 : 0)).slice(0, MAX_ROWS)

/** The fiscal year of a row: the service's, else the year its period ends in. @param {StatementRow} row */
export const yearOf = (row) => row.fiscalYear ?? Number(row.periodEnd.slice(0, 4))

/**
 * Four consecutive quarters as one trailing-twelve-months row, or null.
 * @param {StatementRow[]} quarters any order
 * @returns {StatementRow | null}
 */
export function ttmFromQuarters(quarters) {
  const four = newestFirst(quarters).slice(0, 4)
  if (four.length < 4) return null
  // Consecutive: each quarter ends 80-100 days after the one before.
  for (let i = 0; i < 3; i++) {
    const gap = dayOf(four[i].periodEnd) - dayOf(four[i + 1].periodEnd)
    if (gap < 80 || gap > 100) return null
  }
  /** @type {Partial<Record<Field, number>>} */
  const values = {}
  for (const field of FLOW_FIELDS) {
    const parts = four.map((row) => row.values[field])
    if (parts.every((v) => typeof v === 'number')) values[field] = /** @type {number[]} */ (parts).reduce((a, b) => a + b, 0)
  }
  for (const field of BALANCE_FIELDS) {
    const v = four[0].values[field]
    if (typeof v === 'number') values[field] = v
  }
  return { fiscalYear: four[0].fiscalYear, period: 'TTM', periodEnd: four[0].periodEnd, currency: four[0].currency, values }
}

/**
 * Chooses the row and reads the field. Throws `no-data` when there is no such row or field.
 * @param {{ label: string, symbol: string, field: Field, period: Period, fiscalYear: number | null, rows: StatementRow[] }} args
 * @returns {Fundamental}
 */
export function pickFundamental({ label, symbol, field, period, fiscalYear, rows }) {
  const ordered = newestFirst(rows)
  const row = fiscalYear === null ? ordered[0] : ordered.find((r) => yearOf(r) === fiscalYear)
  if (!row) {
    throw new MarketError('no-data', fiscalYear === null
      ? `${label} has no ${period === 'quarter' ? 'quarterly' : period === 'ttm' ? 'trailing-twelve-month' : 'annual'} figures for ${symbol}.`
      : `${label} has no ${period === 'quarter' ? 'quarterly' : 'annual'} figures for ${symbol} in fiscal ${fiscalYear}.`)
  }
  const value = row.values[field]
  if (typeof value !== 'number' || !Number.isFinite(value)) throw new MarketError('no-data', `${label} has no ${field} for ${symbol}${period === 'ttm' ? ' (trailing twelve months)' : ` (${row.period} ${yearOf(row)})`}.`)
  return { symbol, field, period, fiscalYear: yearOf(row), periodEnd: row.periodEnd, value, currency: row.currency }
}

/** The trailing-twelve-months rows for a provider that only has quarters. @param {StatementRow[]} quarters */
export function ttmRows(quarters) {
  const row = ttmFromQuarters(quarters)
  return row ? [row] : []
}

/** `no-data` for a field a provider does not offer at all. @param {string} label @param {Field} field @param {string} [why] */
export const unsupported = (label, field, why = '') => new MarketError('no-data', `${label} does not provide ${field}${why ? ` ${why}` : ''}.`)
