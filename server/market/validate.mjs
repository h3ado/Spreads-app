// @ts-check
/**
 * Checks market-data requests from the browser before anything reaches a provider.
 * Only these shapes pass; everything else is a 400:
 *
 *   history: { symbol, start: 'YYYY-MM-DD', end: 'YYYY-MM-DD', interval: 0 | 1 | 2 }
 *   quote:   { symbol }
 *   fx:      { from, to, date? }   three-letter currency codes (different), date YYYY-MM-DD
 *   profile: ?symbols=MSFT,XNAS:AAPL   1-20 symbols, comma-separated (GET)
 *   search:  ?q=Microsoft               1-60 characters of letters, digits, spaces and . , & ' - (GET)
 *   fundamental: { symbol, field, period?, fiscalYear? }   a FUNDAMENTAL_FIELDS name, annual | quarter | ttm
 *            (default annual), a year 1900-2200 or null (not with ttm)
 *
 * A symbol is a ticker of letters, digits and . - = ^ (at most 20), optionally behind a
 * four-letter ISO market identifier and a colon (`XNAS:MSFT`), as STOCKHISTORY takes it.
 * Ranges are capped so one cell cannot ask a provider for decades of daily bars.
 */
import { dayNumber, FUNDAMENTAL_FIELDS, FUNDAMENTAL_PERIODS } from './provider.mjs'

export const MAX_MARKET_BODY_BYTES = 4096
const SYMBOL = /^(?:[A-Z]{4}:)?[A-Z0-9^][A-Z0-9.\-=^]{0,19}$/
const DATE = /^(\d{4})-(\d{2})-(\d{2})$/
/** Longest span per interval, in days: 20 years daily, 50 weekly, 100 monthly. */
export const MAX_SPAN_DAYS = /** @type {const} */ ([366 * 20, 366 * 50, 366 * 100])

/**
 * @typedef {{ ok: true, value: string } | { ok: false, message: string }} Check
 * @typedef {{ ok: true, params: { symbol: string, start: string, end: string, interval: 0 | 1 | 2 } } | { ok: false, message: string }} HistoryCheck
 */

/** @param {unknown} value @returns {value is Record<string, unknown>} */
const isObject = (value) => typeof value === 'object' && value !== null && !Array.isArray(value)

/** @param {unknown} raw @returns {Check} */
export function checkSymbol(raw) {
  if (typeof raw !== 'string') return { ok: false, message: 'symbol must be text.' }
  const symbol = raw.trim().toUpperCase()
  if (!SYMBOL.test(symbol)) return { ok: false, message: 'Not a valid ticker symbol.' }
  return { ok: true, value: symbol }
}

/** @param {unknown} raw @returns {Check} */
export function checkDate(raw) {
  if (typeof raw !== 'string') return { ok: false, message: 'Dates must be YYYY-MM-DD.' }
  const match = DATE.exec(raw)
  if (!match) return { ok: false, message: 'Dates must be YYYY-MM-DD.' }
  const year = Number(match[1])
  const day = dayNumber(raw)
  if (year < 1900 || year > 2200 || !Number.isFinite(day) || new Date(day * 86_400_000).toISOString().slice(0, 10) !== raw) return { ok: false, message: 'Not a valid date.' }
  return { ok: true, value: raw }
}

/** @param {unknown} body @returns {HistoryCheck} */
export function validateHistoryRequest(body) {
  if (!isObject(body)) return { ok: false, message: 'The request body must be a JSON object.' }
  for (const key of Object.keys(body)) if (!['symbol', 'start', 'end', 'interval'].includes(key)) return { ok: false, message: `Field "${key}" is not accepted.` }
  const symbol = checkSymbol(body.symbol)
  if (!symbol.ok) return symbol
  const start = checkDate(body.start)
  if (!start.ok) return start
  const end = checkDate(body.end ?? body.start)
  if (!end.ok) return end
  const interval = body.interval ?? 0
  if (interval !== 0 && interval !== 1 && interval !== 2) return { ok: false, message: 'interval must be 0, 1 or 2.' }
  if (start.value > end.value) return { ok: false, message: 'The start date is after the end date.' }
  if (dayNumber(end.value) - dayNumber(start.value) > MAX_SPAN_DAYS[interval]) {
    return { ok: false, message: `The date range is too long for this interval (at most ${Math.round(MAX_SPAN_DAYS[interval] / 366)} years).` }
  }
  return { ok: true, params: { symbol: symbol.value, start: start.value, end: end.value, interval } }
}

/** @param {unknown} body @returns {{ ok: true, params: { symbol: string } } | { ok: false, message: string }} */
export function validateQuoteRequest(body) {
  if (!isObject(body)) return { ok: false, message: 'The request body must be a JSON object.' }
  for (const key of Object.keys(body)) if (key !== 'symbol') return { ok: false, message: `Field "${key}" is not accepted.` }
  const symbol = checkSymbol(body.symbol)
  return symbol.ok ? { ok: true, params: { symbol: symbol.value } } : symbol
}

/** Provider names are file names in server/market/providers/. @param {string} name */
export const isProviderName = (name) => /^[a-z][a-z0-9-]{0,40}$/.test(name)

const CURRENCY = /^[A-Z]{3}$/

/** @param {unknown} raw @returns {Check} */
export function checkCurrency(raw) {
  if (typeof raw !== 'string') return { ok: false, message: 'Currency codes must be text.' }
  const code = raw.trim().toUpperCase()
  return CURRENCY.test(code) ? { ok: true, value: code } : { ok: false, message: 'Not a three-letter currency code.' }
}

/** @param {unknown} body @returns {{ ok: true, params: { from: string, to: string, date: string | null } } | { ok: false, message: string }} */
export function validateFxRequest(body) {
  if (!isObject(body)) return { ok: false, message: 'The request body must be a JSON object.' }
  for (const key of Object.keys(body)) if (!['from', 'to', 'date'].includes(key)) return { ok: false, message: `Field "${key}" is not accepted.` }
  const from = checkCurrency(body.from)
  if (!from.ok) return from
  const to = checkCurrency(body.to)
  if (!to.ok) return to
  if (from.value === to.value) return { ok: false, message: 'The two currencies are the same.' }
  if (body.date === undefined || body.date === null) return { ok: true, params: { from: from.value, to: to.value, date: null } }
  const date = checkDate(body.date)
  if (!date.ok) return date
  return { ok: true, params: { from: from.value, to: to.value, date: date.value } }
}

/** Most symbols one profile request may ask for. */
export const MAX_PROFILE_SYMBOLS = 20

/** @param {URLSearchParams} query @returns {{ ok: true, params: { symbols: string[] } } | { ok: false, message: string }} */
export function validateProfileQuery(query) {
  for (const key of query.keys()) if (key !== 'symbols') return { ok: false, message: `Parameter "${key}" is not accepted.` }
  const raw = query.get('symbols') ?? ''
  const parts = raw.split(',').map((part) => part.trim()).filter(Boolean)
  if (!parts.length) return { ok: false, message: 'symbols is required.' }
  if (parts.length > MAX_PROFILE_SYMBOLS) return { ok: false, message: `At most ${MAX_PROFILE_SYMBOLS} symbols per request.` }
  /** @type {string[]} */
  const symbols = []
  for (const part of parts) {
    const symbol = checkSymbol(part)
    if (!symbol.ok) return symbol
    if (!symbols.includes(symbol.value)) symbols.push(symbol.value)
  }
  return { ok: true, params: { symbols } }
}

const SEARCH_TEXT = /^[\p{L}\p{N} .,&'\-]{1,60}$/u

/** @param {URLSearchParams} query @returns {{ ok: true, params: { q: string } } | { ok: false, message: string }} */
export function validateSearchQuery(query) {
  for (const key of query.keys()) if (key !== 'q') return { ok: false, message: `Parameter "${key}" is not accepted.` }
  const q = (query.get('q') ?? '').trim().replace(/\s+/g, ' ')
  if (!SEARCH_TEXT.test(q)) return { ok: false, message: 'Search text must be 1-60 letters, digits, spaces or . , & \' -' }
  return { ok: true, params: { q } }
}

/**
 * @param {unknown} body
 * @returns {{ ok: true, params: { symbol: string, field: import('./provider.mjs').FundamentalField, period: import('./provider.mjs').FundamentalPeriod, fiscalYear: number | null } } | { ok: false, message: string }}
 */
export function validateFundamentalRequest(body) {
  if (!isObject(body)) return { ok: false, message: 'The request body must be a JSON object.' }
  for (const key of Object.keys(body)) if (!['symbol', 'field', 'period', 'fiscalYear'].includes(key)) return { ok: false, message: `Field "${key}" is not accepted.` }
  const symbol = checkSymbol(body.symbol)
  if (!symbol.ok) return symbol
  const field = typeof body.field === 'string' ? body.field.trim().toLowerCase() : ''
  const fields = /** @type {readonly string[]} */ (FUNDAMENTAL_FIELDS)
  if (!fields.includes(field)) return { ok: false, message: `field must be one of ${fields.join(', ')}.` }
  const period = body.period === undefined || body.period === null ? 'annual' : typeof body.period === 'string' ? body.period.trim().toLowerCase() : ''
  if (!(/** @type {readonly string[]} */ (FUNDAMENTAL_PERIODS)).includes(period)) return { ok: false, message: 'period must be annual, quarter or ttm.' }
  const year = body.fiscalYear ?? null
  if (year !== null && (typeof year !== 'number' || !Number.isInteger(year) || year < 1900 || year > 2200)) return { ok: false, message: 'fiscalYear must be a year between 1900 and 2200.' }
  if (year !== null && period === 'ttm') return { ok: false, message: 'A fiscal year cannot be given with period "ttm".' }
  return {
    ok: true,
    params: {
      symbol: symbol.value,
      field: /** @type {import('./provider.mjs').FundamentalField} */ (field),
      period: /** @type {import('./provider.mjs').FundamentalPeriod} */ (period),
      fiscalYear: year,
    },
  }
}
