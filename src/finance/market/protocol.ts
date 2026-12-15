/**
 * Market data shared by the formula engine (STOCKHISTORY, STOCKQUOTE), the UI
 * thread (fetching, saving with the workbook) and the server route
 * (server/market-proxy.mjs). Pure: no DOM, no engine imports, so it is part of
 * the worker bundle.
 */

export type Interval = 0 | 1 | 2

export interface Bar {
  /** `YYYY-MM-DD` */
  date: string
  open: number
  high: number
  low: number
  close: number
  volume: number
}

export interface History {
  symbol: string
  name: string
  currency: string
  /** Oldest first. */
  rows: Bar[]
}

export interface Quote {
  symbol: string
  name: string
  currency: string
  price: number
  change: number
  changePercent: number
  volume: number
  marketCap: number | null
  asOf: string
}

/** How many units of `to` one unit of `from` buys, on `date` (the last day with a rate on or before the day asked for). */
export interface FxRate {
  from: string
  to: string
  rate: number
  /** `YYYY-MM-DD` */
  date: string
}

export const FUNDAMENTAL_FIELDS = [
  'revenue', 'gross_profit', 'ebitda', 'operating_income', 'net_income', 'eps', 'shares_out', 'total_assets', 'total_debt', 'cash',
  'free_cash_flow', 'market_cap', 'pe', 'ev', 'ev_ebitda',
] as const
export type FundamentalField = typeof FUNDAMENTAL_FIELDS[number]
export const FUNDAMENTAL_PERIODS = ['annual', 'quarter', 'ttm'] as const
export type FundamentalPeriod = typeof FUNDAMENTAL_PERIODS[number]

/** One figure from a company's statements or market values (=FUNDAMENTAL). */
export interface Fundamental {
  symbol: string
  field: FundamentalField
  period: FundamentalPeriod
  fiscalYear: number | null
  /** `YYYY-MM-DD` the figure is for, when known. */
  periodEnd: string | null
  value: number
  currency: string | null
}

export type MarketRequest =
  | { kind: 'history'; symbol: string; start: string; end: string; interval: Interval }
  | { kind: 'quote'; symbol: string }
  /** `date` null: the latest rate. */
  | { kind: 'fx'; from: string; to: string; date: string | null }
  /** `fiscalYear` null: the latest. */
  | { kind: 'fundamental'; symbol: string; field: FundamentalField; period: FundamentalPeriod; fiscalYear: number | null }

/** Error codes the server reports (server/market/provider.mjs). */
export type MarketErrorCode = 'invalid-request' | 'not-found' | 'no-data' | 'rate-limited' | 'not-configured' | 'upstream' | 'unavailable'

/** What a cell can show for one request. */
export type MarketEntry =
  | { state: 'done'; data: History | Quote | FxRate | Fundamental; fetchedAt: number }
  | { state: 'error'; code: MarketErrorCode; message: string }

export const NOT_CONFIGURED_MESSAGE = 'Market data provider not configured — see docs/market-data.md'

/** The cache key of a request: the same for every cell that asks the same question. */
export function requestKey(request: MarketRequest): string {
  if (request.kind === 'fundamental') return JSON.stringify(['fundamental', request.symbol, request.field, request.period, request.fiscalYear])
  if (request.kind === 'fx') return JSON.stringify(['fx', request.from, request.to, request.date])
  return request.kind === 'history'
    ? JSON.stringify(['history', request.symbol, request.start, request.end, request.interval])
    : JSON.stringify(['quote', request.symbol])
}

export function requestOfKey(key: string): MarketRequest | null {
  try {
    const parts = JSON.parse(key) as unknown[]
    if (parts[0] === 'quote' && typeof parts[1] === 'string') return { kind: 'quote', symbol: parts[1] }
    if (parts[0] === 'fundamental' && typeof parts[1] === 'string' && isFundamentalField(parts[2]) && isFundamentalPeriod(parts[3])
      && (parts[4] === null || (typeof parts[4] === 'number' && Number.isInteger(parts[4])))) {
      return { kind: 'fundamental', symbol: parts[1], field: parts[2], period: parts[3], fiscalYear: parts[4] as number | null }
    }
    if (parts[0] === 'fx' && typeof parts[1] === 'string' && typeof parts[2] === 'string' && (parts[3] === null || typeof parts[3] === 'string')) {
      return { kind: 'fx', from: parts[1], to: parts[2], date: parts[3] }
    }
    if (parts[0] === 'history' && typeof parts[1] === 'string' && typeof parts[2] === 'string' && typeof parts[3] === 'string' && (parts[4] === 0 || parts[4] === 1 || parts[4] === 2)) {
      return { kind: 'history', symbol: parts[1], start: parts[2], end: parts[3], interval: parts[4] }
    }
  } catch {
    // not a key
  }
  return null
}

export const isFundamentalField = (value: unknown): value is FundamentalField => typeof value === 'string' && (FUNDAMENTAL_FIELDS as readonly string[]).includes(value)
export const isFundamentalPeriod = (value: unknown): value is FundamentalPeriod => typeof value === 'string' && (FUNDAMENTAL_PERIODS as readonly string[]).includes(value)

/** A field name as typed: case, spaces and dashes don't matter ("Net Income", "net-income"); a few common aliases. */
export function fundamentalField(text: string): FundamentalField | null {
  const key = text.trim().toLowerCase().replace(/[\s-]+/g, '_')
  const aliases: Record<string, FundamentalField> = {
    sales: 'revenue', total_revenue: 'revenue', shares: 'shares_out', shares_outstanding: 'shares_out', fcf: 'free_cash_flow', debt: 'total_debt',
    assets: 'total_assets', marketcap: 'market_cap', p_e: 'pe', pe_ratio: 'pe', enterprise_value: 'ev', ev_to_ebitda: 'ev_ebitda', 'ev/ebitda': 'ev_ebitda',
  }
  return isFundamentalField(key) ? key : aliases[key] ?? null
}

export function fundamentalPeriod(text: string): FundamentalPeriod | null {
  const key = text.trim().toLowerCase()
  if (key === '' || key === 'annual' || key === 'year' || key === 'fy') return 'annual'
  if (key === 'quarter' || key === 'quarterly' || key === 'q') return 'quarter'
  if (key === 'ttm' || key === 'ltm') return 'ttm'
  return null
}

// ---------------------------------------------------------------------------
// Arguments (kept in step with server/market/validate.mjs)
// ---------------------------------------------------------------------------

const SYMBOL = /^(?:[A-Z]{4}:)?[A-Z0-9^][A-Z0-9.\-=^]{0,19}$/
/** Longest span per interval, in days: 20 years daily, 50 weekly, 100 monthly. */
export const MAX_SPAN_DAYS: readonly [number, number, number] = [366 * 20, 366 * 50, 366 * 100]

/** A three-letter ISO 4217 currency code, upper-cased, or null. */
export function normaliseCurrency(text: string): string | null {
  const code = text.trim().toUpperCase()
  return /^[A-Z]{3}$/.test(code) ? code : null
}

export function normaliseSymbol(text: string): string | null {
  const symbol = text.trim().toUpperCase()
  return SYMBOL.test(symbol) ? symbol : null
}

const DAY_MS = 86_400_000
/** Days between 1899-12-30 (serial 0) and 1970-01-01. */
const SERIAL_OFFSET = 25569

export const serialToIso = (serial: number): string => new Date((Math.floor(serial) - SERIAL_OFFSET) * DAY_MS).toISOString().slice(0, 10)
export const isoToSerial = (iso: string): number => Math.round(Date.parse(`${iso}T00:00:00Z`) / DAY_MS) + SERIAL_OFFSET
const dayNumber = (iso: string) => Math.round(Date.parse(`${iso}T00:00:00Z`) / DAY_MS)

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']

/** A date typed as text, as Excel reads it in an en-US workbook: ISO, M/D/YYYY, "Jan 5, 2024", "5 Jan 2024". Serial or null. */
export function parseDateText(text: string): number | null {
  const s = text.trim()
  let y: number, m: number, d: number
  let match = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s)
  if (match) [y, m, d] = [Number(match[1]), Number(match[2]), Number(match[3])]
  else if ((match = /^(\d{1,2})[/-](\d{1,2})[/-](\d{2}|\d{4})$/.exec(s))) {
    ;[m, d, y] = [Number(match[1]), Number(match[2]), Number(match[3])]
    if (y < 100) y += y < 30 ? 2000 : 1900
  } else if ((match = /^([A-Za-z]{3})[a-z]*\.?\s+(\d{1,2}),?\s+(\d{4})$/.exec(s))) {
    ;[m, d, y] = [MONTHS.indexOf(match[1].toLowerCase()) + 1, Number(match[2]), Number(match[3])]
  } else if ((match = /^(\d{1,2})[\s-]([A-Za-z]{3})[a-z]*[\s-](\d{4})$/.exec(s))) {
    ;[d, m, y] = [Number(match[1]), MONTHS.indexOf(match[2].toLowerCase()) + 1, Number(match[3])]
  } else return null
  if (m < 1 || m > 12 || d < 1 || d > 31) return null
  const date = new Date(Date.UTC(y, m - 1, d))
  if (date.getUTCMonth() !== m - 1) return null
  return Math.round(date.getTime() / DAY_MS) + SERIAL_OFFSET
}

/** The first day of the week (Monday) or month containing a date, as STOCKHISTORY's first row. */
export function periodStart(iso: string, interval: Interval): string {
  if (interval === 2) return `${iso.slice(0, 7)}-01`
  if (interval === 1) {
    const day = dayNumber(iso)
    return new Date((day - ((day + 3) % 7)) * DAY_MS).toISOString().slice(0, 10)
  }
  return iso
}

export function spanTooLong(start: string, end: string, interval: Interval): boolean {
  return dayNumber(end) - dayNumber(start) > MAX_SPAN_DAYS[interval]
}

// ---------------------------------------------------------------------------
// Results
// ---------------------------------------------------------------------------

export type Cell = string | number | null

export const PROPERTY_NAMES = ['Date', 'Close', 'Open', 'High', 'Low', 'Volume'] as const

/**
 * STOCKHISTORY's array: optional identifier row (headers = 2), optional header row
 * (headers >= 1), then one row per period, oldest first, with the chosen properties
 * in the order given. Dates are serial numbers, unformatted, as in Excel.
 */
export function historyGrid(history: History, headers: 0 | 1 | 2, properties: number[]): Cell[][] {
  const out: Cell[][] = []
  if (headers === 2) out.push(properties.map((_, i) => (i === 0 ? `${history.name} (${history.symbol})` : null)))
  if (headers >= 1) out.push(properties.map((p) => PROPERTY_NAMES[p]))
  for (const bar of history.rows) {
    out.push(properties.map((p) => {
      switch (p) {
        case 0: return isoToSerial(bar.date)
        case 1: return bar.close
        case 2: return bar.open
        case 3: return bar.high
        case 4: return bar.low
        default: return bar.volume
      }
    }))
  }
  return out
}

export const QUOTE_FIELDS = ['price', 'change', 'changePercent', 'volume', 'marketCap', 'name', 'currency'] as const
export type QuoteField = typeof QUOTE_FIELDS[number]

export function quoteField(text: string | number): QuoteField | null {
  if (typeof text === 'number') return Number.isInteger(text) ? QUOTE_FIELDS[text] ?? null : null
  const wanted = text.trim().toLowerCase().replace(/[\s_]/g, '')
  if (wanted === '') return 'price'
  return QUOTE_FIELDS.find((field) => field.toLowerCase() === wanted) ?? null
}

export function quoteValue(quote: Quote, field: QuoteField): Cell {
  const value = quote[field]
  return value === undefined ? null : value
}

/** Whether a value read back from a file or the server is usable data for its request. */
export function isEntryData(request: MarketRequest, data: unknown): data is History | Quote | FxRate | Fundamental {
  if (!data || typeof data !== 'object') return false
  const record = data as Record<string, unknown>
  if (request.kind === 'fundamental') {
    return typeof record.symbol === 'string' && typeof record.value === 'number' && Number.isFinite(record.value)
      && (record.fiscalYear === null || typeof record.fiscalYear === 'number') && (record.currency === null || typeof record.currency === 'string')
  }
  if (request.kind === 'fx') {
    return typeof record.from === 'string' && typeof record.to === 'string' && typeof record.date === 'string'
      && typeof record.rate === 'number' && Number.isFinite(record.rate) && record.rate > 0
  }
  if (typeof record.symbol !== 'string' || typeof record.name !== 'string') return false
  if (request.kind === 'quote') return typeof record.price === 'number'
  return Array.isArray(record.rows) && record.rows.every((row) => {
    const bar = row as Record<string, unknown>
    return typeof bar?.date === 'string' && ['open', 'high', 'low', 'close', 'volume'].every((key) => typeof bar[key] === 'number')
  })
}
