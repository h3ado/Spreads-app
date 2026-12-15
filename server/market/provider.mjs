// @ts-check
/**
 * The contract between the market-data proxy (server/market-proxy.mjs) and a
 * provider, plus helpers any provider can use.
 *
 * A provider is one file, `server/market/providers/<name>.mjs`, selected by
 * MARKET_PROVIDER in `.env.local` (its key, if it needs one, in MARKET_API_KEY).
 * It exports `createProvider(options)` returning an object with:
 *
 *   history(symbol, start, end, interval) -> Promise<History>
 *   quote(symbol)                         -> Promise<Quote>
 *   fx(from, to, date)                    -> Promise<FxRate>   (FXRATE, FXCONVERT)
 *   profile(symbol)                       -> Promise<Profile>  (Stocks linked data type; optional)
 *   search(query)                         -> Promise<SearchHit[]> (Data > Stocks: text to tickers; optional)
 *   fundamentals(symbol, field, period, fiscalYear) -> Promise<Fundamental> (=FUNDAMENTAL; optional)
 *   test()                                -> Promise<void>     (Market Data… › Test connection: one cheap call; optional,
 *                                                                 the proxy asks for a quote otherwise)
 *
 * A provider that needs a key and has none sets `configured: false` (every call then fails with
 * `not-configured`). Providers that call a web service do it through ./http.mjs: a fixed host
 * allow-list, the SSRF-guarded fetch of the data connections, time and size caps, status codes
 * mapped to the codes below, and the key scrubbed from every message.
 *
 * Arguments arrive validated: `symbol` is upper case (`MSFT` or `XNAS:MSFT`),
 * `start`/`end` are `YYYY-MM-DD` with start <= end (for weekly and monthly data
 * STOCKHISTORY has already moved `start` to the first day of its week or month),
 * `interval` is 0 (daily), 1 (weekly) or 2 (monthly). A provider that only has daily bars can pass them
 * through `aggregate()` below to get Excel's weekly and monthly rows.
 *
 * For `fx`, `from` and `to` are three-letter ISO 4217 codes in upper case (never the
 * same: the browser answers 1 for those itself) and `date` is `YYYY-MM-DD` or null for
 * the latest rate. The answer is how many units of `to` one unit of `from` buys, and
 * the date the rate is for: on a day without a rate (a weekend, a holiday) the last
 * rate before it, with that day's date.
 *
 * For `profile`, the answer describes one listed instrument as the Stocks data type shows
 * it (src/linked): name, exchange (ISO market identifier such as XNAS), the last price and
 * its change, currency, market cap, volume, 52-week range, P/E, the day's open, high and
 * low, the previous close and the time of the last trade (ISO 8601). Numbers a service
 * does not have are null. For `search`, `query` is what a user typed in a cell (a company
 * name or a ticker, 1-60 characters); the answer lists up to 10 instruments, best first.
 *
 * For `fundamentals`, `field` is one of FUNDAMENTAL_FIELDS, `period` one of FUNDAMENTAL_PERIODS and
 * `fiscalYear` a year (the year the fiscal year ends in) or null for the latest. A field the
 * service does not have is a `no-data` error (the cell shows #N/A).
 *
 * Failures are thrown as MarketError with one of the codes below; anything else
 * thrown is reported to the browser as `upstream` with a generic message, so a
 * provider never leaks its key or raw error text into a cell.
 */

/**
 * @typedef {{ date: string, open: number, high: number, low: number, close: number, volume: number }} Bar
 * @typedef {{ symbol: string, name: string, currency: string, rows: Bar[] }} History
 * @typedef {{ symbol: string, name: string, currency: string, price: number, change: number,
 *   changePercent: number, volume: number, marketCap: number | null, asOf: string }} Quote
 * @typedef {{ from: string, to: string, rate: number, date: string }} FxRate
 * @typedef {{ symbol: string, name: string, exchange: string, currency: string, price: number,
 *   change: number | null, changePercent: number | null, marketCap: number | null, volume: number | null,
 *   high52: number | null, low52: number | null, pe: number | null, open: number | null, high: number | null,
 *   low: number | null, previousClose: number | null, lastTradeTime: string | null }} Profile
 * @typedef {{ symbol: string, name: string, exchange: string }} SearchHit
 * @typedef {typeof FUNDAMENTAL_FIELDS[number]} FundamentalField
 * @typedef {typeof FUNDAMENTAL_PERIODS[number]} FundamentalPeriod
 * @typedef {{ symbol: string, field: FundamentalField, period: FundamentalPeriod, fiscalYear: number | null,
 *   periodEnd: string | null, value: number, currency: string | null }} Fundamental
 * @typedef {{
 *   name: string,
 *   configured?: boolean,
 *   history(symbol: string, start: string, end: string, interval: 0 | 1 | 2): Promise<History>,
 *   quote(symbol: string): Promise<Quote>,
 *   fx?(from: string, to: string, date: string | null): Promise<FxRate>,
 *   profile?(symbol: string): Promise<Profile>,
 *   search?(query: string): Promise<SearchHit[]>,
 *   fundamentals?(symbol: string, field: FundamentalField, period: FundamentalPeriod, fiscalYear: number | null): Promise<Fundamental>,
 *   test?(): Promise<void>,
 *   fxName?: string,
 *   fxConfigured?: boolean,
 *   testFx?(): Promise<void>,
 * }} MarketProvider
 * @typedef {(url: string, init: { method: 'GET', headers: Record<string, string>, signal: AbortSignal }) => Promise<{ status: number, headers?: { get(name: string): string | null }, text(): Promise<string> }>} ProviderFetch
 * @typedef {{ apiKey?: string, env: Record<string, string | undefined>, fetch?: ProviderFetch, timeoutMs?: number, maxBytes?: number, now?: () => number }} ProviderOptions
 */

/** What =FUNDAMENTAL can ask for. */
export const FUNDAMENTAL_FIELDS = /** @type {const} */ ([
  'revenue', 'gross_profit', 'ebitda', 'operating_income', 'net_income', 'eps', 'shares_out', 'total_assets', 'total_debt', 'cash',
  'free_cash_flow', 'market_cap', 'pe', 'ev', 'ev_ebitda',
])
export const FUNDAMENTAL_PERIODS = /** @type {const} */ (['annual', 'quarter', 'ttm'])

/** HTTP status for each error code the proxy reports. */
export const ERROR_STATUS = {
  'invalid-request': 400,
  'not-found': 404,
  'no-data': 404,
  'rate-limited': 429,
  'not-configured': 503,
  upstream: 502,
}

/** @typedef {keyof typeof ERROR_STATUS} MarketErrorCode */

export class MarketError extends Error {
  /** @param {MarketErrorCode} code @param {string} message */
  constructor(code, message) {
    super(message)
    this.code = code
  }
}

export const NOT_CONFIGURED_MESSAGE = 'Market data provider not configured — see docs/market-data.md'

const DAY_MS = 86_400_000

/** @param {string} iso @returns {number} days since 1970-01-01 */
export const dayNumber = (iso) => Math.round(Date.parse(`${iso}T00:00:00Z`) / DAY_MS)
/** @param {number} day @returns {string} */
export const isoDate = (day) => new Date(day * DAY_MS).toISOString().slice(0, 10)

/**
 * The first day of the period (week from Monday, or calendar month) that contains `iso`.
 * @param {string} iso @param {0 | 1 | 2} interval
 */
export function periodStart(iso, interval) {
  if (interval === 2) return `${iso.slice(0, 7)}-01`
  if (interval === 1) {
    const day = dayNumber(iso)
    // 1970-01-01 was a Thursday; Monday is weekday 0 here.
    const weekday = (day + 3) % 7
    return isoDate(day - weekday)
  }
  return iso
}

/**
 * Daily bars (oldest first) to Excel's weekly or monthly rows: the date is the first
 * trading day of the week, or the first day of the month; open is the first open, close
 * the last close, high and low the extremes, volume the sum.
 * @param {Bar[]} daily @param {0 | 1 | 2} interval @returns {Bar[]}
 */
export function aggregate(daily, interval) {
  if (interval === 0) return daily
  /** @type {Bar[]} */
  const out = []
  let key = ''
  for (const bar of daily) {
    const period = periodStart(bar.date, interval)
    const last = out[out.length - 1]
    if (period !== key || !last) {
      key = period
      out.push({ ...bar, date: interval === 2 ? period : bar.date })
    } else {
      last.close = bar.close
      last.high = Math.max(last.high, bar.high)
      last.low = Math.min(last.low, bar.low)
      last.volume += bar.volume
    }
  }
  return out
}

/**
 * Removes secrets (the API key, raw and URL-encoded) and anything that looks like a key in a
 * query string from text that may reach a log line or the browser.
 * @param {unknown} text @param {Array<string | undefined | null>} secrets
 */
export function scrubSecrets(text, secrets) {
  let out = String(text ?? '')
  for (const secret of secrets) {
    if (typeof secret !== 'string' || secret.length < 4) continue
    for (const form of new Set([secret, encodeURIComponent(secret)])) out = out.split(form).join('[redacted]')
  }
  return out.replace(/(\b(?:api_?key|access_?key|token|key)=)[^&\s"']+/gi, '$1[redacted]')
}
