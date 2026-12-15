// @ts-check
/**
 * Polygon.io (https://polygon.io; the company now also trades as Massive), `MARKET_PROVIDER=polygon`
 * with the key in `MARKET_API_KEY`. The key goes in an `Authorization: Bearer` header, never in
 * the URL; it is scrubbed from every message all the same (./http.mjs).
 *
 *   history        GET /v2/aggs/ticker/{T}/range/1/day/{from}/{to}?adjusted=true&sort=asc&limit=50000 (weeks/months aggregated here)
 *   quote          the same aggregates over the last two weeks (last close, change on the close before) + ticker details
 *   fx             GET /v2/aggs/ticker/C:{FROM}{TO}/prev (latest) · /v2/aggs/ticker/C:{FROM}{TO}/range/1/day/{from}/{to}
 *   profile        GET /v3/reference/tickers/{T} + a year of daily aggregates (52-week range)
 *   search         GET /v3/reference/tickers?search=…&active=true&market=stocks&limit=10
 *   fundamentals   GET /vX/reference/financials?ticker=…&timeframe=annual|quarterly|ttm&order=desc&sort=period_of_report_date&limit=…
 *                  market_cap from the ticker details (current only); no EBITDA, free cash flow, P/E or EV.
 *
 * Endpoints and fields are listed in docs/market-data.md with the unverified ones marked.
 */
import { aggregate, MarketError, NOT_CONFIGURED_MESSAGE } from '../provider.mjs'
import { MAX_ROWS, newestFirst, pickFundamental, unsupported } from '../fundamentals.mjs'
import { addDays, createHttp, currencyCode, dayOf, exchangeCode, isoDay, isRecord, num, plainTicker, str } from '../http.mjs'

export const HOSTS = ['api.polygon.io']
const LABEL = 'Polygon'
const META_TTL = 24 * 3600_000
const STATEMENT_TTL = 6 * 3600_000
const MAX_BARS = 366 * 21

/**
 * @typedef {import('../provider.mjs').FundamentalField} Field
 * @typedef {import('../fundamentals.mjs').StatementRow} StatementRow
 */

/** Daily bars are stamped at the start of the New York trading day; read the date there. */
const NEW_YORK = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/New_York', year: 'numeric', month: '2-digit', day: '2-digit' })
const nyDate = (/** @type {number} */ ms) => NEW_YORK.format(new Date(ms))

/** Statement values Polygon has: section and the names tried, in order. */
const FIELD_SOURCES = /** @type {Partial<Record<Field, Array<[string, string]>>>} */ ({
  revenue: [['income_statement', 'revenues']],
  gross_profit: [['income_statement', 'gross_profit']],
  operating_income: [['income_statement', 'operating_income_loss']],
  net_income: [['income_statement', 'net_income_loss_attributable_to_parent'], ['income_statement', 'net_income_loss']],
  eps: [['income_statement', 'diluted_earnings_per_share'], ['income_statement', 'basic_earnings_per_share']],
  shares_out: [['income_statement', 'diluted_average_shares'], ['income_statement', 'basic_average_shares']],
  total_assets: [['balance_sheet', 'assets']],
  total_debt: [['balance_sheet', 'long_term_debt']],
  cash: [['balance_sheet', 'cash']],
})

/**
 * The `{ value, unit }` objects Polygon wraps each statement line in; the unit's leading currency
 * code ("USD", "USD / shares") is the currency.
 * @param {unknown} financials @param {Array<[string, string]>} names @returns {{ value: number, currency: string | null } | null}
 */
function lineValue(financials, names) {
  if (!isRecord(financials)) return null
  for (const [section, name] of names) {
    const part = financials[section]
    const line = isRecord(part) ? part[name] : null
    const value = isRecord(line) ? num(line.value) : null
    if (value !== null && isRecord(line)) return { value, currency: currencyCode(typeof line.unit === 'string' ? line.unit.split('/')[0] : null) }
  }
  return null
}

/** Polygon reports problems as `{ status: "ERROR" | "NOT_AUTHORIZED", error | message }`. @param {number} status @param {unknown} json */
function statusError(status, json) {
  const flag = isRecord(json) ? json.status : null
  if (status === 403 || flag === 'NOT_AUTHORIZED') return new MarketError('not-configured', `${LABEL}: your plan does not include this data, or the key was refused (HTTP ${status}).`)
  return null
}

/** @param {import('../provider.mjs').ProviderOptions} options */
export function createProvider(options) {
  const apiKey = options.apiKey?.trim() || ''
  const now = options.now ?? Date.now
  const http = createHttp({ label: LABEL, hosts: HOSTS, secrets: [apiKey], fetch: options.fetch, timeoutMs: options.timeoutMs, maxBytes: options.maxBytes, now, status: statusError })

  /** @param {string} path @param {Record<string, string | number | boolean | undefined>} [query] @param {number} [cacheMs] @returns {Promise<Record<string, unknown>>} */
  const get = async (path, query = {}, cacheMs) => {
    if (!apiKey) throw new MarketError('not-configured', `${NOT_CONFIGURED_MESSAGE} (MARKET_API_KEY is not set for ${LABEL})`)
    const json = await http.getJson(path, { query, headers: { authorization: `Bearer ${apiKey}` }, cacheMs })
    if (!isRecord(json)) throw http.fail('upstream', `${LABEL} sent an answer it could not read.`)
    if (json.status === 'ERROR' || json.status === 'NOT_AUTHORIZED') {
      if (/exceeded|maximum requests|rate/i.test(String(json.error ?? json.message ?? ''))) throw http.fail('rate-limited', `${LABEL}'s rate limit was reached; try again later.`)
      throw json.status === 'NOT_AUTHORIZED'
        ? http.fail('not-configured', `${LABEL}: your plan does not include this data.`)
        : http.fail('upstream', `${LABEL} reported an error.`)
    }
    return json
  }

  /** Daily bars of a ticker (stocks: `MSFT`; currencies: `C:EURUSD`), oldest first. @param {string} ticker @param {string} start @param {string} end */
  const daily = async (ticker, start, end) => {
    const json = await get(`/v2/aggs/ticker/${encodeURIComponent(ticker)}/range/1/day/${start}/${end}`, { adjusted: true, sort: 'asc', limit: 50000 })
    return readBars(json.results, start, end)
  }

  /** @param {unknown} results @param {string} [start] @param {string} [end] */
  const readBars = (results, start = '0000-00-00', end = '9999-99-99') => {
    /** @type {import('../provider.mjs').Bar[]} */
    const out = []
    if (!Array.isArray(results)) return out
    for (const raw of results.slice(0, MAX_BARS)) {
      if (!isRecord(raw)) continue
      const t = num(raw.t)
      const [open, high, low, close] = [num(raw.o), num(raw.h), num(raw.l), num(raw.c)]
      if (t === null || open === null || high === null || low === null || close === null) continue
      const date = nyDate(t)
      if (!isoDay(date) || date < start || date > end) continue
      out.push({ date, open, high, low, close, volume: num(raw.v) ?? 0 })
    }
    return out.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0))
  }

  /** Ticker details (cached a day). @param {string} ticker */
  const details = async (ticker) => {
    const json = await get(`/v3/reference/tickers/${encodeURIComponent(ticker)}`, {}, META_TTL)
    const results = isRecord(json.results) ? json.results : null
    if (!results) throw new MarketError('not-found', `${LABEL} does not know ${ticker}.`)
    return {
      name: str(results.name) ?? ticker,
      currency: currencyCode(results.currency_name) ?? '',
      exchange: exchangeCode(results.primary_exchange),
      marketCap: num(results.market_cap),
    }
  }

  /** Recent bars for a quote or profile: at least two trading days. @param {string} ticker @param {number} days */
  const recent = async (ticker, days) => {
    const today = dayOf(now())
    const bars = await daily(ticker, addDays(today, -days), today)
    if (!bars.length) throw new MarketError('not-found', `${LABEL} has no recent prices for ${ticker}.`)
    return bars
  }

  /** @type {Required<Omit<import('../provider.mjs').MarketProvider, 'fxName' | 'fxConfigured' | 'testFx'>>} */
  const provider = {
    name: 'polygon',
    configured: !!apiKey,
    async test() {
      await get('/v2/aggs/ticker/AAPL/prev')
    },
    async history(symbol, start, end, interval) {
      const ticker = plainTicker(symbol)
      const bars = await daily(ticker, start, end)
      if (!bars.length) throw new MarketError('no-data', `No data for ${symbol} between ${start} and ${end}.`)
      const info = await details(ticker).catch(() => ({ name: ticker, currency: '' }))
      return { symbol: ticker, name: info.name, currency: info.currency, rows: aggregate(bars, interval) }
    },
    async quote(symbol) {
      const ticker = plainTicker(symbol)
      const [bars, info] = await Promise.all([recent(ticker, 14), details(ticker)])
      const last = bars[bars.length - 1]
      const previous = bars[bars.length - 2] ?? last
      const change = last.close - previous.close
      return {
        symbol: ticker,
        name: info.name,
        currency: info.currency,
        price: last.close,
        change,
        changePercent: previous.close ? change / previous.close : 0,
        volume: last.volume,
        marketCap: info.marketCap,
        asOf: last.date,
      }
    },
    async fx(from, to, date) {
      const pair = `C:${from}${to}`
      if (date === null) {
        const json = await get(`/v2/aggs/ticker/${encodeURIComponent(pair)}/prev`)
        const bars = readBars(json.results)
        const last = bars[bars.length - 1]
        if (!last || !(last.close > 0)) throw new MarketError('no-data', `${LABEL} has no ${from}/${to} rate.`)
        return { from, to, rate: last.close, date: last.date }
      }
      const bars = await daily(pair, addDays(date, -10), date)
      const last = bars[bars.length - 1]
      if (!last || !(last.close > 0)) throw new MarketError('no-data', `No ${from}/${to} rate on ${date}.`)
      return { from, to, rate: last.close, date: last.date }
    },
    async profile(symbol) {
      const ticker = plainTicker(symbol)
      const [bars, info] = await Promise.all([recent(ticker, 372), details(ticker)])
      const last = bars[bars.length - 1]
      const previous = bars[bars.length - 2] ?? last
      const year = bars.filter((bar) => bar.date > addDays(last.date, -365))
      const change = last.close - previous.close
      return {
        symbol: ticker,
        name: info.name,
        exchange: symbol.includes(':') ? symbol.split(':')[0] : info.exchange,
        currency: info.currency,
        price: last.close,
        change,
        changePercent: previous.close ? change / previous.close : null,
        marketCap: info.marketCap,
        volume: last.volume,
        high52: Math.max(...year.map((bar) => bar.high)),
        low52: Math.min(...year.map((bar) => bar.low)),
        pe: null,
        open: last.open,
        high: last.high,
        low: last.low,
        previousClose: previous.close,
        lastTradeTime: last.date,
      }
    },
    async search(query) {
      const json = await get('/v3/reference/tickers', { search: query, active: true, market: 'stocks', limit: 10 })
      const results = Array.isArray(json.results) ? /** @type {unknown[]} */ (json.results) : []
      /** @type {import('../provider.mjs').SearchHit[]} */
      const hits = []
      for (const raw of results) {
        if (!isRecord(raw)) continue
        const symbol = str(raw.ticker, 20)
        const name = str(raw.name)
        if (!symbol || !name || !/^[A-Z0-9.\-=^]+$/.test(symbol)) continue
        hits.push({ symbol, name, exchange: exchangeCode(raw.primary_exchange) })
        if (hits.length >= 10) break
      }
      return hits
    },
    async fundamentals(symbol, field, period, fiscalYear) {
      const ticker = plainTicker(symbol)
      if (field === 'market_cap') {
        if (fiscalYear !== null) throw new MarketError('no-data', `${LABEL} has only the current market_cap for ${ticker}, not fiscal ${fiscalYear}.`)
        const info = await details(ticker)
        if (info.marketCap === null) throw new MarketError('no-data', `${LABEL} has no market_cap for ${ticker}.`)
        return { symbol: ticker, field, period, fiscalYear: null, periodEnd: null, value: info.marketCap, currency: info.currency || null }
      }
      const names = FIELD_SOURCES[field]
      if (!names) throw unsupported(LABEL, field)
      const timeframe = period === 'quarter' ? 'quarterly' : period
      const thisYear = Number(dayOf(now()).slice(0, 4))
      const years = fiscalYear === null ? 1 : Math.min(40, Math.max(1, thisYear - fiscalYear + 2))
      const json = await get('/vX/reference/financials', {
        ticker, timeframe, order: 'desc', sort: 'period_of_report_date', limit: Math.min(100, period === 'quarter' ? years * 4 + 1 : years + 1),
      }, STATEMENT_TTL)
      const results = Array.isArray(json.results) ? /** @type {unknown[]} */ (json.results) : []
      /** @type {StatementRow[]} */
      const rows = []
      for (const raw of results.slice(0, MAX_ROWS)) {
        if (!isRecord(raw)) continue
        const periodEnd = isoDay(raw.end_date)
        if (!periodEnd) continue
        const year = num(raw.fiscal_year)
        const line = lineValue(raw.financials, names)
        rows.push({
          fiscalYear: year !== null && Number.isInteger(year) ? year : null,
          period: str(raw.fiscal_period, 4) ?? '',
          periodEnd,
          currency: line?.currency ?? null,
          values: line === null ? {} : { [field]: line.value },
        })
      }
      return pickFundamental({ label: LABEL, symbol: ticker, field, period, fiscalYear: period === 'ttm' ? null : fiscalYear, rows: newestFirst(rows) })
    },
  }
  return provider
}
