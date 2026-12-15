// @ts-check
/**
 * Alpha Vantage (https://www.alphavantage.co), `MARKET_PROVIDER=alphavantage` with the key in
 * `MARKET_API_KEY`. One endpoint, `GET /query?function=…&apikey=…` (the key must be in the query
 * string; it is scrubbed from every message by ./http.mjs). Alpha Vantage answers most problems
 * with HTTP 200 and a JSON note: "Note"/"Information" for call limits (→ rate-limited, or
 * not-configured for premium-only data) and "Error Message" for bad symbols or keys.
 *
 *   quote          GLOBAL_QUOTE
 *   history        TIME_SERIES_DAILY (outputsize compact ≤ ~100 trading days, else full), TIME_SERIES_WEEKLY, TIME_SERIES_MONTHLY
 *   fx             CURRENCY_EXCHANGE_RATE (latest) · FX_DAILY (a day)
 *   profile        OVERVIEW (+ GLOBAL_QUOTE)
 *   search         SYMBOL_SEARCH
 *   fundamentals   INCOME_STATEMENT, BALANCE_SHEET, CASH_FLOW, EARNINGS (EPS); OVERVIEW for current market values
 *
 * Endpoints and fields are listed in docs/market-data.md with the unverified ones marked.
 */
import { MarketError, NOT_CONFIGURED_MESSAGE, periodStart } from '../provider.mjs'
import { MAX_ROWS, newestFirst, pickFundamental, ttmRows, unsupported, VALUATION_FIELDS } from '../fundamentals.mjs'
import { addDays, createHttp, currencyCode, dayOf, exchangeCode, isoDay, isRecord, num, percent, plainTicker, str } from '../http.mjs'

export const HOSTS = ['www.alphavantage.co']
const LABEL = 'Alpha Vantage'
const META_TTL = 24 * 3600_000
const STATEMENT_TTL = 6 * 3600_000
const MAX_BARS = 366 * 21
/** "compact" returns the latest 100 data points; older ranges need "full". */
const COMPACT_DAYS = 140

/**
 * @typedef {import('../provider.mjs').FundamentalField} Field
 * @typedef {import('../fundamentals.mjs').StatementRow} StatementRow
 */

/** Statement fields, by Alpha Vantage function and report key. */
const FIELD_SOURCES = /** @type {Partial<Record<Field, { fn: 'INCOME_STATEMENT' | 'BALANCE_SHEET' | 'CASH_FLOW' | 'EARNINGS', read: (report: Record<string, unknown>) => number | null }>>} */ ({
  revenue: { fn: 'INCOME_STATEMENT', read: (r) => num(r.totalRevenue) },
  gross_profit: { fn: 'INCOME_STATEMENT', read: (r) => num(r.grossProfit) },
  ebitda: { fn: 'INCOME_STATEMENT', read: (r) => num(r.ebitda) },
  operating_income: { fn: 'INCOME_STATEMENT', read: (r) => num(r.operatingIncome) },
  net_income: { fn: 'INCOME_STATEMENT', read: (r) => num(r.netIncome) },
  eps: { fn: 'EARNINGS', read: (r) => num(r.reportedEPS) },
  shares_out: { fn: 'BALANCE_SHEET', read: (r) => num(r.commonStockSharesOutstanding) },
  total_assets: { fn: 'BALANCE_SHEET', read: (r) => num(r.totalAssets) },
  total_debt: {
    fn: 'BALANCE_SHEET',
    read: (r) => {
      const total = num(r.shortLongTermDebtTotal)
      if (total !== null) return total
      const short = num(r.shortTermDebt)
      const long = num(r.longTermDebt)
      return short !== null && long !== null ? short + long : null
    },
  },
  cash: { fn: 'BALANCE_SHEET', read: (r) => num(r.cashAndCashEquivalentsAtCarryingValue) },
  free_cash_flow: {
    fn: 'CASH_FLOW',
    read: (r) => {
      const operating = num(r.operatingCashflow)
      const capex = num(r.capitalExpenditures)
      // Alpha Vantage reports capital expenditures as a positive outflow.
      return operating !== null && capex !== null ? operating - Math.abs(capex) : null
    },
  },
})

/** @param {import('../provider.mjs').ProviderOptions} options */
export function createProvider(options) {
  const apiKey = options.apiKey?.trim() || ''
  const now = options.now ?? Date.now
  const http = createHttp({ label: LABEL, hosts: HOSTS, secrets: [apiKey], fetch: options.fetch, timeoutMs: options.timeoutMs, maxBytes: options.maxBytes, now })

  /**
   * One call. The notes Alpha Vantage sends with HTTP 200 become errors here.
   * @param {Record<string, string | number | undefined>} query @param {number} [cacheMs]
   * @returns {Promise<Record<string, unknown>>}
   */
  const call = async (query, cacheMs) => {
    if (!apiKey) throw new MarketError('not-configured', `${NOT_CONFIGURED_MESSAGE} (MARKET_API_KEY is not set for ${LABEL})`)
    const json = await http.getJson('/query', { query: { ...query, apikey: apiKey }, cacheMs })
    if (!isRecord(json)) throw http.fail('upstream', `${LABEL} sent an answer it could not read.`)
    const note = typeof json.Note === 'string' ? json.Note : typeof json.Information === 'string' ? json.Information : null
    if (note !== null) {
      if (/premium/i.test(note)) {
        http.log('premium-only endpoint')
        throw http.fail('not-configured', `${LABEL}: this data needs a premium plan.`)
      }
      if (/api ?key/i.test(note) && /invalid|missing/i.test(note)) throw http.fail('not-configured', `${LABEL} rejected the API key. Check MARKET_API_KEY in .env.local.`)
      http.log('call limit note')
      throw http.fail('rate-limited', `${LABEL}'s call limit was reached (per minute or per day); try again later.`)
    }
    if (typeof json['Error Message'] === 'string') {
      if (/api ?key/i.test(json['Error Message'])) throw http.fail('not-configured', `${LABEL} rejected the API key. Check MARKET_API_KEY in .env.local.`)
      throw http.fail('not-found', `${LABEL} does not know ${query.symbol ?? query.keywords ?? query.from_currency ?? query.from_symbol ?? 'that'}.`)
    }
    return json
  }

  /** @param {string} ticker */
  const globalQuote = async (ticker) => {
    const json = await call({ function: 'GLOBAL_QUOTE', symbol: ticker })
    const row = isRecord(json['Global Quote']) ? /** @type {Record<string, unknown>} */ (json['Global Quote']) : null
    const price = row ? num(row['05. price']) : null
    if (!row || price === null) throw new MarketError('not-found', `${LABEL} has no quote for ${ticker}.`)
    return { row, price }
  }

  /** OVERVIEW (cached a day): null when Alpha Vantage has none for the symbol (ETFs, non-US). @param {string} ticker */
  const overview = async (ticker) => {
    const json = await call({ function: 'OVERVIEW', symbol: ticker }, META_TTL)
    return typeof json.Symbol === 'string' ? json : null
  }

  /**
   * A time series object `{ "YYYY-MM-DD": { "1. open": … } }` as bars, oldest first, within the range.
   * @param {unknown} series @param {string} start @param {string} end @param {(date: string) => string} [redate]
   */
  const bars = (series, start, end, redate = (d) => d) => {
    /** @type {import('../provider.mjs').Bar[]} */
    const out = []
    if (!isRecord(series)) return out
    for (const [key, raw] of Object.entries(series).slice(0, MAX_BARS)) {
      const day = isoDay(key)
      if (!day || !isRecord(raw)) continue
      const date = redate(day)
      const [open, high, low, close] = [num(raw['1. open']), num(raw['2. high']), num(raw['3. low']), num(raw['4. close'])]
      if (open === null || high === null || low === null || close === null || date < start || date > end) continue
      out.push({ date, open, high, low, close, volume: num(raw['5. volume']) ?? 0 })
    }
    return out.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0))
  }

  /** Statement rows of one function and period, newest first. @param {string} ticker @param {'INCOME_STATEMENT' | 'BALANCE_SHEET' | 'CASH_FLOW' | 'EARNINGS'} fn @param {'annual' | 'quarter'} period */
  const statementRows = async (ticker, fn, period) => {
    const json = await call({ function: fn, symbol: ticker }, STATEMENT_TTL)
    const key = fn === 'EARNINGS' ? (period === 'annual' ? 'annualEarnings' : 'quarterlyEarnings') : (period === 'annual' ? 'annualReports' : 'quarterlyReports')
    const reports = Array.isArray(json[key]) ? /** @type {unknown[]} */ (json[key]) : []
    /** @type {StatementRow[]} */
    const out = []
    for (const raw of reports.slice(0, MAX_ROWS)) {
      if (!isRecord(raw)) continue
      const periodEnd = isoDay(raw.fiscalDateEnding)
      if (!periodEnd) continue
      /** @type {Partial<Record<Field, number>>} */
      const values = {}
      for (const [field, source] of Object.entries(FIELD_SOURCES)) {
        if (source?.fn !== fn) continue
        const value = source.read(raw)
        if (value !== null) values[/** @type {Field} */ (field)] = value
      }
      out.push({ fiscalYear: null, period: period === 'annual' ? 'FY' : 'Q', periodEnd, currency: currencyCode(raw.reportedCurrency), values })
    }
    return newestFirst(out)
  }

  /** @type {Required<Omit<import('../provider.mjs').MarketProvider, 'fxName' | 'fxConfigured' | 'testFx'>>} */
  const provider = {
    name: 'alphavantage',
    configured: !!apiKey,
    async test() {
      await globalQuote('IBM')
    },
    async quote(symbol) {
      const ticker = plainTicker(symbol)
      const { row, price } = await globalQuote(ticker)
      return {
        symbol: ticker,
        // GLOBAL_QUOTE has no company name or currency; OVERVIEW would cost a second call.
        name: ticker,
        currency: '',
        price,
        change: num(row['09. change']) ?? 0,
        changePercent: percent(row['10. change percent']) ?? 0,
        volume: num(row['06. volume']) ?? 0,
        marketCap: null,
        asOf: isoDay(row['07. latest trading day']) ?? dayOf(now()),
      }
    },
    async history(symbol, start, end, interval) {
      const ticker = plainTicker(symbol)
      let rows
      if (interval === 0) {
        const compact = start >= addDays(dayOf(now()), -COMPACT_DAYS)
        const json = await call({ function: 'TIME_SERIES_DAILY', symbol: ticker, outputsize: compact ? 'compact' : 'full' })
        rows = bars(json['Time Series (Daily)'], start, end)
      } else {
        // Weekly and monthly series are dated by the period's last trading day; Excel dates rows by the
        // period's start (the Monday, or the 1st of the month).
        const json = await call({ function: interval === 1 ? 'TIME_SERIES_WEEKLY' : 'TIME_SERIES_MONTHLY', symbol: ticker })
        rows = bars(json[interval === 1 ? 'Weekly Time Series' : 'Monthly Time Series'], start, end, (d) => periodStart(d, interval))
      }
      if (!rows.length) throw new MarketError('no-data', `No data for ${symbol} between ${start} and ${end}.`)
      return { symbol: ticker, name: ticker, currency: '', rows }
    },
    async fx(from, to, date) {
      if (date === null) {
        const json = await call({ function: 'CURRENCY_EXCHANGE_RATE', from_currency: from, to_currency: to })
        const row = isRecord(json['Realtime Currency Exchange Rate']) ? /** @type {Record<string, unknown>} */ (json['Realtime Currency Exchange Rate']) : null
        const rate = row ? num(row['5. Exchange Rate']) : null
        if (!row || rate === null || !(rate > 0)) throw new MarketError('no-data', `No ${from}/${to} rate.`)
        return { from, to, rate, date: isoDay(row['6. Last Refreshed']) ?? dayOf(now()) }
      }
      const compact = date >= addDays(dayOf(now()), -COMPACT_DAYS)
      const json = await call({ function: 'FX_DAILY', from_symbol: from, to_symbol: to, outputsize: compact ? 'compact' : 'full' })
      const series = bars(json['Time Series FX (Daily)'], addDays(date, -10), date)
      const last = series[series.length - 1]
      if (!last || !(last.close > 0)) throw new MarketError('no-data', `No ${from}/${to} rate on ${date}.`)
      return { from, to, rate: last.close, date: last.date }
    },
    async profile(symbol) {
      const ticker = plainTicker(symbol)
      const [{ row, price }, info] = await Promise.all([globalQuote(ticker), overview(ticker).catch((error) => {
        if (error instanceof MarketError && error.code !== 'not-found') throw error
        return null
      })])
      const day = isoDay(row['07. latest trading day'])
      return {
        symbol: ticker,
        name: str(info?.Name) ?? ticker,
        exchange: symbol.includes(':') ? symbol.split(':')[0] : exchangeCode(info?.Exchange),
        currency: currencyCode(info?.Currency) ?? '',
        price,
        change: num(row['09. change']),
        changePercent: percent(row['10. change percent']),
        marketCap: num(info?.MarketCapitalization),
        volume: num(row['06. volume']),
        high52: num(info?.['52WeekHigh']),
        low52: num(info?.['52WeekLow']),
        pe: num(info?.PERatio),
        open: num(row['02. open']),
        high: num(row['03. high']),
        low: num(row['04. low']),
        previousClose: num(row['08. previous close']),
        lastTradeTime: day,
      }
    },
    async search(query) {
      const json = await call({ function: 'SYMBOL_SEARCH', keywords: query })
      const matches = Array.isArray(json.bestMatches) ? /** @type {unknown[]} */ (json.bestMatches) : []
      /** @type {import('../provider.mjs').SearchHit[]} */
      const hits = []
      for (const raw of matches) {
        if (!isRecord(raw)) continue
        const symbol = str(raw['1. symbol'], 20)
        const name = str(raw['2. name'])
        if (!symbol || !name || !/^[A-Z0-9.\-=^]+$/.test(symbol)) continue
        // SYMBOL_SEARCH gives a region, not an exchange.
        hits.push({ symbol, name, exchange: '' })
        if (hits.length >= 10) break
      }
      return hits
    },
    async fundamentals(symbol, field, period, fiscalYear) {
      const ticker = plainTicker(symbol)
      if (VALUATION_FIELDS.has(field)) {
        // OVERVIEW: current values only.
        if (fiscalYear !== null) throw new MarketError('no-data', `${LABEL} has only the current ${field} for ${ticker}, not fiscal ${fiscalYear}.`)
        const info = await overview(ticker)
        const ebitda = num(info?.EBITDA)
        const evToEbitda = num(info?.EVToEBITDA)
        const value = !info ? null
          : field === 'market_cap' ? num(info.MarketCapitalization)
          : field === 'pe' ? num(info.PERatio) ?? num(info.TrailingPE)
          : field === 'ev_ebitda' ? evToEbitda
          // No EV field: EV/EBITDA × EBITDA (both trailing twelve months).
          : evToEbitda !== null && ebitda !== null ? Math.round(evToEbitda * ebitda) : null
        if (value === null) throw new MarketError('no-data', `${LABEL} has no ${field} for ${ticker}.`)
        return { symbol: ticker, field, period, fiscalYear: null, periodEnd: isoDay(info?.LatestQuarter), value, currency: currencyCode(info?.Currency) }
      }
      const source = FIELD_SOURCES[field]
      if (!source) throw unsupported(LABEL, field)
      if (period === 'ttm') {
        const quarters = await statementRows(ticker, source.fn, 'quarter')
        return pickFundamental({ label: LABEL, symbol: ticker, field, period, fiscalYear: null, rows: ttmRows(quarters) })
      }
      return pickFundamental({ label: LABEL, symbol: ticker, field, period, fiscalYear, rows: await statementRows(ticker, source.fn, period) })
    },
  }
  return provider
}
