// @ts-check
/**
 * Financial Modeling Prep (https://financialmodelingprep.com), `MARKET_PROVIDER=fmp` with the key
 * in `MARKET_API_KEY`. Uses FMP's "stable" API (the one new accounts get); every endpoint and
 * field used is listed in docs/market-data.md, with the ones not checked against a live answer
 * marked. The key travels as the `apikey` query parameter, as FMP requires; it is scrubbed from
 * every message (./http.mjs).
 *
 *   quote          GET /stable/quote?symbol=MSFT
 *   history        GET /stable/historical-price-eod/full?symbol=MSFT&from=…&to=…   (daily; weeks/months aggregated here)
 *   fx             GET /stable/quote?symbol=EURUSD  ·  /stable/historical-price-eod/full?symbol=EURUSD&from=&to=
 *   profile        GET /stable/profile?symbol=MSFT (+ the quote)
 *   search         GET /stable/search-symbol?query=MSFT  ·  /stable/search-name?query=Microsoft
 *   fundamentals   GET /stable/income-statement | balance-sheet-statement | cash-flow-statement | key-metrics | ratios
 *                      ?symbol=&period=annual|quarter&limit=   (TTM: key-metrics-ttm, ratios-ttm, else four quarters)
 */
import { aggregate, MarketError, NOT_CONFIGURED_MESSAGE } from '../provider.mjs'
import { BALANCE_FIELDS, MAX_ROWS, newestFirst, pickFundamental, ttmRows, unsupported } from '../fundamentals.mjs'
import { addDays, createHttp, currencyCode, dayOf, exchangeCode, isoDay, isRecord, num, percent, plainTicker, str } from '../http.mjs'

export const HOSTS = ['financialmodelingprep.com']
const LABEL = 'Financial Modeling Prep'
const META_TTL = 24 * 3600_000
const STATEMENT_TTL = 6 * 3600_000
const MAX_BARS = 366 * 21

/**
 * @typedef {import('../provider.mjs').FundamentalField} Field
 * @typedef {import('../fundamentals.mjs').StatementRow} StatementRow
 */

/** Which FMP statement holds each field, and the names FMP has used for it (stable first, then the older v3 names). */
const FIELD_SOURCES = /** @type {Record<Field, { statement: 'income-statement' | 'balance-sheet-statement' | 'cash-flow-statement' | 'key-metrics' | 'ratios', names: string[] }>} */ ({
  revenue: { statement: 'income-statement', names: ['revenue'] },
  gross_profit: { statement: 'income-statement', names: ['grossProfit'] },
  ebitda: { statement: 'income-statement', names: ['ebitda'] },
  operating_income: { statement: 'income-statement', names: ['operatingIncome'] },
  net_income: { statement: 'income-statement', names: ['netIncome'] },
  eps: { statement: 'income-statement', names: ['epsDiluted', 'epsdiluted', 'eps'] },
  shares_out: { statement: 'income-statement', names: ['weightedAverageShsOutDil', 'weightedAverageShsOut'] },
  total_assets: { statement: 'balance-sheet-statement', names: ['totalAssets'] },
  total_debt: { statement: 'balance-sheet-statement', names: ['totalDebt'] },
  cash: { statement: 'balance-sheet-statement', names: ['cashAndCashEquivalents'] },
  free_cash_flow: { statement: 'cash-flow-statement', names: ['freeCashFlow'] },
  market_cap: { statement: 'key-metrics', names: ['marketCap', 'marketCapTTM'] },
  ev: { statement: 'key-metrics', names: ['enterpriseValue', 'enterpriseValueTTM'] },
  ev_ebitda: { statement: 'key-metrics', names: ['evToEBITDA', 'evToEBITDATTM', 'enterpriseValueOverEBITDA', 'enterpriseValueOverEBITDATTM'] },
  pe: { statement: 'ratios', names: ['priceToEarningsRatio', 'priceToEarningsRatioTTM', 'priceEarningsRatio', 'priceEarningsRatioTTM', 'peRatioTTM'] },
})

/** The first finite number among a record's fields. @param {Record<string, unknown>} record @param {string[]} names */
const first = (record, names) => {
  for (const name of names) {
    const n = num(record[name])
    if (n !== null) return n
  }
  return null
}

/** FMP answers lists as arrays; older endpoints wrapped them. @param {unknown} json @param {string} [key] @returns {unknown[]} */
function list(json, key) {
  if (Array.isArray(json)) return json
  if (key && isRecord(json) && Array.isArray(json[key])) return /** @type {unknown[]} */ (json[key])
  return []
}

/**
 * FMP reports problems as JSON ("Error Message") with a 200 or an error status.
 * @param {unknown} json @param {(code: import('../provider.mjs').MarketErrorCode, message: string) => MarketError} fail
 */
function checkError(json, fail) {
  if (!isRecord(json)) return
  const text = typeof json['Error Message'] === 'string' ? json['Error Message'] : typeof json.error === 'string' ? json.error : null
  if (text === null) return
  if (/limit/i.test(text)) throw fail('rate-limited', `${LABEL}'s call limit was reached; try again later.`)
  if (/api ?key|invalid key|unauthori[sz]ed/i.test(text)) throw fail('not-configured', `${LABEL} rejected the API key. Check MARKET_API_KEY in .env.local.`)
  if (/premium|subscription|plan|upgrade/i.test(text)) throw fail('not-configured', `${LABEL}: this data is not included in your plan.`)
  throw fail('upstream', `${LABEL} reported an error.`)
}

/** @param {import('../provider.mjs').ProviderOptions} options */
export function createProvider(options) {
  const apiKey = options.apiKey?.trim() || ''
  const now = options.now ?? Date.now
  const http = createHttp({
    label: LABEL,
    hosts: HOSTS,
    secrets: [apiKey],
    fetch: options.fetch,
    timeoutMs: options.timeoutMs,
    maxBytes: options.maxBytes,
    now,
    // 402 is FMP's "not in your plan".
    status: (status) => (status === 402 ? new MarketError('not-configured', `${LABEL}: this data is not included in your plan (HTTP 402).`) : null),
  })

  /** @param {string} path @param {Record<string, string | number | null | undefined>} query @param {number} [cacheMs] */
  const get = async (path, query, cacheMs) => {
    if (!apiKey) throw new MarketError('not-configured', `${NOT_CONFIGURED_MESSAGE} (MARKET_API_KEY is not set for ${LABEL})`)
    const json = await http.getJson(`/stable/${path}`, { query: { ...query, apikey: apiKey }, cacheMs })
    checkError(json, http.fail)
    return json
  }

  /** The quote row for a symbol (also forex pairs like EURUSD). @param {string} symbol */
  const quoteRow = async (symbol) => {
    const row = list(await get('quote', { symbol })).find(isRecord)
    if (!row || num(row.price) === null) throw new MarketError('not-found', `${LABEL} has no quote for ${symbol}.`)
    return row
  }

  /** Name, currency and exchange (cached a day); never fails — a missing profile leaves the symbol as the name. @param {string} ticker */
  const meta = async (ticker) => {
    try {
      const row = list(await get('profile', { symbol: ticker }, META_TTL)).find(isRecord)
      if (row) return { name: str(row.companyName) ?? ticker, currency: currencyCode(row.currency) ?? '', exchange: exchangeCode(row.exchange ?? row.exchangeShortName), row }
    } catch (error) {
      if (error instanceof MarketError && (error.code === 'rate-limited' || error.code === 'not-configured')) throw error
    }
    return { name: ticker, currency: '', exchange: '', row: null }
  }

  /** Daily bars, oldest first. @param {string} symbol @param {string} start @param {string} end */
  const daily = async (symbol, start, end) => {
    const rows = list(await get('historical-price-eod/full', { symbol, from: start, to: end }), 'historical')
    /** @type {import('../provider.mjs').Bar[]} */
    const bars = []
    for (const raw of rows.slice(0, MAX_BARS)) {
      if (!isRecord(raw)) continue
      const date = isoDay(raw.date)
      const [open, high, low, close] = [num(raw.open), num(raw.high), num(raw.low), num(raw.close)]
      if (!date || open === null || high === null || low === null || close === null || date < start || date > end) continue
      bars.push({ date, open, high, low, close, volume: num(raw.volume) ?? 0 })
    }
    return bars.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0))
  }

  /** Statement rows of one FMP endpoint, newest first. @param {string} ticker @param {string} statement @param {'annual' | 'quarter'} period @param {number} limit */
  const statementRows = async (ticker, statement, period, limit) => {
    const rows = list(await get(statement, { symbol: ticker, period, limit }, STATEMENT_TTL))
    /** @type {StatementRow[]} */
    const out = []
    for (const raw of rows.slice(0, MAX_ROWS)) {
      if (!isRecord(raw)) continue
      const periodEnd = isoDay(raw.date)
      if (!periodEnd) continue
      const fiscalYear = num(raw.fiscalYear ?? raw.calendarYear)
      /** @type {Partial<Record<Field, number>>} */
      const values = {}
      for (const [field, source] of Object.entries(FIELD_SOURCES)) {
        if (source.statement !== statement) continue
        const value = first(raw, source.names)
        if (value !== null) values[/** @type {Field} */ (field)] = value
      }
      out.push({ fiscalYear: fiscalYear !== null && Number.isInteger(fiscalYear) ? fiscalYear : null, period: str(raw.period, 4) ?? (period === 'annual' ? 'FY' : 'Q'), periodEnd, currency: currencyCode(raw.reportedCurrency), values })
    }
    return newestFirst(out)
  }

  /** @type {Required<Omit<import('../provider.mjs').MarketProvider, 'fxName' | 'fxConfigured' | 'testFx'>>} */
  const provider = {
    name: 'fmp',
    configured: !!apiKey,
    async test() {
      await quoteRow('AAPL')
    },
    async quote(symbol) {
      const ticker = plainTicker(symbol)
      const row = await quoteRow(ticker)
      const info = await meta(ticker)
      const timestamp = num(row.timestamp)
      return {
        symbol: ticker,
        name: str(row.name) ?? info.name,
        currency: info.currency,
        price: /** @type {number} */ (num(row.price)),
        change: num(row.change) ?? 0,
        changePercent: percent(row.changePercentage ?? row.changesPercentage) ?? 0,
        volume: num(row.volume) ?? 0,
        marketCap: num(row.marketCap),
        asOf: timestamp !== null && timestamp > 0 && timestamp < 1e10 ? dayOf(timestamp * 1000) : dayOf(now()),
      }
    },
    async history(symbol, start, end, interval) {
      const ticker = plainTicker(symbol)
      const bars = await daily(ticker, start, end)
      if (!bars.length) throw new MarketError('no-data', `No data for ${symbol} between ${start} and ${end}.`)
      const info = await meta(ticker)
      return { symbol: ticker, name: info.name, currency: info.currency, rows: aggregate(bars, interval) }
    },
    async fx(from, to, date) {
      const pair = `${from}${to}`
      if (date === null) {
        const row = await quoteRow(pair).catch((error) => {
          throw error instanceof MarketError && error.code === 'not-found' ? new MarketError('not-found', `${LABEL} has no ${from}/${to} rate.`) : error
        })
        const rate = /** @type {number} */ (num(row.price))
        const timestamp = num(row.timestamp)
        if (!(rate > 0)) throw new MarketError('no-data', `No ${from}/${to} rate.`)
        return { from, to, rate, date: timestamp !== null && timestamp > 0 && timestamp < 1e10 ? dayOf(timestamp * 1000) : dayOf(now()) }
      }
      // The last close on or before the day (a week back covers weekends and holidays).
      const bars = await daily(pair, addDays(date, -10), date)
      const last = bars[bars.length - 1]
      if (!last || !(last.close > 0)) throw new MarketError('no-data', `No ${from}/${to} rate on ${date}.`)
      return { from, to, rate: last.close, date: last.date }
    },
    async profile(symbol) {
      const ticker = plainTicker(symbol)
      const [row, info] = await Promise.all([quoteRow(ticker), meta(ticker)])
      const timestamp = num(row.timestamp)
      return {
        symbol: ticker,
        name: str(row.name) ?? info.name,
        exchange: symbol.includes(':') ? symbol.split(':')[0] : exchangeCode(row.exchange) || info.exchange,
        currency: info.currency,
        price: /** @type {number} */ (num(row.price)),
        change: num(row.change),
        changePercent: percent(row.changePercentage ?? row.changesPercentage),
        marketCap: num(row.marketCap),
        volume: num(row.volume),
        high52: num(row.yearHigh),
        low52: num(row.yearLow),
        pe: num(row.pe),
        open: num(row.open),
        high: num(row.dayHigh),
        low: num(row.dayLow),
        previousClose: num(row.previousClose),
        lastTradeTime: timestamp !== null && timestamp > 0 && timestamp < 1e10 ? new Date(timestamp * 1000).toISOString() : null,
      }
    },
    async search(query) {
      const tickerLike = /^[A-Z]{1,5}(?:\.[A-Z]{1,2})?$/.test(query)
      const rows = list(await get(tickerLike ? 'search-symbol' : 'search-name', { query, limit: 10 }))
      /** @type {import('../provider.mjs').SearchHit[]} */
      const hits = []
      for (const raw of rows) {
        if (!isRecord(raw)) continue
        const symbol = str(raw.symbol, 20)
        const name = str(raw.name)
        if (!symbol || !name || !/^[A-Z0-9.\-=^]+$/.test(symbol)) continue
        hits.push({ symbol, name, exchange: exchangeCode(raw.exchange ?? raw.exchangeShortName) })
        if (hits.length >= 10) break
      }
      return hits
    },
    async fundamentals(symbol, field, period, fiscalYear) {
      const ticker = plainTicker(symbol)
      const source = FIELD_SOURCES[field]
      if (!source) throw unsupported(LABEL, field)
      const thisYear = Number(dayOf(now()).slice(0, 4))
      const years = fiscalYear === null ? 2 : Math.min(40, Math.max(2, thisYear - fiscalYear + 2))
      if (period === 'ttm') {
        if (source.statement === 'key-metrics' || source.statement === 'ratios') {
          const row = list(await get(`${source.statement}-ttm`, { symbol: ticker }, STATEMENT_TTL)).find(isRecord)
          const value = row ? first(row, source.names) : null
          if (value === null) throw new MarketError('no-data', `${LABEL} has no trailing-twelve-month ${field} for ${symbol}.`)
          return { symbol: ticker, field, period, fiscalYear: null, periodEnd: null, value, currency: null }
        }
        const quarters = await statementRows(ticker, source.statement, 'quarter', BALANCE_FIELDS.has(field) ? 1 : 4)
        const rows = BALANCE_FIELDS.has(field) ? quarters.slice(0, 1).map((row) => ({ ...row, period: 'TTM' })) : ttmRows(quarters)
        return { ...pickFundamental({ label: LABEL, symbol: ticker, field, period, fiscalYear: null, rows }), fiscalYear: null }
      }
      const rows = await statementRows(ticker, source.statement, period, period === 'quarter' ? years * 4 : years)
      return pickFundamental({ label: LABEL, symbol: ticker, field, period, fiscalYear, rows })
    },
  }
  return provider
}
