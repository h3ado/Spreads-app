// @ts-check
/**
 * A deterministic stand-in for a market-data service, for tests and for trying the
 * functions without an account (`MARKET_FAKE=1 npm run dev`; the production server
 * refuses it). Nothing here touches the network.
 *
 * Every symbol gets its own price path, seeded by the symbol, starting on
 * 2000-01-03: the same symbol and date always give the same numbers, whatever range
 * was asked for. Trading days are Monday to Friday (no holidays). Days after "today"
 * have no data. A symbol containing INVALID is reported as unknown, so the error path
 * can be tried too.
 *
 * Exchange rates (`fx`) are generated the same way: each currency in FX_BASE has a
 * units-per-US-dollar level that drifts smoothly with the date (a few percent over
 * months), identical for the same currency and day. Weekends take Friday's rate and
 * report Friday's date; dates before 2000-01-03 or after "today" have no data; codes
 * not in FX_BASE are unknown.
 *
 * Profiles (the Stocks linked data type) come from the same price path: the last bar is
 * the price, the bar before it the previous close, the last 252 bars the 52-week range;
 * P/E is a fixed number per symbol. A few well-known tickers have their company names
 * (DIRECTORY) so that converting "Microsoft" can be tried; their numbers are just as
 * made up as every other symbol's. `search` finds directory entries by name or ticker
 * and, for text typed like a ticker (1-5 capital letters), that ticker itself.
 *
 * Fundamentals (=FUNDAMENTAL) are generated per symbol too (`fakeStatements`): calendar fiscal
 * years from 2000 to the last one that has ended, revenue growing 7% a year from a level seeded
 * by the ticker, the other lines fixed shares of it, quarters 23/24/25/28% of the year; market
 * values (market cap, P/E, EV, EV/EBITDA) are current only, from the profile's market cap.
 */
import { aggregate, dayNumber, isoDate, MarketError } from '../provider.mjs'
import { pickFundamental, ttmRows, VALUATION_FIELDS } from '../fundamentals.mjs'

const EPOCH = dayNumber('2000-01-03')

/** FNV-1a: a stable 32-bit seed per symbol. @param {string} text */
function hash(text) {
  let h = 0x811c9dc5
  for (let i = 0; i < text.length; i++) {
    h ^= text.charCodeAt(i)
    h = Math.imul(h, 0x01000193)
  }
  return h >>> 0
}

/** mulberry32. @param {number} seed */
function random(seed) {
  let a = seed
  return () => {
    a = (a + 0x6d2b79f5) | 0
    let t = Math.imul(a ^ (a >>> 15), 1 | a)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

const round2 = (/** @type {number} */ n) => Math.round(n * 100) / 100

/** Units of each currency per US dollar, roughly where they were in 2025 (the fake rates move around these). */
export const FX_BASE = /** @type {Record<string, number>} */ ({
  USD: 1, EUR: 0.92, GBP: 0.79, JPY: 150, CHF: 0.88, CAD: 1.36, AUD: 1.52, NZD: 1.65, SEK: 10.5, NOK: 10.6,
  DKK: 6.87, CNY: 7.2, HKD: 7.8, SGD: 1.34, INR: 83, BRL: 5.1, MXN: 17.5, ZAR: 18.5, KRW: 1350, PLN: 4,
})

/** Six significant digits, as rate services usually quote. @param {number} n */
const significant = (n) => Number(n.toPrecision(6))

/**
 * Units of `currency` per US dollar on a day (days since 1970): a smooth, deterministic drift.
 * @param {string} currency @param {number} day
 */
function perDollar(currency, day) {
  if (currency === 'USD') return 1
  const seed = hash(currency)
  const phase = (seed % 1000) / 159
  const wave = 0.04 * Math.sin(day / (40 + (seed % 23)) + phase) + 0.02 * Math.sin(day / (300 + (seed % 97)) + phase * 2)
  return FX_BASE[currency] * (1 + wave)
}

/** Company names for a few tickers, so text-to-stock conversion can be tried. Prices stay fake. */
export const DIRECTORY = /** @type {Array<{ symbol: string, name: string, exchange: string }>} */ ([
  { symbol: 'MSFT', name: 'Microsoft Corp', exchange: 'XNAS' },
  { symbol: 'AAPL', name: 'Apple Inc', exchange: 'XNAS' },
  { symbol: 'GOOGL', name: 'Alphabet Inc Class A', exchange: 'XNAS' },
  { symbol: 'GOOG', name: 'Alphabet Inc Class C', exchange: 'XNAS' },
  { symbol: 'AMZN', name: 'Amazon.com Inc', exchange: 'XNAS' },
  { symbol: 'NVDA', name: 'NVIDIA Corp', exchange: 'XNAS' },
  { symbol: 'META', name: 'Meta Platforms Inc', exchange: 'XNAS' },
  { symbol: 'TSLA', name: 'Tesla Inc', exchange: 'XNAS' },
  { symbol: 'IBM', name: 'International Business Machines Corp', exchange: 'XNYS' },
  { symbol: 'KO', name: 'Coca-Cola Co', exchange: 'XNYS' },
  { symbol: 'JPM', name: 'JPMorgan Chase & Co', exchange: 'XNYS' },
  { symbol: 'MU', name: 'Micron Technology Inc', exchange: 'XNAS' },
])

const QUARTER_SHARE = [0.23, 0.24, 0.25, 0.28]
const QUARTER_END = ['03-31', '06-30', '09-30', '12-31']

/**
 * Made-up statements for a ticker: annual rows (FY = calendar year) and quarterly rows up to the
 * last period that ended before `today`, newest first.
 * @param {string} ticker @param {string} today YYYY-MM-DD
 * @returns {{ annual: import('../fundamentals.mjs').StatementRow[], quarter: import('../fundamentals.mjs').StatementRow[], shares: number }}
 */
export function fakeStatements(ticker, today) {
  const seed = hash(ticker)
  const base = ((seed % 900) + 100) * 1e8
  const shares = ((seed % 50) + 5) * 1e8
  const year = Number(today.slice(0, 4))
  /** @param {number} revenue */
  const lines = (revenue) => {
    const r = (/** @type {number} */ k) => Math.round(revenue * k / 1e6) * 1e6
    const net = r(0.21)
    return {
      revenue: r(1), gross_profit: r(0.6), ebitda: r(0.35), operating_income: r(0.28), net_income: net, eps: Math.round((net / shares) * 100) / 100,
      shares_out: shares, total_assets: r(2.2), total_debt: r(0.5), cash: r(0.3), free_cash_flow: r(0.25),
    }
  }
  const annualRevenue = (/** @type {number} */ y) => base * 1.07 ** (y - 2015)
  /** @type {import('../fundamentals.mjs').StatementRow[]} */
  const annual = []
  /** @type {import('../fundamentals.mjs').StatementRow[]} */
  const quarter = []
  for (let y = 2000; y <= year; y++) {
    const end = `${y}-12-31`
    if (end < today) annual.push({ fiscalYear: y, period: 'FY', periodEnd: end, currency: 'USD', values: lines(annualRevenue(y)) })
    for (let q = 0; q < 4; q++) {
      const qEnd = `${y}-${QUARTER_END[q]}`
      if (qEnd < today) quarter.push({ fiscalYear: y, period: `Q${q + 1}`, periodEnd: qEnd, currency: 'USD', values: lines(annualRevenue(y) * QUARTER_SHARE[q]) })
    }
  }
  // EPS of the parts should add up to the year's: keep the quarters' own rounding, as services do.
  return { annual: annual.reverse(), quarter: quarter.reverse(), shares }
}

/** Lower case, letters and digits only. @param {string} text */
const fold = (text) => text.toLowerCase().normalize('NFKD').replace(/[^a-z0-9]+/g, ' ').trim()

/**
 * @param {{ today?: () => string, delayMs?: number }} [options]
 * @returns {import('../provider.mjs').MarketProvider & { calls: number, fx: NonNullable<import('../provider.mjs').MarketProvider['fx']>,
 *   profile: NonNullable<import('../provider.mjs').MarketProvider['profile']>, search: NonNullable<import('../provider.mjs').MarketProvider['search']>,
 *   fundamentals: NonNullable<import('../provider.mjs').MarketProvider['fundamentals']>, test: () => Promise<void> }}
 */
export function createProvider(options = {}) {
  const today = options.today ?? (() => new Date().toISOString().slice(0, 10))
  /** Daily bars per symbol, from EPOCH, grown on demand. @type {Map<string, { next: () => number, bars: import('../provider.mjs').Bar[], day: number, close: number }>} */
  const paths = new Map()

  /** @param {string} symbol @param {number} lastDay */
  const barsUntil = (symbol, lastDay) => {
    let path = paths.get(symbol)
    if (!path) {
      const seed = hash(symbol)
      path = { next: random(seed), bars: [], day: EPOCH, close: 20 + (seed % 480) }
      paths.set(symbol, path)
    }
    while (path.day <= lastDay) {
      const day = path.day++
      const weekday = (day + 3) % 7
      if (weekday > 4) continue
      const r = path.next
      const open = path.close * (1 + (r() - 0.5) * 0.01)
      const close = Math.max(1, open * (1 + (r() - 0.4985) * 0.03))
      const high = Math.max(open, close) * (1 + r() * 0.01)
      const low = Math.min(open, close) * (1 - r() * 0.01)
      path.close = close
      path.bars.push({ date: isoDate(day), open: round2(open), high: round2(high), low: round2(low), close: round2(close), volume: Math.round(1_000_000 * (1 + r() * 4)) })
    }
    return path.bars
  }

  /** @param {string} symbol */
  const check = (symbol) => {
    if (symbol.includes('INVALID')) throw new MarketError('not-found', `Unknown symbol ${symbol}.`)
  }
  const describe = (/** @type {string} */ symbol) => ({ symbol, name: `${symbol.split(':').pop()} Corp (fake data)`, currency: 'USD' })
  const wait = () => (options.delayMs ? new Promise((resolve) => setTimeout(resolve, options.delayMs)) : Promise.resolve())

  const provider = {
    name: 'fake',
    calls: 0,
    async history(/** @type {string} */ symbol, /** @type {string} */ start, /** @type {string} */ end, /** @type {0 | 1 | 2} */ interval) {
      provider.calls++
      await wait()
      check(symbol)
      const last = Math.min(dayNumber(end), dayNumber(today()))
      const bars = barsUntil(symbol, last).filter((bar) => bar.date >= start && bar.date <= end)
      if (!bars.length) throw new MarketError('no-data', `No data for ${symbol} between ${start} and ${end}.`)
      return { ...describe(symbol), rows: aggregate(bars.map((bar) => ({ ...bar })), interval) }
    },
    async fx(/** @type {string} */ from, /** @type {string} */ to, /** @type {string | null} */ date) {
      provider.calls++
      await wait()
      for (const code of [from, to]) if (!(code in FX_BASE)) throw new MarketError('not-found', `Unknown currency ${code}.`)
      let day = Math.min(date ? dayNumber(date) : Infinity, dayNumber(today()))
      // Weekends take Friday's rate.
      while ((day + 3) % 7 > 4) day--
      if (day < EPOCH) throw new MarketError('no-data', `No ${from}/${to} rate on ${date}.`)
      return { from, to, rate: significant(perDollar(to, day) / perDollar(from, day)), date: isoDate(day) }
    },
    async profile(/** @type {string} */ symbol) {
      provider.calls++
      await wait()
      check(symbol)
      const ticker = symbol.split(':').pop() ?? symbol
      const known = DIRECTORY.find((entry) => entry.symbol === ticker)
      const bars = barsUntil(ticker, dayNumber(today()))
      const last = bars[bars.length - 1]
      const previous = bars[bars.length - 2] ?? last
      const year = bars.slice(-252)
      const change = round2(last.close - previous.close)
      const seed = hash(ticker)
      return {
        symbol: ticker,
        name: known?.name ?? `${ticker} Corp (fake data)`,
        exchange: symbol.includes(':') ? symbol.split(':')[0] : known?.exchange ?? 'XNAS',
        currency: 'USD',
        price: last.close,
        change,
        changePercent: Math.round((change / previous.close) * 1e6) / 1e6,
        marketCap: Math.round(last.close * (50_000_000 + (seed % 1000) * 1_000_000)),
        volume: last.volume,
        high52: Math.max(...year.map((bar) => bar.high)),
        low52: Math.min(...year.map((bar) => bar.low)),
        pe: round2(8 + (seed % 4000) / 100),
        open: last.open,
        high: last.high,
        low: last.low,
        previousClose: previous.close,
        lastTradeTime: `${last.date}T20:00:00Z`,
      }
    },
    async search(/** @type {string} */ query) {
      provider.calls++
      await wait()
      const typed = query.trim()
      const wanted = fold(typed)
      if (!wanted || typed.toUpperCase().includes('INVALID')) return []
      const words = (/** @type {string} */ name) => fold(name).split(' ')
      const hits = DIRECTORY.filter((entry) => entry.symbol.toLowerCase() === wanted || fold(entry.name).startsWith(wanted)
        || words(entry.name).some((word) => word.startsWith(wanted) && wanted.length >= 3))
      const ticker = /^(?:[A-Z]{4}:)?[A-Z]{1,5}$/.test(typed) ? typed : null
      if (ticker && !hits.some((hit) => hit.symbol === ticker.split(':').pop())) {
        hits.push({ symbol: ticker.split(':').pop() ?? ticker, name: `${ticker.split(':').pop()} Corp (fake data)`, exchange: ticker.includes(':') ? ticker.split(':')[0] : 'XNAS' })
      }
      // Exact ticker or exact name first.
      hits.sort((a, b) => Number(b.symbol.toLowerCase() === wanted || fold(b.name) === wanted) - Number(a.symbol.toLowerCase() === wanted || fold(a.name) === wanted))
      return hits.slice(0, 10).map((hit) => ({ ...hit }))
    },
    async fundamentals(/** @type {string} */ symbol, /** @type {import('../provider.mjs').FundamentalField} */ field, /** @type {import('../provider.mjs').FundamentalPeriod} */ period, /** @type {number | null} */ fiscalYear) {
      provider.calls++
      await wait()
      check(symbol)
      const ticker = symbol.split(':').pop() ?? symbol
      const statements = fakeStatements(ticker, today())
      const ttm = ttmRows(statements.quarter)
      if (VALUATION_FIELDS.has(field)) {
        // Current market values only.
        if (fiscalYear !== null) throw new MarketError('no-data', `The fake provider has only current ${field} for ${symbol}, not fiscal ${fiscalYear}.`)
        const profile = await provider.profile(symbol)
        provider.calls--
        const latest = ttm[0]
        const marketCap = /** @type {number} */ (profile.marketCap)
        const ev = marketCap + (latest?.values.total_debt ?? 0) - (latest?.values.cash ?? 0)
        const values = { market_cap: marketCap, pe: Math.round((marketCap / (latest?.values.net_income ?? NaN)) * 100) / 100, ev, ev_ebitda: Math.round((ev / (latest?.values.ebitda ?? NaN)) * 100) / 100 }
        return { symbol, field, period, fiscalYear: null, periodEnd: profile.lastTradeTime?.slice(0, 10) ?? null, value: values[/** @type {'market_cap'} */ (field)], currency: 'USD' }
      }
      const rows = period === 'ttm' ? ttm : period === 'quarter' ? statements.quarter : statements.annual
      return pickFundamental({ label: 'The fake provider', symbol, field, period, fiscalYear, rows })
    },
    async test() {
      await provider.quote('MSFT')
    },
    async quote(/** @type {string} */ symbol) {
      provider.calls++
      await wait()
      check(symbol)
      const bars = barsUntil(symbol, dayNumber(today()))
      const last = bars[bars.length - 1]
      const previous = bars[bars.length - 2] ?? last
      const change = round2(last.close - previous.close)
      return {
        ...describe(symbol),
        price: last.close,
        change,
        changePercent: Math.round((change / previous.close) * 1e6) / 1e6,
        volume: last.volume,
        marketCap: Math.round(last.close * (50_000_000 + (hash(symbol) % 1000) * 1_000_000)),
        asOf: last.date,
      }
    },
  }
  return provider
}
