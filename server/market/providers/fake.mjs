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
 */
import { aggregate, dayNumber, isoDate, MarketError } from '../provider.mjs'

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

/**
 * @param {{ today?: () => string, delayMs?: number }} [options]
 * @returns {import('../provider.mjs').MarketProvider & { calls: number, fx: NonNullable<import('../provider.mjs').MarketProvider['fx']> }}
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
