// @ts-check
/**
 * Frankfurter (https://frankfurter.dev): the European Central Bank's daily reference rates, free
 * and without a key. Exchange rates only: `FX_PROVIDER=frankfurter` in `.env.local` serves FXRATE
 * and FXCONVERT from it whatever MARKET_PROVIDER is (also on its own, with MARKET_PROVIDER unset).
 * As MARKET_PROVIDER it answers exchange rates and reports "not configured" for everything else.
 *
 *   latest   GET https://api.frankfurter.dev/v1/latest?base=EUR&symbols=USD
 *   a day    GET https://api.frankfurter.dev/v1/2024-06-28?base=EUR&symbols=USD
 *   → { "amount": 1, "base": "EUR", "date": "2024-06-28", "rates": { "USD": 1.0705 } }
 *
 * The ECB publishes about 30 currencies on working days from 1999-01-04; a weekend or holiday
 * answers with the last working day before it (its date is the rate's date). Unknown currencies
 * are a 404 (or 422). Endpoints listed in docs/market-data.md.
 */
import { MarketError, NOT_CONFIGURED_MESSAGE } from '../provider.mjs'
import { createHttp, isoDay, isRecord, num } from '../http.mjs'

export const HOSTS = ['api.frankfurter.dev']
const LABEL = 'Frankfurter (ECB rates)'

/** @param {import('../provider.mjs').ProviderOptions} options */
export function createProvider(options) {
  const http = createHttp({
    label: LABEL,
    hosts: HOSTS,
    fetch: options.fetch,
    timeoutMs: options.timeoutMs,
    maxBytes: options.maxBytes ?? 256 * 1024,
    now: options.now,
    status: (status) => (status === 404 || status === 422 ? new MarketError('not-found', `${LABEL} has no rate for one of these currencies.`) : null),
  })
  /** @returns {Promise<never>} */
  const notHere = async (/** @type {unknown[]} */ ..._args) => {
    throw new MarketError('not-configured', `${NOT_CONFIGURED_MESSAGE} (Frankfurter has exchange rates only)`)
  }

  /** @param {string} from @param {string} to @param {string | null} date */
  const fx = async (from, to, date) => {
    const json = await http.getJson(`/v1/${date ?? 'latest'}`, { query: { base: from, symbols: to } })
    const rates = isRecord(json) && isRecord(json.rates) ? json.rates : null
    const rate = rates ? num(rates[to]) : null
    const day = isRecord(json) ? isoDay(json.date) : null
    if (rate === null || !(rate > 0) || !day) throw new MarketError('no-data', date ? `No ${from}/${to} rate on ${date}.` : `No ${from}/${to} rate.`)
    // Before the first fixing (1999-01-04) the service answers with a later day: no rate for that date.
    if (date && day > date) throw new MarketError('no-data', `No ${from}/${to} rate on ${date} (ECB rates start on 1999-01-04).`)
    return { from, to, rate, date: day }
  }

  return {
    name: 'frankfurter',
    configured: true,
    fx,
    async test() {
      await fx('EUR', 'USD', null)
    },
    history: notHere,
    quote: notHere,
    profile: notHere,
    search: notHere,
    fundamentals: notHere,
  }
}
