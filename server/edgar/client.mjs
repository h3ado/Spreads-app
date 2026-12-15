// @ts-check
/**
 * SEC EDGAR client for the financial statement import: company search over EDGAR's ticker file
 * and a company's XBRL facts. Outbound only through the market-data HTTP layer
 * (server/market/http.mjs): https to exactly `www.sec.gov` (the ticker file) and `data.sec.gov`
 * (company facts), each its own allow-list checked before the request and on every redirect by
 * the SSRF-guarded fetch, with time and size caps, status codes mapped to MarketError codes and
 * secrets scrubbed from every message.
 *
 * - The SEC asks every program to send a User-Agent naming it with a contact address. It comes
 *   ONLY from SEC_USER_AGENT in `.env.local`; without it (or with an unusable one) nothing is
 *   requested and every call fails `not-configured` with how to set it. Its value is scrubbed
 *   from messages and logs like a key (it holds the user's e-mail).
 * - SEC's fair-access limit is 10 requests a second; this client sends at most 5 a second
 *   (`RATE_PER_SECOND`), queueing up to `MAX_QUEUE` callers and refusing more as `rate-limited`.
 * - The ticker file (~1 MB) is kept 24 h; a company's facts (5–30 MB, read up to 64 MB) are
 *   reduced to the concepts the import uses before they are kept, 6 h, at most 20 companies.
 *   Identical requests in flight are shared.
 *
 * Tests and EDGAR_FAKE=1 (development only) inject `fetch` to serve canned JSON: no network.
 */
import { MarketError } from '../market/provider.mjs'
import { createHttp } from '../market/http.mjs'
import { wantedConcepts } from './concepts.mjs'
import { readCompanyFacts, readTickers } from './validate.mjs'

export const TICKERS_HOST = 'www.sec.gov'
export const FACTS_HOST = 'data.sec.gov'
export const TICKERS_PATH = '/files/company_tickers.json'
export const TICKERS_TTL_MS = 24 * 3600_000
export const FACTS_TTL_MS = 6 * 3600_000
export const FACTS_MAX_BYTES = 64 * 1024 * 1024
export const TICKERS_MAX_BYTES = 8 * 1024 * 1024
export const RATE_PER_SECOND = 5
export const MAX_QUEUE = 20
const MAX_FACT_CACHE = 20

export const NOT_CONFIGURED_MESSAGE = 'Set SEC_USER_AGENT in .env.local (e.g. `YourApp/1.0 your-email@example.com`), then restart the app. The SEC asks every program that reads EDGAR to name itself and give a contact address.'

/**
 * Why a SEC_USER_AGENT value cannot be sent, or null when it can: printable ASCII (it becomes an
 * HTTP header), 8–200 characters, with an e-mail-like contact that is not the documentation's
 * example address.
 * @param {string | undefined} value
 */
export function userAgentProblem(value) {
  if (value === undefined || value.trim() === '') return NOT_CONFIGURED_MESSAGE
  const text = value.trim()
  if (text.length < 8 || text.length > 200 || !/^[\x20-\x7e]+$/.test(text)) return `SEC_USER_AGENT in .env.local must be 8 to 200 plain characters, e.g. \`YourApp/1.0 your-email@example.com\`.`
  if (!/[^\s@]+@[^\s@]+\.[^\s@]+/.test(text)) return 'SEC_USER_AGENT in .env.local must include a contact e-mail address, e.g. `YourApp/1.0 your-email@example.com`.'
  if (/@example\.(com|org|net)\b/i.test(text)) return 'SEC_USER_AGENT in .env.local still has the example address: put your own contact e-mail there.'
  return null
}

/**
 * Sends at most `perSecond` requests in any second: a caller waits for a free slot; more than
 * `maxQueue` waiting callers are refused.
 * @param {{ perSecond?: number, maxQueue?: number, now?: () => number, sleep?: (ms: number) => Promise<void> }} [options]
 */
export function createRateLimiter(options = {}) {
  const perSecond = options.perSecond ?? RATE_PER_SECOND
  const maxQueue = options.maxQueue ?? MAX_QUEUE
  const now = options.now ?? Date.now
  const sleep = options.sleep ?? ((ms) => new Promise((resolve) => setTimeout(resolve, ms)))
  /** Start times of the recent requests. @type {number[]} */
  let recent = []
  let waiting = 0
  let tail = Promise.resolve()
  return {
    /** Resolves when a request may go out. */
    take() {
      if (waiting >= maxQueue) return Promise.reject(new MarketError('rate-limited', 'Too many SEC EDGAR requests at once; try again in a moment.'))
      waiting++
      const turn = tail.then(async () => {
        for (;;) {
          const t = now()
          recent = recent.filter((at) => t - at < 1000)
          if (recent.length < perSecond) {
            recent.push(t)
            return
          }
          await sleep(Math.max(1, 1000 - (t - recent[0])))
        }
      }).finally(() => {
        waiting--
      })
      tail = turn.catch(() => {})
      return turn
    },
    get waiting() {
      return waiting
    },
  }
}

/**
 * @typedef {import('./validate.mjs').Company} Company
 * @typedef {import('./validate.mjs').CompanyFacts} CompanyFacts
 * @typedef {{
 *   userAgent?: string,
 *   fetch?: import('../market/provider.mjs').ProviderFetch,
 *   now?: () => number,
 *   limiter?: ReturnType<typeof createRateLimiter>,
 *   factsMaxBytes?: number,
 *   timeoutMs?: number,
 *   fake?: boolean,
 * }} EdgarOptions
 */

/** @param {EdgarOptions} options */
export function createEdgarClient(options = {}) {
  const now = options.now ?? Date.now
  const problem = userAgentProblem(options.userAgent)
  const userAgent = problem ? null : /** @type {string} */ (options.userAgent).trim()
  const secrets = userAgent ? [userAgent, ...(userAgent.match(/[^\s@<>()]+@[^\s@<>()]+/g) ?? [])] : []
  const limiter = options.limiter ?? createRateLimiter({ now })
  /** @param {number} status */
  const status = (status) => {
    if (status === 403) return new MarketError('rate-limited', 'SEC EDGAR refused the request (HTTP 403). It does this when requests come too fast or without a proper SEC_USER_AGENT; wait a minute and try again.')
    if (status === 404) return new MarketError('not-found', 'SEC EDGAR has no XBRL financial data for this company (HTTP 404).')
    if (status === 429) return new MarketError('rate-limited', 'SEC EDGAR\'s rate limit was reached (HTTP 429); wait a minute and try again.')
    if (status === 401) return new MarketError('upstream', 'SEC EDGAR refused the request (HTTP 401).')
    return null
  }
  const common = { label: 'SEC EDGAR', secrets, fetch: options.fetch, now, timeoutMs: options.timeoutMs ?? 30_000, status }
  const tickersHttp = createHttp({ ...common, hosts: [TICKERS_HOST], maxBytes: TICKERS_MAX_BYTES })
  const factsHttp = createHttp({ ...common, hosts: [FACTS_HOST], maxBytes: options.factsMaxBytes ?? FACTS_MAX_BYTES })
  const wanted = wantedConcepts()

  /** @type {{ at: number, data: Company[] } | null} */
  let tickers = null
  /** @type {Promise<Company[]> | null} */
  let tickersPending = null
  /** @type {Map<string, { at: number, data: CompanyFacts }>} */
  const factsCache = new Map()
  /** @type {Map<string, Promise<CompanyFacts>>} */
  const factsPending = new Map()

  const ensureConfigured = () => {
    if (problem) throw new MarketError('not-configured', problem)
  }

  /** @param {ReturnType<typeof createHttp>} http @param {string} path */
  const get = async (http, path) => {
    await limiter.take()
    return http.getJson(path, { headers: { 'user-agent': /** @type {string} */ (userAgent), accept: 'application/json' } })
  }

  /** @returns {Promise<Company[]>} */
  async function companies() {
    ensureConfigured()
    if (tickers && now() - tickers.at < TICKERS_TTL_MS) return tickers.data
    tickersPending ??= (async () => {
      try {
        const list = readTickers(await get(tickersHttp, TICKERS_PATH))
        if (!list) throw new MarketError('upstream', 'SEC EDGAR\'s company list was not in the expected form.')
        tickers = { at: now(), data: list }
        return list
      } finally {
        tickersPending = null
      }
    })()
    return tickersPending
  }

  /**
   * Up to 10 companies for a ticker, a name or a CIK, best first: exact ticker or CIK, ticker
   * prefix, name prefix, then names containing every word.
   * @param {string} query
   */
  async function search(query) {
    const list = await companies()
    const q = query.trim().toUpperCase()
    const digits = /^\d{1,10}$/.test(q) ? q.padStart(10, '0') : null
    const words = q.split(/\s+/).filter(Boolean)
    /** @type {Array<{ company: Company, score: number }>} */
    const hits = []
    for (const company of list) {
      const name = company.name.toUpperCase()
      let score = -1
      if (company.ticker === q || company.cik === digits) score = 0
      else if (company.ticker.startsWith(q)) score = 1
      else if (name.startsWith(q)) score = 2
      else if (words.length && words.every((w) => name.includes(w))) score = 3
      if (score >= 0) hits.push({ company, score })
    }
    hits.sort((a, b) => a.score - b.score || a.company.ticker.length - b.company.ticker.length || a.company.ticker.localeCompare(b.company.ticker))
    return hits.slice(0, 10).map((h) => h.company)
  }

  /**
   * A company's facts for the concepts the import reads.
   * @param {string} cik ten digits
   * @returns {Promise<CompanyFacts & { ticker: string | null }>}
   */
  async function facts(cik) {
    ensureConfigured()
    const cached = factsCache.get(cik)
    const data = cached && now() - cached.at < FACTS_TTL_MS ? cached.data : await (() => {
      const pending = factsPending.get(cik)
      if (pending) return pending
      const promise = (async () => {
        try {
          const read = readCompanyFacts(await get(factsHttp, `/api/xbrl/companyfacts/CIK${cik}.json`), wanted, cik)
          if (!read) throw new MarketError('upstream', 'SEC EDGAR\'s company facts were not in the expected form.')
          factsCache.delete(cik)
          factsCache.set(cik, { at: now(), data: read })
          if (factsCache.size > MAX_FACT_CACHE) factsCache.delete(/** @type {string} */ (factsCache.keys().next().value))
          return read
        } finally {
          factsPending.delete(cik)
        }
      })()
      factsPending.set(cik, promise)
      return promise
    })()
    // The ticker, when the company list is already at hand (it never costs a request here).
    const ticker = tickers?.data.find((c) => c.cik === cik)?.ticker ?? null
    return { ...data, ticker }
  }

  return {
    configured: !problem,
    fake: options.fake === true,
    problem,
    search,
    facts,
    /** For the host allow-list tests. */
    allowUrl: (/** @type {URL} */ url) => tickersHttp.allowUrl(url) || factsHttp.allowUrl(url),
    scrub: (/** @type {unknown} */ text) => factsHttp.scrub(text),
    /** How many requests went out (for tests). */
    get requests() {
      return tickersHttp.requests + factsHttp.requests
    },
  }
}

/** @typedef {ReturnType<typeof createEdgarClient>} EdgarClient */
