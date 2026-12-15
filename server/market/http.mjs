// @ts-check
/**
 * Outbound HTTP for market-data providers (fmp, alphavantage, polygon, frankfurter).
 *
 * - Requests go only to the provider's fixed hosts over https (an allow-list checked before every
 *   request and on every redirect), through the data connections' SSRF-guarded fetch
 *   (server/connections/net.mjs: resolved addresses checked, connection pinned to them, at most
 *   3 redirects, all on the allowed hosts).
 * - Time and size caps: 10 s and 8 MB by default.
 * - HTTP status codes become MarketError codes (401/403/402 → not-configured, 404 → not-found,
 *   429 → rate-limited, others → upstream) with this file's own messages. The provider's raw
 *   answer text never reaches the browser.
 * - The API key is scrubbed from every message and log line (`scrub`), whether it travels in a
 *   header or the query string.
 *
 * Tests inject `fetch` (a function shaped like the web fetch) to serve recorded JSON; the
 * default goes over the network through guardedFetch.
 */
import { guardedFetch } from '../connections/net.mjs'
import { MarketError, scrubSecrets } from './provider.mjs'

export const DEFAULT_TIMEOUT_MS = 10_000
export const DEFAULT_MAX_BYTES = 8 * 1024 * 1024
const MAX_CACHE = 200

/**
 * @typedef {import('./provider.mjs').ProviderFetch} ProviderFetch
 * @typedef {{
 *   label: string,
 *   hosts: string[],
 *   secrets?: Array<string | undefined>,
 *   fetch?: ProviderFetch,
 *   timeoutMs?: number,
 *   maxBytes?: number,
 *   now?: () => number,
 *   status?: (status: number, json: unknown) => MarketError | null,
 * }} HttpOptions
 * @typedef {{ query?: Record<string, string | number | boolean | undefined | null>, headers?: Record<string, string>, cacheMs?: number }} GetOptions
 */

/**
 * The default transport: guardedFetch, the body read to a string (capped). Non-2xx answers come
 * back as their status with no body (guardedFetch does not keep it).
 * @type {(allowUrl: (url: URL) => boolean, maxBytes: number) => ProviderFetch}
 */
const guardedTransport = (allowUrl, maxBytes) => async (url, init) => {
  try {
    const result = await guardedFetch(url, { headers: { 'user-agent': 'SpreadsheetApp-MarketData/1', accept: 'application/json', ...init.headers }, signal: init.signal, timeoutMs: 60_000, maxBytes, maxRedirects: 3, allowUrl })
    /** @type {Buffer[]} */
    const chunks = []
    for await (const chunk of result.body) chunks.push(Buffer.from(chunk))
    const body = Buffer.concat(chunks).toString('utf8')
    return { status: result.status, text: async () => body }
  } catch (error) {
    const status = /** @type {{ status?: unknown }} */ (error)?.status
    if (typeof status === 'number') return { status, text: async () => '' }
    throw error
  }
}

/** @param {HttpOptions} options */
export function createHttp(options) {
  const label = options.label
  const hosts = new Set(options.hosts.map((host) => host.toLowerCase()))
  const secrets = (options.secrets ?? []).filter((s) => typeof s === 'string' && s.length > 0)
  const timeoutMs = options.timeoutMs ?? DEFAULT_TIMEOUT_MS
  const maxBytes = options.maxBytes ?? DEFAULT_MAX_BYTES
  const now = options.now ?? Date.now
  /** @param {URL} url */
  const allowUrl = (url) => url.protocol === 'https:' && hosts.has(url.hostname.toLowerCase()) && !url.username && !url.password && (url.port === '' || url.port === '443')
  const transport = options.fetch ?? guardedTransport(allowUrl, maxBytes)
  /** @type {Map<string, { at: number, life: number, data: unknown }>} */
  const cache = new Map()
  let requests = 0

  /** @param {unknown} text */
  const scrub = (text) => scrubSecrets(text, secrets)
  /** @param {import('./provider.mjs').MarketErrorCode} code @param {string} message */
  const fail = (code, message) => new MarketError(code, scrub(message))
  /** Log lines carry the class of problem, never a URL or the key. @param {string} what */
  const log = (what) => console.warn(`[market] ${label}: ${scrub(what)}`)

  /** @param {number} status @param {unknown} json */
  function statusError(status, json) {
    const own = options.status?.(status, json)
    if (own) return own
    if (status === 401) return fail('not-configured', `${label} rejected the API key (HTTP 401). Check MARKET_API_KEY in .env.local.`)
    if (status === 402) return fail('not-configured', `${label}: this data needs a paid plan (HTTP 402).`)
    if (status === 403) return fail('not-configured', `${label} refused the request (HTTP 403): the key is wrong or your plan does not include this data.`)
    if (status === 404) return fail('not-found', `${label} has no data for this request (HTTP 404).`)
    if (status === 429) return fail('rate-limited', `${label}'s rate limit was reached (HTTP 429); try again later.`)
    if (status >= 500) return fail('upstream', `${label} is not available right now (HTTP ${status}).`)
    return fail('upstream', `${label} could not answer (HTTP ${status}).`)
  }

  /**
   * GETs `https://<first host><path>` with the query, and parses the JSON answer.
   * @param {string} path starts with `/`; dynamic segments already encoded
   * @param {GetOptions} [get]
   * @returns {Promise<unknown>}
   */
  async function getJson(path, get = {}) {
    const url = new URL(`https://${options.hosts[0]}${path}`)
    for (const [name, value] of Object.entries(get.query ?? {})) if (value !== undefined && value !== null) url.searchParams.set(name, String(value))
    if (!allowUrl(url)) throw fail('upstream', `Refused to contact ${url.hostname}: not ${label}'s host.`)
    const key = url.href + JSON.stringify(get.headers ?? {})
    const cached = cache.get(key)
    if (cached && now() - cached.at < cached.life) return cached.data
    requests++
    const controller = new AbortController()
    const timer = setTimeout(() => controller.abort(new DOMException('timeout', 'TimeoutError')), timeoutMs)
    /** @type {string} */
    let body
    let status
    try {
      const response = await transport(url.href, { method: 'GET', headers: { accept: 'application/json', ...get.headers }, signal: controller.signal })
      status = response.status
      const length = Number(response.headers?.get('content-length'))
      if (Number.isFinite(length) && length > maxBytes) throw fail('upstream', `${label}'s answer was larger than ${Math.round(maxBytes / 1024 / 1024)} MB.`)
      body = await Promise.race([
        response.text(),
        new Promise((_, reject) => controller.signal.addEventListener('abort', () => reject(controller.signal.reason), { once: true })),
      ])
    } catch (error) {
      if (error instanceof MarketError) throw error
      if (controller.signal.aborted || /** @type {{ code?: unknown }} */ (error)?.code === 'timeout') {
        log('request timed out')
        throw fail('upstream', `${label} took too long to answer.`)
      }
      const code = /** @type {{ code?: unknown }} */ (error)?.code
      if (code === 'too-large') throw fail('upstream', `${label}'s answer was larger than ${Math.round(maxBytes / 1024 / 1024)} MB.`)
      if (code === 'blocked') {
        log('a redirect or address was refused')
        throw fail('upstream', `${label} sent the request somewhere it may not go; refused.`)
      }
      log(`network error${typeof code === 'string' ? ` (${code})` : ''}`)
      throw fail('upstream', `Could not reach ${label}.`)
    } finally {
      clearTimeout(timer)
    }
    if (Buffer.byteLength(body, 'utf8') > maxBytes) throw fail('upstream', `${label}'s answer was larger than ${Math.round(maxBytes / 1024 / 1024)} MB.`)
    /** @type {unknown} */
    let json = null
    try {
      json = body ? JSON.parse(body) : null
    } catch {
      json = undefined
    }
    if (status < 200 || status >= 300) {
      log(`HTTP ${status}`)
      throw statusError(status, json)
    }
    if (json === undefined) throw fail('upstream', `${label} did not answer with JSON.`)
    if (get.cacheMs) {
      cache.set(key, { at: now(), life: get.cacheMs, data: json })
      if (cache.size > MAX_CACHE) cache.delete(/** @type {string} */ (cache.keys().next().value))
    }
    return json
  }

  return {
    getJson,
    scrub,
    fail,
    log,
    allowUrl,
    /** How many requests went out (for tests). */
    get requests() {
      return requests
    },
  }
}

// ---------------------------------------------------------------------------
// Strict readers for provider JSON: anything unexpected is null, never thrown.
// ---------------------------------------------------------------------------

/** @param {unknown} value @returns {value is Record<string, unknown>} */
export const isRecord = (value) => typeof value === 'object' && value !== null && !Array.isArray(value)

/**
 * A finite number from a number or a plain numeric string ("123.4", "-1e6"); anything else
 * ("None", "", "-", NaN, objects) is null.
 * @param {unknown} value @returns {number | null}
 */
export function num(value) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null
  if (typeof value !== 'string') return null
  const text = value.trim()
  if (!/^[-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?$/i.test(text)) return null
  const n = Number(text)
  return Number.isFinite(n) ? n : null
}

/** A percentage written as "1.23%" or 1.23, as a fraction (0.0123). @param {unknown} value */
export function percent(value) {
  const n = num(typeof value === 'string' ? value.trim().replace(/%$/, '') : value)
  return n === null ? null : n / 100
}

/** A calendar date `YYYY-MM-DD` from text that starts with one (a timestamp is cut to its date). @param {unknown} value */
export function isoDay(value) {
  if (typeof value !== 'string') return null
  const match = /^(\d{4})-(\d{2})-(\d{2})(?:$|[T ])/.exec(value.trim())
  if (!match) return null
  const iso = `${match[1]}-${match[2]}-${match[3]}`
  const time = Date.parse(`${iso}T00:00:00Z`)
  return Number.isFinite(time) && new Date(time).toISOString().slice(0, 10) === iso ? iso : null
}

/** Display text: a string, control characters removed, trimmed, at most `max` characters; else null. @param {unknown} value @param {number} [max] */
export function str(value, max = 200) {
  if (typeof value !== 'string') return null
  // eslint-disable-next-line no-control-regex
  const text = value.replace(/[\u0000-\u001f\u007f‪-‮⁦-⁩]/g, ' ').trim().slice(0, max)
  return text || null
}

/** A three-letter currency code (upper-cased) or null. @param {unknown} value */
export function currencyCode(value) {
  const text = typeof value === 'string' ? value.trim().toUpperCase() : ''
  return /^[A-Z]{3}$/.test(text) ? text : null
}

/** The ticker without a market prefix: `XNAS:MSFT` → `MSFT`. @param {string} symbol */
export const plainTicker = (symbol) => symbol.split(':').pop() ?? symbol

/** Common exchange names to ISO 10383 market identifiers, as the Stocks data type shows them. */
const MIC = /** @type {Record<string, string>} */ ({
  NASDAQ: 'XNAS', NMS: 'XNAS', NGM: 'XNAS', NCM: 'XNAS', 'NASDAQ GLOBAL SELECT': 'XNAS', NYSE: 'XNYS', NYQ: 'XNYS', 'NEW YORK STOCK EXCHANGE': 'XNYS',
  AMEX: 'XASE', 'NYSE AMERICAN': 'XASE', NYSEAMERICAN: 'XASE', 'NYSE MKT': 'XASE', ARCA: 'ARCX', NYSEARCA: 'ARCX', 'NYSE ARCA': 'ARCX',
  BATS: 'BATS', CBOE: 'BATS', OTC: 'OTCM', LSE: 'XLON', LON: 'XLON', TSX: 'XTSE', TOR: 'XTSE', XETRA: 'XETR', ETR: 'XETR', EURONEXT: 'XPAR', PAR: 'XPAR',
  ASX: 'XASX', HKSE: 'XHKG', HKG: 'XHKG', JPX: 'XJPX', TYO: 'XJPX', SIX: 'XSWX', NSE: 'XNSE', BSE: 'XBOM',
})

/** An exchange name or code as a market identifier when known, else the code itself (letters and digits, ≤ 12). @param {unknown} value */
export function exchangeCode(value) {
  const text = typeof value === 'string' ? value.trim().toUpperCase() : ''
  if (!text) return ''
  if (/^X[A-Z]{3}$/.test(text)) return text
  return MIC[text] ?? text.replace(/[^A-Z0-9]/g, '').slice(0, 12)
}

/** Days since 1970 → `YYYY-MM-DD`, and back. */
export const dayOf = (/** @type {number} */ ms) => new Date(ms).toISOString().slice(0, 10)
export const addDays = (/** @type {string} */ iso, /** @type {number} */ days) => dayOf(Date.parse(`${iso}T00:00:00Z`) + days * 86_400_000)
