// @ts-check
import { ERROR_STATUS, MarketError, NOT_CONFIGURED_MESSAGE } from './market/provider.mjs'
import { isProviderName, MAX_MARKET_BODY_BYTES, validateFxRequest, validateHistoryRequest, validateProfileQuery, validateQuoteRequest, validateSearchQuery } from './market/validate.mjs'
import { isLoopbackRequest, LOCAL_ONLY_MESSAGE } from './local-only.mjs'
import { checkOrigin } from './validate.mjs'

/**
 * The market-data endpoints behind STOCKHISTORY and STOCKQUOTE. The browser never
 * talks to a market-data service itself: it asks this server, which holds the
 * provider's key (MARKET_API_KEY in `.env.local`) and passes the request to the
 * provider chosen by MARKET_PROVIDER (default `none`). See docs/market-data.md.
 *
 *   GET  /api/market/status   -> { provider, configured }
 *   POST /api/market/history  { symbol, start, end, interval } -> { ok: true, data: History }
 *   POST /api/market/quote    { symbol }                       -> { ok: true, data: Quote }
 *   POST /api/market/fx       { from, to, date? }              -> { ok: true, data: FxRate }
 *   GET  /api/market/profile?symbols=MSFT,AAPL -> { ok: true, data: [{ symbol, ok: true, profile } | { symbol, ok: false, error }] }
 *   GET  /api/market/search?q=Microsoft        -> { ok: true, data: SearchHit[] }
 *
 * Profiles and search serve the Stocks linked data type (src/linked); each symbol of a
 * profile request is answered (and cached, like a quote) on its own, so one unknown
 * symbol does not fail the others.
 *
 * Failures are `{ ok: false, error: { code, message } }` with a matching status.
 * Same Host/Origin rules as the AI proxy. Identical requests in flight are shared,
 * answers are kept for a while (quotes and latest exchange rates a minute, history and
 * dated rates ten minutes), and calls that
 * reach the provider are rate-limited (MARKET_RATE_LIMIT per minute, default 60).
 *
 * Mounted by the Vite dev server (server/vite-plugin.mjs) and the production server
 * (server/index.mjs).
 */

/**
 * @typedef {import('node:http').IncomingMessage} Request
 * @typedef {import('node:http').ServerResponse} Response
 * @typedef {import('./market/provider.mjs').MarketProvider} MarketProvider
 * @typedef {{
 *   provider: MarketProvider | Promise<MarketProvider>,
 *   extraHosts?: string[],
 *   ratePerMinute?: number,
 *   quoteTtlMs?: number,
 *   historyTtlMs?: number,
 *   now?: () => number,
 * }} MarketProxyOptions
 */

const MAX_CACHE_ENTRIES = 500

/**
 * Loads `server/market/providers/<name>.mjs`. The fake provider is for development and
 * tests only, so it needs `allowFake`.
 * @param {{ name?: string, apiKey?: string, allowFake?: boolean, env?: Record<string, string | undefined> }} options
 * @returns {Promise<MarketProvider>}
 */
export async function loadMarketProvider(options) {
  const name = (options.name || 'none').trim().toLowerCase()
  if (!isProviderName(name)) throw new Error(`MARKET_PROVIDER "${name}" is not a valid provider name.`)
  if (name === 'fake' && !options.allowFake) throw new Error('The fake market-data provider is for development only (MARKET_FAKE=1 npm run dev).')
  const module = await import(new URL(`./market/providers/${name}.mjs`, import.meta.url).href)
  if (typeof module.createProvider !== 'function') throw new Error(`server/market/providers/${name}.mjs does not export createProvider().`)
  return module.createProvider({ apiKey: options.apiKey, env: options.env ?? process.env })
}

/**
 * Reads the provider settings from the environment (after loadServerEnv). Falls back to
 * `none` with a console message when the configured provider cannot be loaded.
 * @param {{ dev: boolean }} options
 */
export async function providerFromEnv({ dev }) {
  const fake = dev && process.env.MARKET_FAKE === '1'
  if (!dev && process.env.MARKET_FAKE) console.warn('[market] MARKET_FAKE is ignored by the production server.')
  if (fake) console.warn('[market] MARKET_FAKE=1: STOCKHISTORY and STOCKQUOTE return generated data, not real prices.')
  try {
    return await loadMarketProvider({ name: fake ? 'fake' : process.env.MARKET_PROVIDER, apiKey: process.env.MARKET_API_KEY, allowFake: fake })
  } catch (error) {
    console.warn('[market]', error instanceof Error ? error.message : error)
    return loadMarketProvider({ name: 'none' })
  }
}

/** @param {Response} res @param {number} status @param {unknown} body */
function sendJson(res, status, body) {
  res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' })
  res.end(JSON.stringify(body))
}

/** @param {Response} res @param {keyof typeof ERROR_STATUS | 'forbidden'} code @param {string} message */
function sendError(res, code, message) {
  sendJson(res, code === 'forbidden' ? 403 : ERROR_STATUS[code], { ok: false, error: { code, message } })
}

/**
 * What a failed provider call tells the browser: a provider's deliberate MarketError as it is,
 * anything else as a generic `upstream` error.
 * @param {unknown} error @returns {{ code: keyof typeof ERROR_STATUS, message: string }}
 */
function describeFailure(error) {
  // By shape, not instanceof: the dev server's config bundle has its own copy of provider.mjs.
  const code = /** @type {{ code?: unknown }} */ (error)?.code
  if (typeof code === 'string' && Object.hasOwn(ERROR_STATUS, code) && error instanceof Error) return { code: /** @type {keyof typeof ERROR_STATUS} */ (code), message: error.message }
  // Raw provider errors can carry URLs with keys in them: log the class of problem, show a generic message.
  console.warn('[market] provider error:', error instanceof Error ? error.name : typeof error)
  return { code: 'upstream', message: 'The market-data provider could not answer.' }
}

/** @param {Response} res @param {unknown} error */
function sendFailure(res, error) {
  const { code, message } = describeFailure(error)
  sendError(res, code, message)
}

/** @param {Request} req @returns {Promise<string>} */
function readBody(req) {
  return new Promise((resolve, reject) => {
    let size = 0
    /** @type {Buffer[]} */
    const chunks = []
    req.on('data', (chunk) => {
      size += chunk.length
      if (size > MAX_MARKET_BODY_BYTES) {
        // Stop keeping it, but read to the end so the 413 reaches the client.
        reject(Object.assign(new Error('Request too large.'), { status: 413 }))
        chunks.length = 0
        // Far too large to be the app: stop reading.
        if (size > 64 * MAX_MARKET_BODY_BYTES) req.destroy()
      } else chunks.push(chunk)
    })
    req.on('end', () => (size > MAX_MARKET_BODY_BYTES ? undefined : resolve(Buffer.concat(chunks).toString('utf8'))))
    req.on('error', reject)
  })
}

/** @param {MarketProxyOptions} options */
export function createMarketProxy(options) {
  const now = options.now ?? Date.now
  const ratePerMinute = options.ratePerMinute ?? (Number(process.env.MARKET_RATE_LIMIT) || 60)
  const ttl = { quote: options.quoteTtlMs ?? 60_000, history: options.historyTtlMs ?? 600_000 }
  /** @type {Map<string, { at: number, data: unknown }>} */
  const cache = new Map()
  /** @type {Map<string, Promise<unknown>>} */
  const inFlight = new Map()
  /** Start times of provider calls in the last minute. @type {number[]} */
  let recent = []
  let upstreamCalls = 0

  /**
   * One answer per distinct request: from the cache, from a call already on its way, or
   * from a new provider call if the rate limit allows one.
   * @param {'quote' | 'history' | 'fx' | 'profile' | 'search'} kind @param {string} key the request as `[kind, ...provider arguments]` JSON
   */
  const answer = (kind, key) => {
    const cached = cache.get(key)
    // A latest exchange rate goes stale like a quote; a rate for a given day like history.
    const life = kind === 'fx' ? (JSON.parse(key)[3] ? ttl.history : ttl.quote) : kind === 'profile' ? ttl.quote : kind === 'search' ? ttl.history : ttl[kind]
    if (cached && now() - cached.at < life) return Promise.resolve(cached.data)
    const pending = inFlight.get(key)
    if (pending) return pending
    const t = now()
    recent = recent.filter((at) => t - at < 60_000)
    if (recent.length >= ratePerMinute) return Promise.reject(new MarketError('rate-limited', 'Too many market-data requests; try again in a minute.'))
    recent.push(t)
    upstreamCalls++
    const promise = (async () => {
      try {
        const data = await (async () => {
          const provider = await options.provider
          const args = JSON.parse(key).slice(1)
          if (kind === 'fx') {
            if (typeof provider.fx !== 'function') throw new MarketError('not-configured', `The market-data provider "${provider.name}" has no exchange rates — see docs/market-data.md`)
            return provider.fx(args[0], args[1], args[2])
          }
          if (kind === 'profile' || kind === 'search') {
            if (typeof provider[kind] !== 'function') throw new MarketError('not-configured', `The market-data provider "${provider.name}" has no ${kind === 'profile' ? 'stock profiles' : 'symbol search'} — see docs/market-data.md`)
            return kind === 'profile' ? provider.profile?.(args[0]) : provider.search?.(args[0])
          }
          return kind === 'quote' ? provider.quote(args[0]) : provider.history(args[0], args[1], args[2], args[3])
        })()
        cache.set(key, { at: now(), data })
        if (cache.size > MAX_CACHE_ENTRIES) cache.delete(/** @type {string} */ (cache.keys().next().value))
        return data
      } finally {
        inFlight.delete(key)
      }
    })()
    inFlight.set(key, promise)
    return promise
  }

  /**
   * @param {Request} req
   * @param {Response} res
   * @returns {Promise<boolean>} whether the request was for this API
   */
  async function handle(req, res) {
    const url = new URL(req.url ?? '/', 'http://localhost')
    if (!url.pathname.startsWith('/api/market/')) return false
    // Uses the owner's provider key: this machine only, even when the app is shared on the network.
    if (!isLoopbackRequest(req)) {
      sendError(res, 'forbidden', LOCAL_ONLY_MESSAGE)
      return true
    }

    const verdict = checkOrigin({
      method: req.method,
      host: req.headers.host,
      origin: /** @type {string | undefined} */ (req.headers.origin),
      secFetchSite: /** @type {string | undefined} */ (req.headers['sec-fetch-site']),
    }, { port: req.socket.localPort ?? 0, extraHosts: options.extraHosts })
    if (!verdict.ok) {
      sendError(res, 'forbidden', verdict.message ?? 'Forbidden.')
      return true
    }

    if (url.pathname === '/api/market/status' && req.method === 'GET') {
      const provider = await options.provider
      sendJson(res, 200, { provider: provider.name, configured: provider.name !== 'none', ...(provider.name === 'none' ? { message: NOT_CONFIGURED_MESSAGE } : {}) })
      return true
    }
    if ((url.pathname === '/api/market/profile' || url.pathname === '/api/market/search') && req.method === 'GET') {
      await linkedData(url, res)
      return true
    }
    const kind = url.pathname === '/api/market/history' ? 'history' : url.pathname === '/api/market/quote' ? 'quote' : url.pathname === '/api/market/fx' ? 'fx' : null
    if (!kind || req.method !== 'POST') {
      sendJson(res, 404, { ok: false, error: { code: 'not-found', message: 'Not found.' } })
      return true
    }
    if (!String(req.headers['content-type'] ?? '').startsWith('application/json')) {
      sendError(res, 'invalid-request', 'Send JSON.')
      return true
    }
    let body
    try {
      body = JSON.parse(await readBody(req))
    } catch (error) {
      const status = /** @type {{ status?: number }} */ (error).status
      if (status === 413) sendJson(res, 413, { ok: false, error: { code: 'invalid-request', message: 'Request too large.' } })
      else sendError(res, 'invalid-request', 'Invalid JSON.')
      return true
    }

    let key
    if (kind === 'history') {
      const checked = validateHistoryRequest(body)
      if (!checked.ok) {
        sendError(res, 'invalid-request', checked.message)
        return true
      }
      const { symbol, start, end, interval } = checked.params
      key = JSON.stringify(['history', symbol, start, end, interval])
    } else if (kind === 'fx') {
      const checked = validateFxRequest(body)
      if (!checked.ok) {
        sendError(res, 'invalid-request', checked.message)
        return true
      }
      key = JSON.stringify(['fx', checked.params.from, checked.params.to, checked.params.date])
    } else {
      const checked = validateQuoteRequest(body)
      if (!checked.ok) {
        sendError(res, 'invalid-request', checked.message)
        return true
      }
      key = JSON.stringify(['quote', checked.params.symbol])
    }

    try {
      sendJson(res, 200, { ok: true, data: await answer(kind, key) })
    } catch (error) {
      sendFailure(res, error)
    }
    return true
  }

  /**
   * The Stocks data type's two GET endpoints (profile, search).
   * @param {URL} url @param {Response} res
   */
  async function linkedData(url, res) {
    if (url.pathname === '/api/market/search') {
      const checked = validateSearchQuery(url.searchParams)
      if (!checked.ok) return sendError(res, 'invalid-request', checked.message)
      try {
        sendJson(res, 200, { ok: true, data: await answer('search', JSON.stringify(['search', checked.params.q])) })
      } catch (error) {
        sendFailure(res, error)
      }
      return
    }
    const checked = validateProfileQuery(url.searchParams)
    if (!checked.ok) return sendError(res, 'invalid-request', checked.message)
    const results = await Promise.all(checked.params.symbols.map(async (symbol) => {
      try {
        return { symbol, ok: true, profile: await answer('profile', JSON.stringify(['profile', symbol])) }
      } catch (error) {
        const code = /** @type {{ code?: unknown }} */ (error)?.code
        // Not configured, rate limit: the whole request fails the same way for every symbol.
        if (code === 'not-configured' || code === 'rate-limited') throw error
        return { symbol, ok: false, error: describeFailure(error) }
      }
    })).catch((error) => {
      sendFailure(res, error)
      return null
    })
    if (results) sendJson(res, 200, { ok: true, data: results })
  }

  return {
    handle,
    /** For tests: how many calls reached the provider. */
    get upstreamCalls() {
      return upstreamCalls
    },
  }
}
