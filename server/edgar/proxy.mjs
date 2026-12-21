// @ts-check
/**
 * The SEC EDGAR endpoints behind Data › Get Data › Company Financials (SEC)… (src/finance/edgar):
 *
 *   GET /api/edgar/status         -> { configured, fake, message? }
 *   GET /api/edgar/search?q=AAPL  -> { ok: true, data: [{ cik, ticker, name }] }  (up to 10)
 *   GET /api/edgar/facts?cik=320193 -> { ok: true, data: { cik, ticker, name, concepts, dropped } }
 *
 * Same rules as the market-data proxy: answers only this machine (a loopback connection, whatever
 * the bind address), Host/Origin checked (`checkOrigin`), the page token checked before this runs
 * (server/page-token.mjs), GET only, parameters validated (server/edgar/validate.mjs). Failures are
 * `{ ok: false, error: { code, message } }` with the matching status; messages are the client's
 * own (scrubbed of SEC_USER_AGENT), never SEC's raw text.
 *
 * `edgarClientFromEnv({ dev })` builds the client from SEC_USER_AGENT; EDGAR_FAKE=1 (development
 * server only) serves a made-up company "FAKE" from server/edgar/fake.mjs instead of the network.
 */
import { ERROR_STATUS, MarketError } from '../market/provider.mjs'
import { isLoopbackRequest, LOCAL_ONLY_MESSAGE } from '../local-only.mjs'
import { checkOrigin } from '../validate.mjs'
import { createEdgarClient } from './client.mjs'
import { checkCik, checkSearchQuery } from './validate.mjs'

/**
 * @typedef {import('node:http').IncomingMessage} Request
 * @typedef {import('node:http').ServerResponse} Response
 * @typedef {import('./client.mjs').EdgarClient} EdgarClient
 */

/**
 * The client the servers use: SEC_USER_AGENT from the environment (after loadServerEnv), or the
 * fake company with EDGAR_FAKE=1 on the development server.
 * @param {{ dev: boolean }} options @returns {Promise<EdgarClient>}
 */
export async function edgarClientFromEnv({ dev }) {
  if (!dev && process.env.EDGAR_FAKE) console.warn('[edgar] EDGAR_FAKE is ignored by the production server.')
  if (dev && process.env.EDGAR_FAKE === '1') {
    console.warn('[edgar] EDGAR_FAKE=1: Company Financials (SEC) answers with a made-up company, not SEC EDGAR.')
    const { fakeEdgarFetch } = await import('./fake.mjs')
    return createEdgarClient({ userAgent: 'SpreadsheetApp-Fake/1.0 fake@localhost.invalid', fetch: fakeEdgarFetch(), fake: true })
  }
  return createEdgarClient({ userAgent: process.env.SEC_USER_AGENT })
}

/** @param {Response} res @param {number} status @param {unknown} body */
function sendJson(res, status, body) {
  res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', 'x-content-type-options': 'nosniff' })
  res.end(JSON.stringify(body))
}

/** @param {Response} res @param {string} code @param {string} message @param {number} [status] */
function sendError(res, code, message, status) {
  sendJson(res, status ?? (code === 'forbidden' ? 403 : ERROR_STATUS[/** @type {keyof typeof ERROR_STATUS} */ (code)] ?? 502), { ok: false, error: { code, message } })
}

/**
 * @param {{ client: EdgarClient | Promise<EdgarClient>, extraHosts?: string[] }} options
 */
export function createEdgarProxy(options) {
  /** @param {Response} res @param {unknown} error @param {EdgarClient} client */
  const sendFailure = (res, error, client) => {
    const code = /** @type {{ code?: unknown }} */ (error)?.code
    if (error instanceof Error && typeof code === 'string' && Object.hasOwn(ERROR_STATUS, code)) {
      sendError(res, code, String(client.scrub(error.message)).slice(0, 400))
      return
    }
    // Anything else (a bug, an unexpected throw) can carry URLs or headers: say nothing specific.
    console.warn('[edgar] unexpected error:', error instanceof Error ? error.name : typeof error)
    sendError(res, 'upstream', 'SEC EDGAR could not be read.')
  }

  /**
   * @param {Request} req @param {Response} res
   * @returns {Promise<boolean>} whether the request was for this API
   */
  async function handle(req, res) {
    const url = new URL(req.url ?? '/', 'http://localhost')
    if (!url.pathname.startsWith('/api/edgar/')) return false
    // Sends the owner's contact details to the SEC: this machine only.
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
    if (req.method !== 'GET') {
      sendError(res, 'invalid-request', 'Use GET.', 405)
      return true
    }
    const client = await options.client
    try {
      if (url.pathname === '/api/edgar/status') {
        sendJson(res, 200, { configured: client.configured, fake: client.fake, ...(client.problem ? { message: client.problem } : {}) })
        return true
      }
      if (url.pathname === '/api/edgar/search') {
        const checked = checkSearchQuery(url.searchParams)
        if (!checked.ok) throw new MarketError('invalid-request', checked.message)
        sendJson(res, 200, { ok: true, data: await client.search(checked.q) })
        return true
      }
      if (url.pathname === '/api/edgar/facts') {
        const checked = checkCik(url.searchParams)
        if (!checked.ok) throw new MarketError('invalid-request', checked.message)
        sendJson(res, 200, { ok: true, data: await client.facts(checked.cik) })
        return true
      }
      sendJson(res, 404, { ok: false, error: { code: 'not-found', message: 'Not found.' } })
    } catch (error) {
      sendFailure(res, error, client)
    }
    return true
  }

  return {
    handle,
    /** Uses another client from now on (Settings › API keys saved a new SEC_USER_AGENT). @param {EdgarClient | Promise<EdgarClient>} client */
    setClient(client) {
      options = { ...options, client }
    },
  }
}
