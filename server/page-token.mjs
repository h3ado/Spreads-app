// @ts-check
/**
 * Every /api/* request (REST and the collaboration WebSocket) must prove it comes
 * from the app's own page, not merely from its origin.
 *
 * Why: the script sandbox (src/scripts/script-sandbox.worker.ts) is a worker on the
 * app's own origin. When a workbook's scripts are allowed to use the network it can
 * send same-origin requests that carry the app's cookies and pass the Origin checks,
 * so without this it could call /api/connections/fetch (the owner's secrets),
 * /api/ai/messages (the owner's credits) or /api/collab/* (the owner's session).
 *
 * How (double-submit cookie): the server sets a random value in the `sa_page`
 * cookie (SameSite=Strict, not HttpOnly) with the page; the page reads it from
 * `document.cookie` and sends it back in the `x-sa-page` header (WebSocket: the
 * `page` query parameter, since browsers cannot add headers to one). A request
 * passes only when header and cookie match. Workers have no `document.cookie`
 * (and the dedicated-worker scope has no CookieStore), browsers never show a
 * response's Set-Cookie to scripts, and the page never hands the value to the
 * sandbox, so the sandbox cannot produce the header. Other web sites can neither
 * read nor send it (and are refused by the Origin checks anyway).
 *
 * A page that has no cookie yet (served by the offline cache) asks for one with
 * GET /api/page-token, the one route exempt from the check: it sets the cookie
 * only when there is none, and never returns its value in the body.
 *
 * Clients outside a browser (tests, scripts/ai-smoke.mjs) can set both halves
 * themselves; this is not authentication, only proof of being the page.
 */
import { randomBytes, timingSafeEqual } from 'node:crypto'

export const PAGE_COOKIE = 'sa_page'
export const PAGE_HEADER = 'x-sa-page'
export const PAGE_QUERY = 'page'
export const PAGE_TOKEN_PATH = '/api/page-token'
const TOKEN = /^[A-Za-z0-9_-]{32,128}$/

/** The `sa_page` value from a Cookie header, if well formed. @param {string | undefined} header */
export function readPageCookie(header) {
  if (!header) return null
  for (const part of header.split(';')) {
    const eq = part.indexOf('=')
    if (eq < 0) continue
    if (part.slice(0, eq).trim() !== PAGE_COOKIE) continue
    const value = part.slice(eq + 1).trim()
    return TOKEN.test(value) ? value : null
  }
  return null
}

export function newPageToken() {
  return randomBytes(32).toString('base64url')
}

/** A Set-Cookie value for a new token. @param {string} token @param {{ secure?: boolean }} [options] */
export function pageCookie(token, options = {}) {
  return `${PAGE_COOKIE}=${token}; Path=/; SameSite=Strict${options.secure ? '; Secure' : ''}`
}

/** @param {string} a @param {string} b */
function same(a, b) {
  const x = Buffer.from(a)
  const y = Buffer.from(b)
  return x.length === y.length && timingSafeEqual(x, y)
}

/**
 * Whether a request carries the page's token: the header (or, only for a WebSocket
 * upgrade, the query parameter) equals the cookie.
 * @param {{ url?: string, headers: Record<string, string | string[] | undefined> }} req
 */
export function hasPageToken(req) {
  const cookie = readPageCookie(/** @type {string | undefined} */ (req.headers.cookie))
  if (!cookie) return false
  let sent = req.headers[PAGE_HEADER]
  if (Array.isArray(sent)) sent = sent[0]
  // The query form only for a WebSocket handshake (browsers cannot add headers to one): a token in a
  // REST URL would end up in history, logs and Referer headers.
  if (!sent && isWebSocketUpgrade(req)) {
    try {
      sent = new URL(req.url ?? '/', 'http://localhost').searchParams.get(PAGE_QUERY) ?? undefined
    } catch {
      sent = undefined
    }
  }
  return typeof sent === 'string' && TOKEN.test(sent) && same(sent, cookie)
}

/** Whether a request is a WebSocket handshake. @param {{ headers: Record<string, string | string[] | undefined> }} req */
function isWebSocketUpgrade(req) {
  const upgrade = req.headers.upgrade
  return typeof upgrade === 'string' && upgrade.toLowerCase() === 'websocket'
}

/** Whether the request came over TLS (LAN mode with a certificate): the cookie is then Secure. @param {import('node:http').IncomingMessage} req */
function isEncrypted(req) {
  return !!(/** @type {{ encrypted?: boolean }} */ (req.socket ?? {})).encrypted
}

/** @param {string | undefined} url */
function pathOf(url) {
  try {
    return new URL(url ?? '/', 'http://localhost').pathname
  } catch {
    return ''
  }
}

/** Whether a URL is under /api/. @param {string | undefined} url */
export function isApiPath(url) {
  const path = pathOf(url)
  return path === '/api' || path.startsWith('/api/')
}

/**
 * The guard both servers (server/index.mjs, server/vite-plugin.mjs) run before
 * anything else. Gives a page response a token cookie when the browser has none,
 * answers GET /api/page-token, and refuses /api/* requests without the page's
 * token. Returns true when it answered the request itself.
 * @param {import('node:http').IncomingMessage} req
 * @param {import('node:http').ServerResponse} res
 * @param {{ secure?: boolean }} [options]
 */
export function guardPageToken(req, res, options = {}) {
  const path = pathOf(req.url)
  const hasCookie = !!readPageCookie(/** @type {string | undefined} */ (req.headers.cookie))
  if (path === PAGE_TOKEN_PATH) {
    if (req.method !== 'GET') {
      res.writeHead(405, { allow: 'GET' }).end()
      return true
    }
    /** @type {Record<string, string>} */
    const headers = { 'cache-control': 'no-store' }
    if (!hasCookie) headers['set-cookie'] = pageCookie(newPageToken(), { secure: options.secure ?? isEncrypted(req) })
    res.writeHead(204, headers).end()
    return true
  }
  if (path === '/api' || path.startsWith('/api/')) {
    if (hasPageToken(req)) return false
    res.writeHead(403, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' })
    res.end(JSON.stringify({ error: 'This request did not come from the app\'s page (reload the page if this keeps happening).' }))
    return true
  }
  // Anything else (the page and its files): make sure the browser has a token.
  if (!hasCookie) res.setHeader('set-cookie', pageCookie(newPageToken(), { secure: options.secure ?? isEncrypted(req) }))
  return false
}
