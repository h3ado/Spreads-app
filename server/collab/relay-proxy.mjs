// @ts-check
/**
 * Internet collaboration through a self-hosted relay (server/relay/), reached through this
 * local server rather than straight from the page.
 *
 * Why a proxy and not a wider page CSP: production pages carry `connect-src 'self'` in a
 * <meta> tag as well as a header (server/csp.mjs, vite.config.ts) and the desktop shell adds
 * its own policy beside the server's; policies only ever narrow each other, so allowing a
 * relay origin would mean dropping the meta tag and rewriting the policy per user setting in
 * three places. Proxying keeps the page's policy exactly as it is: the page talks only to its
 * own origin, and the one place that may reach out is this module, which connects only to
 * relays the user entered (validated, stored here) and only for this computer's own page.
 * It forwards frames as they are: they are end-to-end encrypted, so this server sees no more
 * than the relay does (it never logs them or the tokens inside).
 *
 *   GET  /api/collab/relay/settings            { relays: string[] }
 *   POST /api/collab/relay/settings            { add?: url, remove?: url } → { relays }
 *   WS   /api/collab/relay?relay=<url>         a pipe to that relay (one of the saved relays)
 *
 * Every route answers this computer only (a loopback peer): another device in LAN mode cannot
 * use this server to reach out, and cannot change the list. The socket also needs the page
 * token and an allowed Origin, like the collaboration socket (server/collab/index.mjs).
 * Relay addresses: wss/https anywhere; ws/http only to this computer.
 */
import { join } from 'node:path'
import WebSocket from 'ws'
import { readJson, writeJsonAtomic } from './auth.mjs'

export const RELAY_SOCKET_PATH = '/api/collab/relay'
const MAX_RELAYS = 10
const MAX_FRAME = 64 * 1024 * 1024
const HANDSHAKE_MS = 10_000
const LOOPBACK = /^(localhost|127(?:\.\d{1,3}){3}|\[::1\])$/i

/**
 * The same rules as the page (src/collab/relay/link.ts): normalises https→wss, http→ws;
 * ws only for this computer; no credentials, query or fragment. Null when not acceptable.
 * @param {unknown} text
 */
export function validateRelayUrl(text) {
  if (typeof text !== 'string' || text.length > 500) return null
  /** @type {URL} */
  let url
  try {
    url = new URL(text.trim())
  } catch {
    return null
  }
  const scheme = url.protocol === 'https:' || url.protocol === 'wss:' ? 'wss:' : url.protocol === 'http:' || url.protocol === 'ws:' ? 'ws:' : null
  if (!scheme) return null
  if (scheme === 'ws:' && !LOOPBACK.test(url.hostname)) return null
  if (url.username || url.password || url.search || url.hash || !url.hostname) return null
  return `${scheme}//${url.host}${url.pathname.replace(/\/+$/, '')}`
}

/** The relays this computer's user entered, in COLLAB_DATA_DIR/relay-settings.json. */
export class RelaySettings {
  /** @param {string} dataDir */
  constructor(dataDir) {
    this.path = join(dataDir, 'relay-settings.json')
  }

  /** @returns {string[]} */
  list() {
    const data = /** @type {{ relays?: unknown } | null} */ (readJson(this.path, null))
    const relays = data && Array.isArray(data.relays) ? data.relays : []
    return relays.map(validateRelayUrl).filter((url) => url !== null)
  }

  /** @param {string} url */
  has(url) {
    return this.list().includes(url)
  }

  /** @param {{ add?: unknown, remove?: unknown }} change */
  update(change) {
    let relays = this.list()
    if (change.remove !== undefined) {
      const url = validateRelayUrl(change.remove)
      relays = relays.filter((r) => r !== url)
    }
    if (change.add !== undefined) {
      const url = validateRelayUrl(change.add)
      if (!url) throw Object.assign(new Error('A relay address starts with wss:// or https:// (ws:// or http:// only for this computer), with no user name, password, query or #fragment.'), { status: 400 })
      // The newest first: it is the one Share… uses.
      relays = [url, ...relays.filter((r) => r !== url)].slice(0, MAX_RELAYS)
    }
    writeJsonAtomic(this.path, { relays })
    return relays
  }
}

/** A close code that may be passed on (WebSocket forbids sending 1005/1006/1015). @param {number} code */
const passable = (code) => code === 1000 || code === 1001 || (code >= 4000 && code < 5000)

/**
 * @param {{ dataDir: string, log?: (line: string) => void }} options
 */
export function createRelayProxy(options) {
  const settings = new RelaySettings(options.dataDir)
  const log = options.log ?? ((line) => console.log(line))
  /** @type {Set<WebSocket>} */
  const upstreams = new Set()

  /**
   * REST under /api/collab/relay/…; `parts` are the path segments after "relay".
   * @param {import('node:http').IncomingMessage} req @param {string} method @param {string[]} parts @param {boolean} local
   * @param {(req: import('node:http').IncomingMessage, limit: number) => Promise<unknown>} readBody
   * @returns {Promise<{ status: number, body: unknown }>}
   */
  async function route(req, method, parts, local, readBody) {
    if (!local) return { status: 403, body: { error: 'Internet collaboration is set up only on the computer running the app.' } }
    if (parts[0] === 'settings' && parts.length === 1) {
      if (method === 'GET') return { status: 200, body: { relays: settings.list() } }
      if (method === 'POST') {
        const body = /** @type {Record<string, unknown>} */ (await readBody(req, 4 * 1024))
        try {
          return { status: 200, body: { relays: settings.update({ add: body.add, remove: body.remove }) } }
        } catch (error) {
          return { status: /** @type {{ status?: number }} */ (error).status ?? 500, body: { error: error instanceof Error ? error.message : 'Failed.' } }
        }
      }
    }
    return { status: 404, body: { error: 'Not found.' } }
  }

  /**
   * A WebSocket upgrade for /api/collab/relay (already checked for Origin, page token and a
   * loopback peer by the caller). Connects to the relay first; the page's socket opens only
   * when the relay answered, so "open" means "the relay is reachable".
   * @param {import('node:http').IncomingMessage} req @param {import('node:stream').Duplex} socket @param {Buffer} head
   * @param {import('ws').WebSocketServer} wss
   */
  function upgrade(req, socket, head, wss) {
    const refuse = (/** @type {number} */ status, /** @type {string} */ text) => {
      socket.write(`HTTP/1.1 ${status} ${text}\r\nConnection: close\r\nContent-Length: 0\r\n\r\n`)
      socket.destroy()
    }
    const target = validateRelayUrl(new URL(req.url ?? '/', 'http://localhost').searchParams.get('relay'))
    if (!target || !settings.has(target)) return refuse(403, 'Forbidden')
    // No Origin, cookies or other headers from the page go to the relay.
    const upstream = new WebSocket(target, { perMessageDeflate: false, maxPayload: MAX_FRAME, handshakeTimeout: HANDSHAKE_MS, followRedirects: false })
    upstreams.add(upstream)
    let piped = false
    const fail = () => {
      upstreams.delete(upstream)
      if (!piped) refuse(502, 'Bad Gateway')
    }
    upstream.once('error', fail)
    upstream.once('unexpected-response', () => {
      upstream.terminate()
      fail()
    })
    socket.once('close', () => {
      if (!piped) upstream.terminate()
    })
    upstream.once('open', () => {
      piped = true
      wss.handleUpgrade(req, socket, head, (page) => {
        page.on('message', (data, isBinary) => {
          if (upstream.readyState === WebSocket.OPEN) upstream.send(data, { binary: isBinary })
        })
        upstream.on('message', (data, isBinary) => {
          if (page.readyState === WebSocket.OPEN) page.send(data, { binary: isBinary })
        })
        upstream.on('close', (code, reason) => {
          upstreams.delete(upstream)
          if (page.readyState === WebSocket.OPEN || page.readyState === WebSocket.CONNECTING) page.close(passable(code) ? code : 1011, passable(code) ? reason : undefined)
        })
        upstream.on('error', () => page.terminate())
        page.on('close', (code) => {
          if (upstream.readyState === WebSocket.OPEN) upstream.close(passable(code) ? code : 1000)
          else upstream.terminate()
        })
        page.on('error', () => upstream.terminate())
      })
    })
    log(`[collab] relay connection opened to ${new URL(target).host}`)
  }

  return {
    route,
    upgrade,
    settings,
    /** Whether a pipe to an internet relay is open (Settings › API keys refuses to save then). */
    active: () => upstreams.size > 0,
    close() {
      for (const upstream of upstreams) upstream.terminate()
      upstreams.clear()
    },
  }
}
