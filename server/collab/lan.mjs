// @ts-check
/**
 * Collaboration across the local network: opt-in, off by default.
 *
 * Two switches must both be on, so neither a stray setting nor a web page can open
 * the app to the network:
 *   1. `COLLAB_LAN=1` in `.env.local` (or the environment), and
 *   2. the server started for it: `npm run dev:lan` (Vite `--mode lan`) or
 *      `npm run serve:lan` (`node server/index.mjs --lan`).
 * There is no API or UI switch; the app only reports the state.
 *
 * When on, the server listens on 127.0.0.1 (for this Mac) and on one private
 * address (default: the Mac's primary private IPv4, `COLLAB_BIND` to choose).
 * Public addresses are refused; 0.0.0.0 only when `COLLAB_BIND=0.0.0.0` says so.
 *
 * Access from another device (any non-loopback connection):
 *   - Host and Origin must name an allowed host (`COLLAB_ALLOWED_HOSTS`, default:
 *     the bound address, the Mac's `.local` name, localhost).
 *   - The page and its files load only with a "LAN pass": a cookie the server sets
 *     when the visitor arrives with a valid share link (the link is the
 *     invitation). `COLLAB_LAN_OPEN=1` lets anyone on the network load the page;
 *     the API still needs a session and access to each workbook.
 *   - Guest and account creation need a pass from a link that allows guests.
 *   - Sign-in, guest creation and link redemption are rate limited per address.
 *   - The AI, market data, data connections and the script network switch stay
 *     on this machine (server/local-only.mjs).
 */
import { createHash, randomBytes } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { hostname as osHostname, networkInterfaces } from 'node:os'
import { resolve } from 'node:path'
import { isLoopbackAddress } from '../local-only.mjs'
import { readJson, writeJsonAtomic } from './auth.mjs'

export const LAN_PASS_COOKIE = 'sa_lan'
export const LAN_PASS_DAYS = 30

/** @param {string} ip @returns {number[] | null} */
function octets(ip) {
  const match = /^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/.exec(ip)
  if (!match) return null
  const parts = match.slice(1).map(Number)
  return parts.every((part) => part <= 255) ? parts : null
}

/** RFC 1918 private ranges and IPv4 link-local (169.254/16). @param {string} ip */
export function isPrivateIPv4(ip) {
  const o = octets(ip)
  if (!o) return false
  return o[0] === 10 || (o[0] === 172 && o[1] >= 16 && o[1] <= 31) || (o[0] === 192 && o[1] === 168) || (o[0] === 169 && o[1] === 254)
}

/**
 * What a bind address is: loopback, private, any (0.0.0.0), public or invalid.
 * Only IPv4 literals are accepted (an interface name or a host name is not).
 * @param {string} address
 * @returns {'loopback' | 'private' | 'any' | 'public' | 'invalid'}
 */
export function classifyAddress(address) {
  if (address === '0.0.0.0') return 'any'
  if (!octets(address)) return 'invalid'
  if (isLoopbackAddress(address)) return 'loopback'
  if (isPrivateIPv4(address)) return 'private'
  return 'public'
}

/**
 * @typedef {Record<string, Array<{ address: string, family: string | number, internal: boolean }> | undefined>} Interfaces
 */

/** Private IPv4 addresses of this machine's interfaces, primary first (en0, en1, then the rest). @param {Interfaces} [interfaces] */
export function privateAddresses(interfaces = networkInterfaces()) {
  const names = Object.keys(interfaces).sort((a, b) => rank(a) - rank(b) || a.localeCompare(b))
  /** @type {string[]} */
  const out = []
  for (const name of names) {
    for (const info of interfaces[name] ?? []) {
      const v4 = info.family === 'IPv4' || info.family === 4
      if (v4 && !info.internal && isPrivateIPv4(info.address) && !info.address.startsWith('169.254.') && !out.includes(info.address)) out.push(info.address)
    }
  }
  return out
}

/** Wi-Fi/Ethernet first on a Mac (en0, en1…), virtual and VPN interfaces last. @param {string} name */
function rank(name) {
  if (/^en\d+$/.test(name)) return Number(name.slice(2))
  if (/^(eth|wlan)\d+$/.test(name)) return 50
  if (/^(utun|bridge|vmnet|vboxnet|docker|llw|awdl|anpi|ap)\d*/.test(name)) return 1000
  return 500
}

/** The Mac's Bonjour name (`name.local`), lower case, from the host name. @param {string} [name] */
export function localHostName(name = osHostname()) {
  const base = name.split('.')[0].trim().toLowerCase().replace(/[^a-z0-9-]/g, '-').replace(/^-+|-+$/g, '')
  return base ? `${base}.local` : null
}

export class LanConfigError extends Error {}

/**
 * @typedef {{
 *   enabled: true,
 *   bind: string,
 *   listen: string[],
 *   allowedHosts: string[],
 *   open: boolean,
 *   tls: { cert: string, key: string } | null,
 *   hostName: string | null,
 *   addresses: string[],
 * }} LanOn
 * @typedef {{ enabled: false, reason: string }} LanOff
 * @typedef {LanOn | LanOff} LanSettings
 */

const list = (/** @type {string | undefined} */ value) => (value ?? '').split(',').map((item) => item.trim().toLowerCase()).filter(Boolean)

/**
 * Reads the LAN settings. Nothing is enabled unless both `env.COLLAB_LAN === '1'`
 * and `run` (the server was started with `dev:lan` / `serve:lan`).
 *
 * @param {{ env?: Record<string, string | undefined>, run?: boolean, interfaces?: Interfaces, hostname?: string, root?: string }} [input]
 * @returns {LanSettings}
 * @throws {LanConfigError} when LAN mode is asked for but the settings are unsafe or unusable
 */
export function lanSettings(input = {}) {
  const env = input.env ?? process.env
  const flag = env.COLLAB_LAN === '1'
  if (!input.run) return { enabled: false, reason: flag ? 'COLLAB_LAN=1 is set, but LAN mode starts only with `npm run dev:lan` or `npm run serve:lan`.' : 'off' }
  if (!flag) return { enabled: false, reason: 'Started for the network, but COLLAB_LAN=1 is not set in .env.local: staying on this Mac only.' }
  if (env.COLLAB === 'off') return { enabled: false, reason: 'COLLAB=off: collaboration is disabled, so there is nothing to share on the network.' }
  const addresses = privateAddresses(input.interfaces)
  const wanted = (env.COLLAB_BIND ?? '').trim()
  let bind
  if (wanted) {
    const kind = classifyAddress(wanted)
    if (kind === 'invalid') throw new LanConfigError(`COLLAB_BIND=${wanted} is not an IPv4 address.`)
    if (kind === 'public') throw new LanConfigError(`COLLAB_BIND=${wanted} is a public address. LAN mode binds only to private addresses (10.x, 172.16–31.x, 192.168.x).`)
    if (kind === 'loopback') throw new LanConfigError(`COLLAB_BIND=${wanted} is a loopback address; other devices could not connect. Leave COLLAB_LAN unset to stay on this Mac.`)
    bind = wanted
  } else {
    const primary = addresses[0]
    if (!primary) throw new LanConfigError('No private network address found (is Wi-Fi or Ethernet connected?). Set COLLAB_BIND to the address to use.')
    bind = primary
  }
  const hostName = localHostName(input.hostname)
  const configured = list(env.COLLAB_ALLOWED_HOSTS)
  const defaults = [...(bind === '0.0.0.0' ? addresses : [bind]), ...(hostName ? [hostName] : []), 'localhost']
  const allowedHosts = [...new Set(configured.length ? [...configured, 'localhost'] : defaults)]
  const cert = env.COLLAB_TLS_CERT?.trim()
  const key = env.COLLAB_TLS_KEY?.trim()
  if (!!cert !== !!key) throw new LanConfigError('HTTPS needs both COLLAB_TLS_CERT and COLLAB_TLS_KEY.')
  const tls = cert && key ? { cert: resolve(input.root ?? '.', cert), key: resolve(input.root ?? '.', key) } : null
  return {
    enabled: true,
    bind,
    // 0.0.0.0 already covers loopback; otherwise this Mac keeps using localhost and the network gets one address.
    listen: bind === '0.0.0.0' ? ['0.0.0.0'] : ['127.0.0.1', bind],
    allowedHosts,
    open: env.COLLAB_LAN_OPEN === '1',
    tls,
    hostName,
    addresses: bind === '0.0.0.0' ? addresses : [bind],
  }
}

/** Reads the certificate and key files named in the settings. @param {{ cert: string, key: string }} tls */
export function readTls(tls) {
  return { cert: readFileSync(tls.cert), key: readFileSync(tls.key) }
}

/** The addresses to give other devices. @param {LanOn} settings @param {number} port */
export function lanUrls(settings, port) {
  const scheme = settings.tls ? 'https' : 'http'
  const hosts = [...settings.addresses, ...(settings.hostName && settings.allowedHosts.includes(settings.hostName) ? [settings.hostName] : [])]
  return hosts.map((host) => `${scheme}://${host}:${port}/`)
}

/** The listen addresses: 127.0.0.1 only unless LAN mode is on. @param {LanSettings} settings */
export function listenAddresses(settings) {
  return settings.enabled ? settings.listen : ['127.0.0.1']
}

/** Console lines printed at start-up. @param {LanSettings} settings @param {number} port */
export function lanBanner(settings, port) {
  if (!settings.enabled) return settings.reason === 'off' ? [] : [`[collab] ${settings.reason}`]
  const lines = [
    `[collab] Network access is ON${settings.open ? ' (open: anyone on the network can load the page)' : ' (invitation only: share links)'}.`,
    '[collab] Other devices on your network can use:',
    ...lanUrls(settings, port).map((url) => `           ${url}`),
    '[collab] AI, market data, data connections and script network access stay on this Mac.',
  ]
  if (!settings.tls) lines.push('[collab] Plain HTTP: anyone on this network can watch the traffic. Use only on a network you trust, or set COLLAB_TLS_CERT/COLLAB_TLS_KEY.')
  if (settings.bind === '0.0.0.0') lines.push('[collab] COLLAB_BIND=0.0.0.0: listening on every interface, including VPNs and any public one.')
  lines.push('[collab] To turn it off: stop this server and start it with `npm run dev` / `npm run serve`.')
  return lines
}

/** A fixed-window counter per key (a client address). */
export class RateLimiter {
  /** @param {{ limit: number, windowMs: number, now?: () => number }} options */
  constructor(options) {
    this.limit = options.limit
    this.windowMs = options.windowMs
    this.now = options.now ?? Date.now
    /** @type {Map<string, { start: number, count: number }>} */
    this.windows = new Map()
  }

  /** Counts one attempt. @param {string} key @returns {{ ok: true } | { ok: false, retryAfter: number }} */
  hit(key) {
    const now = this.now()
    let window = this.windows.get(key)
    if (!window || now - window.start >= this.windowMs) {
      window = { start: now, count: 0 }
      this.windows.set(key, window)
      if (this.windows.size > 10_000) for (const [k, w] of this.windows) if (now - w.start >= this.windowMs) this.windows.delete(k)
    }
    window.count++
    if (window.count > this.limit) return { ok: false, retryAfter: Math.max(1, Math.ceil((window.start + this.windowMs - now) / 1000)) }
    return { ok: true }
  }
}

const hash = (/** @type {string} */ token) => createHash('sha256').update(token).digest('base64url')

/**
 * @typedef {{ hash: string, docId: string, linkId: string, guests: boolean, created: number, expires: number }} LanPass
 */

/**
 * LAN passes: what a device gets for arriving with a valid share link. Only the
 * SHA-256 of each pass token is stored (`<data dir>/lan-passes.json`). A pass is
 * valid while it has not expired and the link it came from is still active.
 */
export class LanPasses {
  /** @param {string} dataDir */
  constructor(dataDir) {
    this.path = `${dataDir}/lan-passes.json`
    const now = Date.now()
    /** @type {LanPass[]} */
    const stored = readJson(this.path, { passes: [] }).passes
    /** @type {Map<string, LanPass>} */
    this.passes = new Map((Array.isArray(stored) ? stored : []).filter((pass) => pass && pass.expires > now).map((pass) => [pass.hash, pass]))
  }

  save() {
    writeJsonAtomic(this.path, { passes: [...this.passes.values()] })
  }

  /** @param {{ docId: string, linkId: string, guests: boolean }} from @returns {string} the token for the cookie */
  issue(from) {
    const token = randomBytes(32).toString('base64url')
    const now = Date.now()
    this.passes.set(hash(token), { hash: hash(token), docId: from.docId, linkId: from.linkId, guests: from.guests, created: now, expires: now + LAN_PASS_DAYS * 24 * 3600 * 1000 })
    this.save()
    return token
  }

  /**
   * The pass for a cookie token, if it is still good.
   * @param {string | null} token
   * @param {(docId: string, linkId: string) => boolean} linkActive
   * @returns {LanPass | null}
   */
  check(token, linkActive) {
    if (!token) return null
    const pass = this.passes.get(hash(token))
    if (!pass) return null
    if (pass.expires <= Date.now() || !linkActive(pass.docId, pass.linkId)) return null
    return pass
  }

  /** @param {string} passHash */
  revoke(passHash) {
    if (this.passes.delete(passHash)) this.save()
  }

  /** The stored hash of a token. @param {string} token */
  static hashOf(token) {
    return hash(token)
  }
}

/** @param {string | undefined} header */
export function readLanPassCookie(header) {
  if (!header) return null
  for (const part of header.split(';')) {
    const [name, ...rest] = part.trim().split('=')
    if (name === LAN_PASS_COOKIE) {
      const value = rest.join('=')
      return /^[A-Za-z0-9_-]{20,200}$/.test(value) ? value : null
    }
  }
  return null
}

/**
 * The pass cookie: HttpOnly, SameSite=Strict, for the whole site (it gates the page
 * and its files). `Secure` only over HTTPS: a browser drops Secure cookies set over
 * plain HTTP on a LAN address.
 * @param {string} token @param {{ secure?: boolean, maxAgeSeconds?: number }} [options]
 */
export function lanPassCookie(token, options = {}) {
  const maxAge = options.maxAgeSeconds ?? LAN_PASS_DAYS * 24 * 3600
  return `${LAN_PASS_COOKIE}=${token}; Path=/; HttpOnly; SameSite=Strict; Max-Age=${maxAge}${options.secure ? '; Secure' : ''}`
}

/**
 * The page a visitor from the network sees without a pass. It reads the share
 * token from the URL fragment (never sent to a server by the browser), exchanges
 * it for a pass and reloads into the app, which then follows the link as usual.
 */
export const GATE_PAGE = `<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="referrer" content="no-referrer"><title>Spreadsheet – invitation needed</title>
<style>body{font:15px/1.5 system-ui,sans-serif;max-width:32rem;margin:15vh auto;padding:0 1rem;color:#222}h1{font-size:1.3rem}#msg{color:#555}</style>
</head><body><h1>Shared spreadsheet</h1><p id="msg">Checking your invitation…</p>
<script>
(function () {
  var msg = document.getElementById('msg')
  var m = /[#&]share=([A-Za-z0-9_-]{10,100})/.exec(location.hash)
  if (!m) { msg.textContent = 'This spreadsheet is shared by invitation. Open the share link you were sent (it ends in #share=…).'; return }
  var page = /(?:^|;\\s*)sa_page=([A-Za-z0-9_-]+)/.exec(document.cookie)
  fetch('/api/collab/lan/enter', { method: 'POST', credentials: 'same-origin', headers: { 'content-type': 'application/json', 'x-sa-page': page ? page[1] : '' }, body: JSON.stringify({ token: m[1] }) })
    .then(function (res) { return res.json().then(function (body) { return { ok: res.ok, body: body } }) })
    .then(function (r) { if (r.ok) location.reload(); else msg.textContent = (r.body && r.body.error) || 'That share link is not valid.' })
    .catch(function () { msg.textContent = 'The spreadsheet server cannot be reached.' })
})()
</script></body></html>`
