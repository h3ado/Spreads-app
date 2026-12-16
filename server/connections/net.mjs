// @ts-check
/**
 * Fetching a URL for a data connection without letting the workbook reach places
 * it should not (server-side request forgery):
 *
 * - http and https only, no user:password@ in the URL (credentials belong in
 *   `.env.local`, see docs/data-connections.md);
 * - the host name is resolved here and every address checked: loopback, private,
 *   link-local, carrier-grade NAT, multicast and other reserved ranges are refused
 *   unless CONN_ALLOW_PRIVATE=1;
 * - the connection goes to the address that was checked (the socket's lookup is
 *   pinned to it), so DNS cannot answer differently a moment later;
 * - redirects are followed by hand, at most 5, each one checked the same way;
 *   secret headers are dropped when a redirect leaves the original origin;
 * - an overall timeout, and a cap on the bytes read (after decompression).
 */
import { promises as dns } from 'node:dns'
import http from 'node:http'
import https from 'node:https'
import { isIP } from 'node:net'
import zlib from 'node:zlib'
import { ConnectionError } from './errors.mjs'

export const MAX_REDIRECTS = 5

/** @param {string} ip @returns {number[] | null} */
function v4Parts(ip) {
  const parts = ip.split('.').map(Number)
  return parts.length === 4 && parts.every((n) => Number.isInteger(n) && n >= 0 && n <= 255) ? parts : null
}

/** @param {number[]} p */
function privateV4([a, b, c]) {
  return a === 0 // "this" network
    || a === 10
    || a === 127
    || (a === 100 && b >= 64 && b <= 127) // carrier-grade NAT
    || (a === 169 && b === 254) // link-local (cloud metadata lives here)
    || (a === 172 && b >= 16 && b <= 31)
    || (a === 192 && b === 168)
    || (a === 192 && b === 0 && c === 0) // IETF protocol assignments
    || (a === 192 && b === 0 && c === 2) // documentation
    || (a === 192 && b === 88 && c === 99) // 6to4 relay anycast (deprecated)
    || (a === 198 && (b === 18 || b === 19)) // benchmarking
    || (a === 198 && b === 51 && c === 100)
    || (a === 203 && b === 0 && c === 113)
    || a >= 224 // multicast, reserved, broadcast
}

/** Expands an IPv6 address into eight 16-bit groups. @param {string} ip @returns {number[] | null} */
function v6Groups(ip) {
  let text = ip.toLowerCase().replace(/^\[|\]$/g, '').replace(/%.*$/, '')
  // A trailing dotted IPv4 part (::ffff:1.2.3.4) becomes two groups.
  const dotted = /^(.*:)(\d+\.\d+\.\d+\.\d+)$/.exec(text)
  if (dotted) {
    const p = v4Parts(dotted[2])
    if (!p) return null
    text = `${dotted[1]}${((p[0] << 8) | p[1]).toString(16)}:${((p[2] << 8) | p[3]).toString(16)}`
  }
  const halves = text.split('::')
  if (halves.length > 2) return null
  const head = halves[0] ? halves[0].split(':') : []
  const tail = halves.length === 2 && halves[1] ? halves[1].split(':') : []
  const missing = 8 - head.length - tail.length
  if (halves.length === 1 ? missing !== 0 : missing < 0) return null
  const groups = [...head, ...Array(halves.length === 2 ? missing : 0).fill('0'), ...tail].map((g) => Number.parseInt(g, 16))
  return groups.length === 8 && groups.every((g) => Number.isInteger(g) && g >= 0 && g <= 0xffff) ? groups : null
}

/**
 * Whether an address is one a connection may not reach by default.
 * Unknown or malformed addresses count as private.
 * @param {string} ip
 */
export function isPrivateAddress(ip) {
  const kind = isIP(ip.replace(/^\[|\]$/g, ''))
  if (kind === 4) {
    const parts = v4Parts(ip)
    return !parts || privateV4(parts)
  }
  if (kind !== 6) return true
  const g = v6Groups(ip)
  if (!g) return true
  const embedded = (/** @type {number} */ hi, /** @type {number} */ lo) => privateV4([hi >> 8, hi & 0xff, lo >> 8, lo & 0xff])
  if (g.every((x) => x === 0)) return true // ::
  if (g.slice(0, 7).every((x) => x === 0) && g[7] === 1) return true // ::1
  if (g.slice(0, 5).every((x) => x === 0) && g[5] === 0xffff) return embedded(g[6], g[7]) // ::ffff:a.b.c.d
  if (g.slice(0, 4).every((x) => x === 0) && g[4] === 0xffff && g[5] === 0) return true // ::ffff:0:a.b.c.d (SIIT translated)
  if (g.slice(0, 6).every((x) => x === 0)) return true // ::a.b.c.d (deprecated compatible form)
  if (g[0] === 0x64 && g[1] === 0xff9b && g.slice(2, 6).every((x) => x === 0)) return embedded(g[6], g[7]) // NAT64 (well-known prefix)
  if (g[0] === 0x64 && g[1] === 0xff9b) return true // 64:ff9b:1::/48 local-use NAT64: where it leads is the network's choice
  if (g[0] === 0x2001 && g[1] === 0) return true // Teredo: the IPv4 address inside is obfuscated and tunnelled
  if (g[0] === 0x2002) return embedded(g[1], g[2]) // 6to4
  if ((g[0] & 0xfe00) === 0xfc00) return true // unique local
  if ((g[0] & 0xffc0) === 0xfe80) return true // link-local
  if ((g[0] & 0xffc0) === 0xfec0) return true // site-local
  if ((g[0] & 0xff00) === 0xff00) return true // multicast
  if (g[0] === 0x2001 && g[1] === 0x0db8) return true // documentation
  if (g[0] === 0x0100 && g[1] === 0 && g[2] === 0 && g[3] === 0) return true // discard
  return false
}

/**
 * Checks a URL's form (scheme, no credentials). Throws a ConnectionError.
 * @param {string | URL} input
 * @returns {URL}
 */
export function checkUrl(input) {
  let url
  try {
    url = new URL(String(input))
  } catch {
    throw new ConnectionError('invalid-request', 'That is not a valid URL.')
  }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') throw new ConnectionError('blocked', `Only http and https URLs can be fetched (not ${url.protocol.replace(/:$/, '')}).`)
  if (url.username || url.password) throw new ConnectionError('invalid-request', 'Put credentials in .env.local as a connection source, not in the URL (see docs/data-connections.md).')
  if (!url.hostname) throw new ConnectionError('invalid-request', 'The URL has no host.')
  return url
}

/**
 * @typedef {(hostname: string) => Promise<Array<{ address: string, family: number }>>} Resolver
 * @typedef {{
 *   method?: 'GET' | 'POST',
 *   headers?: Record<string, string>,
 *   body?: string,
 *   secretHeaders?: string[],
 *   allowPrivate?: boolean,
 *   timeoutMs?: number,
 *   maxBytes?: number,
 *   maxRedirects?: number,
 *   resolve?: Resolver,
 *   isBlocked?: (address: string, hostname: string) => boolean,
 *   allowUrl?: (url: URL) => boolean,
 *   signal?: AbortSignal,
 * }} FetchOptions
 * @typedef {{ url: URL, status: number, contentType: string, body: AsyncIterable<Uint8Array>, redirects: number }} FetchResult
 */

/** @type {Resolver} */
const systemResolve = async (hostname) => dns.lookup(hostname, { all: true, verbatim: true })

/**
 * Resolves a host and checks its addresses.
 * @param {string} hostname @param {{ allowPrivate?: boolean, resolve?: Resolver, isBlocked?: (address: string, hostname: string) => boolean }} options
 * @returns {Promise<{ address: string, family: number }>}
 */
export async function resolveChecked(hostname, options) {
  const host = hostname.replace(/^\[|\]$/g, '')
  const literal = isIP(host)
  let addresses
  if (literal) addresses = [{ address: host, family: literal }]
  else {
    try {
      addresses = await (options.resolve ?? systemResolve)(host)
    } catch {
      throw new ConnectionError('upstream', `The host "${host}" could not be found.`)
    }
  }
  if (!addresses.length) throw new ConnectionError('upstream', `The host "${host}" could not be found.`)
  // Every address must be allowed: a name that also points inside the network is refused as a whole.
  const blocked = options.isBlocked ?? isPrivateAddress
  if (!options.allowPrivate && addresses.some((entry) => blocked(entry.address, host))) {
    throw new ConnectionError('blocked', `"${host}" is a private, local or reserved address. Connections to the local network are off; set CONN_ALLOW_PRIVATE=1 in .env.local to allow them.`)
  }
  return addresses[0]
}

/**
 * Opens a URL with the checks above and returns the body as a stream of
 * decompressed chunks, capped at `maxBytes`. Non-2xx answers throw.
 * @param {string | URL} input
 * @param {FetchOptions} [options]
 * @returns {Promise<FetchResult>}
 */
export async function guardedFetch(input, options = {}) {
  const maxRedirects = options.maxRedirects ?? MAX_REDIRECTS
  const maxBytes = options.maxBytes ?? 50 * 1024 * 1024
  const timeout = AbortSignal.timeout(options.timeoutMs ?? 30_000)
  const signal = options.signal ? AbortSignal.any([options.signal, timeout]) : timeout
  const first = checkUrl(input)
  // An extra allow-list on top of the checks (market-data providers: their own host only), applied to every redirect too.
  const allowed = (/** @type {URL} */ target) => {
    if (options.allowUrl && !options.allowUrl(target)) throw new ConnectionError('blocked', `"${target.hostname}" is not an allowed host for this request.`)
    return target
  }
  allowed(first)
  let url = first
  let method = options.method ?? 'GET'
  let body = options.body
  let headers = { ...options.headers }
  const secret = new Set((options.secretHeaders ?? []).map((name) => name.toLowerCase()))

  for (let redirects = 0; ; redirects++) {
    const target = await resolveChecked(url.hostname, options)
    const response = await send(url, target, { method, headers, body, signal })
    const status = response.statusCode ?? 0
    const location = response.headers.location
    if (status >= 300 && status < 400 && status !== 304 && location) {
      response.resume()
      if (redirects >= maxRedirects) throw new ConnectionError('upstream', `Too many redirects (more than ${maxRedirects}).`)
      const next = allowed(checkUrl(new URL(location, url)))
      if (next.origin !== first.origin && secret.size) {
        // Credentials for one site never follow a redirect to another.
        headers = Object.fromEntries(Object.entries(headers).filter(([name]) => !secret.has(name.toLowerCase())))
      }
      if (status === 301 || status === 302 || status === 303) {
        if (method === 'POST') {
          method = 'GET'
          body = undefined
        }
      }
      url = next
      continue
    }
    if (status < 200 || status >= 300) {
      response.resume()
      throw Object.assign(new ConnectionError('upstream', `The server answered ${status}${response.statusMessage ? ` ${response.statusMessage}` : ''}.`), { status })
    }
    const length = Number(response.headers['content-length'])
    const encoding = String(response.headers['content-encoding'] ?? '').toLowerCase()
    if (!encoding && Number.isFinite(length) && length > maxBytes) {
      response.destroy()
      throw tooLarge(maxBytes)
    }
    return {
      url,
      status,
      redirects,
      contentType: String(response.headers['content-type'] ?? ''),
      body: capped(decoded(response, encoding), maxBytes, signal),
    }
  }
}

/** @param {number} maxBytes */
const tooLarge = (maxBytes) => new ConnectionError('too-large', `The answer is larger than ${Math.round(maxBytes / 1024 / 1024)} MB (CONN_MAX_BYTES).`)

/**
 * @param {URL} url @param {{ address: string, family: number }} target
 * @param {{ method: string, headers: Record<string, string>, body?: string, signal: AbortSignal }} options
 * @returns {Promise<import('node:http').IncomingMessage>}
 */
function send(url, target, options) {
  return new Promise((resolve, reject) => {
    const client = url.protocol === 'https:' ? https : http
    const req = client.request(url, {
      method: options.method,
      headers: {
        'user-agent': 'SpreadsheetApp-DataConnection/1',
        'accept-encoding': 'gzip, deflate, br',
        ...options.headers,
        ...(options.body !== undefined ? { 'content-length': String(Buffer.byteLength(options.body)) } : {}),
      },
      agent: false,
      signal: options.signal,
      // Connect to the address that was checked, whatever DNS says now.
      lookup: (_hostname, lookupOptions, callback) => {
        if (/** @type {{ all?: boolean }} */ (lookupOptions)?.all) /** @type {(e: null, a: Array<{ address: string, family: number }>) => void} */ (callback)(null, [target])
        else callback(null, target.address, target.family)
      },
    }, resolve)
    req.on('error', (error) => reject(networkError(error, options.signal)))
    if (options.body !== undefined) req.write(options.body)
    req.end()
  })
}

/** @param {unknown} error @param {AbortSignal} signal */
function networkError(error, signal) {
  if (signal.aborted) {
    return signal.reason?.name === 'TimeoutError'
      ? new ConnectionError('timeout', 'The server took too long to answer.')
      : new ConnectionError('upstream', 'The request was cancelled.')
  }
  const code = /** @type {{ code?: string }} */ (error)?.code
  return new ConnectionError('upstream', `Could not reach the server${code ? ` (${code})` : ''}.`)
}

/** @param {import('node:http').IncomingMessage} response @param {string} encoding @returns {import('node:stream').Readable} */
function decoded(response, encoding) {
  if (encoding === 'gzip' || encoding === 'x-gzip') return response.pipe(zlib.createGunzip())
  if (encoding === 'deflate') return response.pipe(zlib.createInflate())
  if (encoding === 'br') return response.pipe(zlib.createBrotliDecompress())
  return response
}

/**
 * @param {import('node:stream').Readable} stream @param {number} maxBytes @param {AbortSignal} signal
 * @returns {AsyncIterable<Uint8Array>}
 */
async function* capped(stream, maxBytes, signal) {
  let total = 0
  const onAbort = () => stream.destroy(networkError(null, signal))
  signal.addEventListener('abort', onAbort, { once: true })
  try {
    for await (const chunk of stream) {
      total += chunk.length
      if (total > maxBytes) throw tooLarge(maxBytes)
      yield chunk
    }
  } catch (error) {
    if (error instanceof ConnectionError) throw error
    throw networkError(error, signal)
  } finally {
    signal.removeEventListener('abort', onAbort)
    stream.destroy()
  }
}

/**
 * The CSV export address of a Google Sheets URL: an edit/view link
 * (`/spreadsheets/d/<id>/edit#gid=<n>`), a published link (`/d/e/<id>/pubhtml`),
 * or an export link already. Other URLs are refused.
 * @param {string} input
 */
export function googleSheetsCsvUrl(input) {
  let url
  try {
    url = new URL(input.trim())
  } catch {
    throw new ConnectionError('invalid-request', 'That is not a valid Google Sheets URL.')
  }
  if (url.protocol !== 'https:' || url.hostname !== 'docs.google.com') throw new ConnectionError('invalid-request', 'A Google Sheets URL starts with https://docs.google.com/spreadsheets/.')
  const gid = /(?:^|[#&?])gid=(\d+)/.exec(url.hash)?.[1] ?? url.searchParams.get('gid') ?? null
  const published = /^\/spreadsheets\/d\/e\/([\w-]+)/.exec(url.pathname)
  if (published) {
    const out = new URL(`https://docs.google.com/spreadsheets/d/e/${published[1]}/pub`)
    out.searchParams.set('output', 'csv')
    if (gid) out.searchParams.set('gid', gid)
    if (url.searchParams.get('single')) out.searchParams.set('single', 'true')
    return out.href
  }
  const id = /^\/spreadsheets\/d\/([\w-]+)/.exec(url.pathname)?.[1]
  if (!id) throw new ConnectionError('invalid-request', 'That Google Sheets URL has no spreadsheet id (/spreadsheets/d/<id>/).')
  const out = new URL(`https://docs.google.com/spreadsheets/d/${id}/export`)
  out.searchParams.set('format', 'csv')
  if (gid) out.searchParams.set('gid', gid)
  return out.href
}
