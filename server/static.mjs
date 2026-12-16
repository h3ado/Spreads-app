// @ts-check
/**
 * How the production server (server/index.mjs) serves the built app from dist/: which file a
 * URL path names, and the headers that go with it. Kept apart so it can be tested without a build.
 */
import { existsSync, statSync } from 'node:fs'
import { extname, join, normalize, sep } from 'node:path'
import { APP_CSP_HEADER, PAGE_HEADERS } from './csp.mjs'
import { sandboxCsp } from './sandbox-csp.mjs'

/** @type {Record<string, string>} */
export const TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json',
  '.wasm': 'application/wasm',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.ico': 'image/x-icon',
  '.woff2': 'font/woff2',
  '.map': 'application/json',
  '.webmanifest': 'application/manifest+json',
}

/** Headers for an /api/ path that no endpoint answered. */
export const API_NOT_FOUND_HEADERS = { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', ...PAGE_HEADERS }

/**
 * Maps a URL path to a file inside `dist` (the app shell for unknown paths), or null when it
 * would leave `dist` (`..`, encoded or not) or cannot be decoded.
 * @param {string} dist absolute path of the build folder @param {string} pathname
 */
export function fileIn(dist, pathname) {
  let decoded
  try {
    decoded = decodeURIComponent(pathname)
  } catch {
    return null
  }
  if (decoded.includes('\0')) return null
  const path = normalize(join(dist, decoded))
  if (path !== dist && !path.startsWith(dist + sep)) return null
  if (existsSync(path) && statSync(path).isFile()) return path
  return join(dist, 'index.html')
}

/**
 * The service worker script's own policy (a worker's CSP comes from its script's response): it
 * runs no other scripts and talks only to this origin.
 */
export const SW_CSP = "default-src 'none'; connect-src 'self'"

/**
 * How long browsers may keep a file:
 * - the service worker script, the page and the manifest: `no-cache` (always revalidated), so an
 *   update is seen at once and an old worker is never kept by the HTTP cache;
 * - content-hashed build files (`assets/name-AbCd1234.js`): a year, `immutable`;
 * - anything else: no header (the browser's heuristics).
 * @param {string} file @param {string} dist
 */
export function cacheControl(file, dist) {
  const rel = file.startsWith(dist) ? file.slice(dist.length).split(sep).join('/').replace(/^\/+/, '') : ''
  if (rel === 'sw.js' || extname(file) === '.html' || extname(file) === '.webmanifest') return 'no-cache'
  if (/^assets\/[^/]+-[A-Za-z0-9_-]{8,}\.[a-z0-9]+$/.test(rel)) return 'public, max-age=31536000, immutable'
  return null
}

/**
 * Response headers for a file: its type, nosniff / framing / referrer rules, and a
 * Content-Security-Policy for pages (APP_CSP plus frame-ancestors), for the script sandbox
 * worker (its own, server/sandbox-csp.mjs) and for the service worker (SW_CSP); `cache-control`
 * when `dist` is given (cacheControl).
 * @param {string} file @param {string | undefined} requestUrl @param {{ local: boolean }} client @param {string} [dist]
 * @returns {Record<string, string>}
 */
export function staticHeaders(file, requestUrl, client, dist) {
  /** @type {Record<string, string>} */
  const headers = { 'content-type': TYPES[extname(file)] ?? 'application/octet-stream', ...PAGE_HEADERS }
  const isServiceWorker = dist !== undefined && file === join(dist, 'sw.js')
  const csp = sandboxCsp(requestUrl, { local: client.local }) ?? (extname(file) === '.html' ? APP_CSP_HEADER : isServiceWorker ? SW_CSP : null)
  if (csp) headers['content-security-policy'] = csp
  const cache = dist !== undefined ? cacheControl(file, dist) : null
  if (cache) headers['cache-control'] = cache
  return headers
}
