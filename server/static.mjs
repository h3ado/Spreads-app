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
 * Response headers for a file: its type, nosniff / framing / referrer rules, and a
 * Content-Security-Policy for pages (APP_CSP plus frame-ancestors) and for the script sandbox
 * worker (its own, server/sandbox-csp.mjs).
 * @param {string} file @param {string | undefined} requestUrl @param {{ local: boolean }} client
 * @returns {Record<string, string>}
 */
export function staticHeaders(file, requestUrl, client) {
  /** @type {Record<string, string>} */
  const headers = { 'content-type': TYPES[extname(file)] ?? 'application/octet-stream', ...PAGE_HEADERS }
  const csp = sandboxCsp(requestUrl, { local: client.local }) ?? (extname(file) === '.html' ? APP_CSP_HEADER : null)
  if (csp) headers['content-security-policy'] = csp
  return headers
}
