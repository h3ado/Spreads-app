/**
 * The page's proof, on every request to the app's own /api/*, that it is the
 * app's page and not a worker on the same origin such as the script sandbox
 * (server/page-token.mjs explains the double-submit cookie).
 *
 * `installPageToken()` runs first thing in src/main.tsx: it wraps this page's
 * `fetch` so same-origin /api/ requests carry the `x-sa-page` header, read from
 * the `sa_page` cookie. Only this page's `fetch` is wrapped; workers (the
 * script sandbox, the formula worker) never get the value. WebSocket URLs to
 * /api/ add it as a query parameter (`pageTokenQuery`).
 */

import { featureOfPath, isOnline, OfflineError } from './offline'

export const PAGE_COOKIE = 'sa_page'
export const PAGE_HEADER = 'x-sa-page'
export const PAGE_TOKEN_PATH = '/api/page-token'

/** The token from a Cookie string (`document.cookie`). */
export function readPageToken(cookie: string): string | null {
  const m = /(?:^|;\s*)sa_page=([A-Za-z0-9_-]{32,128})(?:;|$)/.exec(cookie)
  return m ? m[1] : null
}

/** Whether a request URL is one of the app's own API endpoints. */
export function isOwnApi(url: string, base: string): boolean {
  try {
    const target = new URL(url, base)
    const page = new URL(base)
    return target.origin === page.origin && (target.pathname === '/api' || target.pathname.startsWith('/api/'))
  } catch {
    return false
  }
}

let pending: Promise<string | null> | null = null

/** The page token, asking the server to set one when the browser has none (a page from the offline cache). */
async function ensureToken(nativeFetch: typeof fetch): Promise<string | null> {
  const now = readPageToken(document.cookie)
  if (now) return now
  pending ??= nativeFetch(PAGE_TOKEN_PATH, { credentials: 'same-origin', cache: 'no-store' })
    .then(() => readPageToken(document.cookie), () => null)
    .finally(() => {
      pending = null
    })
  return pending
}

let installed = false

/** Wraps `window.fetch` so the app's /api/ requests carry the page token. Idempotent. */
export function installPageToken(): void {
  if (installed || typeof window === 'undefined' || typeof document === 'undefined' || typeof window.fetch !== 'function') return
  installed = true
  const nativeFetch = window.fetch.bind(window)
  const wrapped = async (input: RequestInfo | URL, init?: RequestInit): Promise<Response> => {
    const url = typeof input === 'string' ? input : input instanceof URL ? input.href : input.url
    if (!isOwnApi(url, location.href)) return nativeFetch(input, init)
    // Offline: features that need the server get a clear "offline" error at once, never a
    // half-made request or a generic "Failed to fetch" (src/app/offline.ts).
    const feature = featureOfPath(new URL(url, location.href).pathname)
    if (!isOnline()) throw new OfflineError(feature)
    if (new URL(url, location.href).pathname === PAGE_TOKEN_PATH) return nativeFetch(input, init)
    const token = await ensureToken(nativeFetch)
    const headers = new Headers(init?.headers ?? (input instanceof Request ? input.headers : undefined))
    if (token) headers.set(PAGE_HEADER, token)
    try {
      return await nativeFetch(input, { ...init, headers })
    } catch (error) {
      // The network went away during the request, or the server is not running (an abort is the
      // caller's own doing; fetch rejects with a TypeError only when no answer came at all).
      if (error instanceof TypeError) throw new OfflineError(feature, isOnline() ? 'unreachable' : 'offline')
      throw error
    }
  }
  window.fetch = wrapped as typeof fetch
}

/** `?page=…` for a WebSocket to the app's /api/ (browsers cannot add headers to one). */
export async function pageTokenQuery(): Promise<string> {
  const token = await ensureToken(window.fetch.bind(window))
  return token ? `page=${encodeURIComponent(token)}` : ''
}
