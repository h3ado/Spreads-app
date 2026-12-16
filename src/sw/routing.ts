/**
 * The service worker's decisions, as pure functions (src/sw/sw.ts does the I/O; the unit tests
 * in tests/sw/ check these without a browser).
 *
 * - Which requests the worker answers at all: only same-origin GETs. `/api/*`, WebSocket
 *   upgrades, `blob:`/`data:`, other sites, range requests and requests that asked not to be
 *   stored (`cache: 'no-store'`) go straight to the network, untouched.
 * - How: page navigations are network-first with the precached app shell as the offline
 *   fallback; the precached shell files and hashed build files (`/assets/*`) are cache-first;
 *   the plugin directory's packages (`/plugins/*.saplugin.json`, not hashed) and the other public
 *   files (icons, DuckDB extensions, the manifest) are network-first with the cache as fallback.
 * - Cache names: one precache per build (`sa-precache-<version>`), one shared runtime cache.
 * - Size: the runtime cache is capped by bytes and entries; the least recently used go first.
 */

export const CACHE_PREFIX = 'sa-'
export const PRECACHE_PREFIX = `${CACHE_PREFIX}precache-`
export const RUNTIME_CACHE = `${CACHE_PREFIX}runtime-v1`
/** Caches left by the earlier vite-plugin-pwa (Workbox) worker; removed on activate. */
const LEGACY_CACHES = [/^workbox-precache/, /^large-assets$/, /^workbox-runtime/]

/** Runtime cache limits: DuckDB's two WebAssembly builds alone are ~70 MB. */
export const RUNTIME_LIMITS = { maxBytes: 250 * 1024 * 1024, maxEntries: 600 } as const

export function precacheName(version: string): string {
  return `${PRECACHE_PREFIX}${version}`
}

/** Caches to delete when the worker of `version` activates: older precaches and legacy ones (never the runtime cache). */
export function staleCaches(names: readonly string[], version: string): string[] {
  const keep = precacheName(version)
  return names.filter((name) => (name.startsWith(PRECACHE_PREFIX) && name !== keep) || LEGACY_CACHES.some((re) => re.test(name)))
}

export interface RequestInfoLike {
  url: string
  method: string
  /** Request.mode: 'navigate' for page loads. */
  mode?: string
  /** Request.cache: 'no-store' asks for no caching. */
  cache?: string
  /** Lower-case header names → values (only the few that matter: upgrade, range). */
  headers?: Record<string, string | null | undefined>
}

export type Route =
  /** Not the worker's business: the browser handles it as if there were no worker. */
  | { kind: 'bypass'; reason: string }
  /** A page load: network first, then the cached app shell. */
  | { kind: 'navigate' }
  /** Cache first (precache, then runtime cache), then the network; network answers are kept in the runtime cache. */
  | { kind: 'cache-first'; path: string }
  /** Network first; on failure the cached copy. Answers are kept in the runtime cache. */
  | { kind: 'network-first'; path: string }

/** `/assets/` files whose name carries Vite's content hash (`name-AbCd1234.js`): their content never changes. */
export function isHashedAsset(pathname: string): boolean {
  return /\/assets\/[^/]+-[A-Za-z0-9_-]{8,}\.[a-z0-9]+$/.test(pathname)
}

/** The scope's path prefix ("/" for a worker registered at the site root). */
function scopePath(scope: string): string {
  const path = new URL(scope).pathname
  return path.endsWith('/') ? path : `${path}/`
}

/**
 * How the worker handles a request. `scope` is the registration's scope URL (its origin is the
 * app's origin).
 */
export function routeRequest(request: RequestInfoLike, scope: string): Route {
  let url: URL
  try {
    url = new URL(request.url)
  } catch {
    return { kind: 'bypass', reason: 'unreadable URL' }
  }
  if (url.protocol === 'blob:' || url.protocol === 'data:') return { kind: 'bypass', reason: 'blob or data URL' }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') return { kind: 'bypass', reason: 'not http(s)' }
  const origin = new URL(scope).origin
  if (url.origin !== origin) return { kind: 'bypass', reason: 'other origin' }
  if (request.method !== 'GET') return { kind: 'bypass', reason: 'not GET' }
  const headers = request.headers ?? {}
  if ((headers.upgrade ?? '').toLowerCase() === 'websocket') return { kind: 'bypass', reason: 'WebSocket upgrade' }
  const base = scopePath(scope)
  if (!url.pathname.startsWith(base)) return { kind: 'bypass', reason: 'outside the scope' }
  const rel = url.pathname.slice(base.length)
  // The API (AI, market data, SEC, collaboration, connections, the page token): never from a cache.
  if (rel === 'api' || rel.startsWith('api/')) return { kind: 'bypass', reason: 'API' }
  if (request.cache === 'no-store') return { kind: 'bypass', reason: 'no-store' }
  if (headers.range) return { kind: 'bypass', reason: 'range request' }
  // The worker itself and its updates are fetched by the browser, which ignores the worker for them anyway.
  if (rel === 'sw.js') return { kind: 'bypass', reason: 'service worker script' }
  if (request.mode === 'navigate') return { kind: 'navigate' }
  if (rel.startsWith('assets/')) return isHashedAsset(url.pathname) ? { kind: 'cache-first', path: rel + url.search } : { kind: 'network-first', path: rel + url.search }
  if (/^plugins\/[a-z0-9][a-z0-9.-]*\.saplugin\.json$/.test(rel)) return { kind: 'network-first', path: rel }
  if (rel.startsWith('duckdb-extensions/')) return { kind: 'cache-first', path: rel }
  if (rel === '' || rel === 'index.html') return { kind: 'network-first', path: 'index.html' }
  if (/^(icons\/[\w.-]+|manifest\.webmanifest|maps\/[\w./-]+)$/.test(rel)) return { kind: 'network-first', path: rel }
  return { kind: 'bypass', reason: 'not an app file' }
}

/** Whether a network answer may be stored: complete, successful, same-origin ("basic") answers only. */
export function cacheableResponse(response: { status: number; type: string; headers: { get(name: string): string | null } }): boolean {
  if (response.status !== 200 || response.type !== 'basic') return false
  const control = response.headers.get('cache-control') ?? ''
  return !/\bno-store\b/i.test(control)
}

// ------------------------------------------------------------------ runtime cache size

export interface CacheEntryInfo {
  /** The request URL the entry is stored under. */
  url: string
  bytes: number
  /** Last time it was put or served (ms). */
  used: number
}

/**
 * Which entries to delete so the cache fits `limits`: least recently used first, down to 90% of
 * the byte cap (so one new file does not trigger an eviction every time). `keep` (the file just
 * stored) is never chosen.
 */
export function planEviction(entries: readonly CacheEntryInfo[], limits: { maxBytes: number; maxEntries: number } = RUNTIME_LIMITS, keep?: string): string[] {
  let bytes = entries.reduce((sum, e) => sum + Math.max(0, e.bytes), 0)
  let count = entries.length
  if (bytes <= limits.maxBytes && count <= limits.maxEntries) return []
  const targetBytes = Math.floor(limits.maxBytes * 0.9)
  const targetCount = Math.floor(limits.maxEntries * 0.9)
  const order = [...entries].filter((e) => e.url !== keep).sort((a, b) => a.used - b.used || a.url.localeCompare(b.url))
  const out: string[] = []
  for (const entry of order) {
    if (bytes <= targetBytes && count <= targetCount) break
    out.push(entry.url)
    bytes -= Math.max(0, entry.bytes)
    count--
  }
  return out
}

// ------------------------------------------------------------------ messages between the page and the worker

/** Page → worker: start using the waiting worker (sent only after the user clicked Reload). */
export const MSG_SKIP_WAITING = 'sa-sw:skip-waiting'
/** Page → worker: files this page loaded before the worker controlled it, to keep for offline use. */
export const MSG_WARM = 'sa-sw:warm'
/** Page → worker: asks for the worker's version and cache state; answered with MSG_STATUS. */
export const MSG_STATUS_REQUEST = 'sa-sw:status?'
export const MSG_STATUS = 'sa-sw:status'

/** Same-origin app files from a list of URLs (resource timing entries): the ones worth caching for offline use. */
export function warmable(urls: readonly string[], scope: string): string[] {
  const out = new Set<string>()
  for (const raw of urls.slice(0, 2000)) {
    const route = routeRequest({ url: raw, method: 'GET' }, scope)
    if (route.kind === 'cache-first' || route.kind === 'network-first') out.add(new URL(raw).href)
  }
  return [...out]
}
