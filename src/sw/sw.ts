/**
 * The app's service worker (production builds only; built into dist/sw.js by
 * scripts/sw-build.mjs, which fills in the build's version and file lists). Hand-written: no
 * Workbox. Decisions live in ./routing.ts (pure, unit-tested); this file does the I/O.
 *
 * - install: precache the app shell (index.html, the start-up chunks, the formula worker, the
 *   CSS, the manifest and icons) into `sa-precache-<version>`. It does NOT skip waiting: a new
 *   worker waits until the page asks (the user clicked "Reload" on the update toast).
 * - activate: delete older precaches (and the old Workbox caches), take control of open pages,
 *   then fetch the "warm" list (lazy chunks most sessions need, such as the file importers) into
 *   the runtime cache in the background.
 * - fetch: see routeRequest. Never `/api/*`, WebSockets, other origins, blob:/data:, non-GET.
 */
/// <reference lib="webworker" />
import {
  cacheableResponse, type CacheEntryInfo, MSG_SKIP_WAITING, MSG_STATUS, MSG_STATUS_REQUEST, MSG_WARM, planEviction,
  precacheName, routeRequest, RUNTIME_CACHE, RUNTIME_LIMITS, staleCaches, warmable,
} from './routing'

declare const __SW_VERSION__: string
declare const __SW_PRECACHE__: string[]
declare const __SW_WARM__: string[]

const sw = self as unknown as ServiceWorkerGlobalScope
const VERSION = __SW_VERSION__
const PRECACHE = precacheName(VERSION)
const scope = () => sw.registration.scope
const abs = (path: string) => new URL(path, scope()).href

// ------------------------------------------------------------------ least-recently-used bookkeeping

/** url → {bytes, used}; kept in the runtime cache itself under a private key, written at most every few seconds. */
const LRU_KEY = '__sa-sw/lru.json'
let lru: Map<string, CacheEntryInfo> | null = null
let lruTimer: ReturnType<typeof setTimeout> | null = null

async function loadLru(): Promise<Map<string, CacheEntryInfo>> {
  if (lru) return lru
  const map = new Map<string, CacheEntryInfo>()
  try {
    const cache = await caches.open(RUNTIME_CACHE)
    const stored = await cache.match(abs(LRU_KEY))
    const list = stored ? ((await stored.json()) as CacheEntryInfo[]) : []
    for (const e of Array.isArray(list) ? list : []) if (e && typeof e.url === 'string') map.set(e.url, { url: e.url, bytes: Number(e.bytes) || 0, used: Number(e.used) || 0 })
    // Entries the index does not know (a crash between put and save) count as old and unknown-sized.
    for (const request of await cache.keys()) if (!request.url.endsWith(LRU_KEY) && !map.has(request.url)) map.set(request.url, { url: request.url, bytes: 0, used: 0 })
  } catch {
    // An unreadable index starts afresh.
  }
  lru = map
  return map
}

function saveLruSoon(): void {
  if (lruTimer) return
  lruTimer = setTimeout(() => {
    lruTimer = null
    void (async () => {
      if (!lru) return
      const cache = await caches.open(RUNTIME_CACHE)
      await cache.put(abs(LRU_KEY), new Response(JSON.stringify([...lru.values()]), { headers: { 'content-type': 'application/json' } }))
    })().catch(() => undefined)
  }, 2000)
}

async function touch(url: string): Promise<void> {
  const map = await loadLru()
  const entry = map.get(url)
  if (entry) {
    entry.used = Date.now()
    saveLruSoon()
  }
}

/** Stores a network answer in the runtime cache, then evicts the least recently used past the cap. */
async function keep(request: Request | string, response: Response): Promise<void> {
  if (!cacheableResponse(response)) return
  const url = typeof request === 'string' ? request : request.url
  const body = await response.blob()
  const cache = await caches.open(RUNTIME_CACHE)
  await cache.put(url, new Response(body, { status: response.status, statusText: response.statusText, headers: response.headers }))
  const map = await loadLru()
  map.set(url, { url, bytes: body.size, used: Date.now() })
  const evict = planEviction([...map.values()], RUNTIME_LIMITS, url)
  for (const old of evict) {
    map.delete(old)
    await cache.delete(old)
  }
  saveLruSoon()
}

// ------------------------------------------------------------------ strategies

async function fromCaches(request: Request): Promise<Response | undefined> {
  const pre = await caches.open(PRECACHE)
  const hit = await pre.match(request)
  if (hit) return hit
  const runtime = await caches.open(RUNTIME_CACHE)
  const kept = await runtime.match(request)
  if (kept) void touch(request.url)
  return kept
}

async function cacheFirst(event: FetchEvent): Promise<Response> {
  const cached = await fromCaches(event.request)
  if (cached) return cached
  const response = await fetch(event.request)
  if (cacheableResponse(response)) event.waitUntil(keep(event.request.url, response.clone()).catch(() => undefined))
  return response
}

async function networkFirst(event: FetchEvent): Promise<Response> {
  try {
    const response = await fetch(event.request)
    if (cacheableResponse(response)) event.waitUntil(keep(event.request.url, response.clone()).catch(() => undefined))
    return response
  } catch (error) {
    const cached = await fromCaches(event.request)
    if (cached) return cached
    throw error
  }
}

/** Page loads: the network (a new version of the app if there is one), else the precached shell. */
async function navigate(event: FetchEvent): Promise<Response> {
  try {
    return await fetch(event.request)
  } catch (error) {
    const pre = await caches.open(PRECACHE)
    const shell = (await pre.match(abs('index.html'))) ?? (await pre.match(abs('./')))
    if (shell) return shell
    throw error
  }
}

// ------------------------------------------------------------------ lifecycle

sw.addEventListener('install', (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(PRECACHE)
    // `cache: 'reload'`: straight from the server, never a stale HTTP-cache copy of an unhashed file.
    await cache.addAll(__SW_PRECACHE__.map((path) => new Request(abs(path), { cache: 'reload', credentials: 'same-origin' })))
  })())
})

let warming: Promise<void> | null = null
/** The background fetch of __SW_WARM__ has finished (the status message reports it). */
let warmed = false

/** Starts (once per worker start) fetching __SW_WARM__; files already cached are skipped quickly. */
function ensureWarming(): Promise<void> {
  warming ??= warm(__SW_WARM__.map(abs)).finally(() => {
    warmed = true
  })
  return warming
}

async function warm(urls: readonly string[]): Promise<void> {
  const runtime = await caches.open(RUNTIME_CACHE)
  const pre = await caches.open(PRECACHE)
  for (const url of urls) {
    try {
      if ((await pre.match(url)) || (await runtime.match(url))) continue
      // The HTTP cache usually has these already (the page just loaded them).
      const response = await fetch(url, { credentials: 'same-origin' })
      await keep(url, response)
    } catch {
      // Offline or gone: try again another time.
    }
  }
}

sw.addEventListener('activate', (event) => {
  event.waitUntil((async () => {
    for (const name of staleCaches(await caches.keys(), VERSION)) await caches.delete(name)
    await sw.clients.claim()
  })())
  // Not part of activation (that would hold back the page's requests): the rest of the app's code,
  // for offline use. The page's warm message keeps the worker alive until it is done.
  void ensureWarming()
})

sw.addEventListener('message', (event) => {
  const data = event.data as { type?: string; urls?: unknown } | null
  if (!data || typeof data.type !== 'string') return
  // Only this origin's pages can message the worker; still, check the sender is a window client of ours.
  const source = event.source as Client | null
  if (source && 'url' in source && new URL(source.url).origin !== new URL(scope()).origin) return
  if (data.type === MSG_SKIP_WAITING) void sw.skipWaiting()
  else if (data.type === MSG_WARM && Array.isArray(data.urls)) event.waitUntil(warm(warmable(data.urls.filter((u): u is string => typeof u === 'string'), scope())).then(ensureWarming))
  else if (data.type === MSG_STATUS_REQUEST) {
    event.waitUntil((async () => {
      const pre = await caches.open(PRECACHE)
      const precached = (await pre.keys()).length
      // A worker started again (after idling) finishes a warm-up that was cut short.
      void ensureWarming()
      source?.postMessage({ type: MSG_STATUS, version: VERSION, precached, expected: __SW_PRECACHE__.length, warmed })
    })())
  }
})

sw.addEventListener('fetch', (event) => {
  const request = event.request
  const route = routeRequest({
    url: request.url,
    method: request.method,
    mode: request.mode,
    cache: request.cache,
    headers: { upgrade: request.headers.get('upgrade'), range: request.headers.get('range') },
  }, scope())
  if (route.kind === 'bypass') return
  if (route.kind === 'navigate') event.respondWith(navigate(event))
  else if (route.kind === 'cache-first') event.respondWith(cacheFirst(event))
  else event.respondWith(networkFirst(event))
})
