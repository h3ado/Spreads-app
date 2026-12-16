import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { cacheControl, staticHeaders, SW_CSP } from '../../server/static.mjs'
import { featureOfPath, isOfflineError, OfflineError, offlineMessage, serverErrorMessage } from '../../src/app/offline'
import { serviceWorkerBlocked } from '../../src/app/pwa'
import {
  cacheableResponse, isHashedAsset, planEviction, precacheName, routeRequest, RUNTIME_CACHE, staleCaches, warmable,
} from '../../src/sw/routing'

const SCOPE = 'https://sheet.test/'
const get = (path: string, extra: Partial<Parameters<typeof routeRequest>[0]> = {}) => routeRequest({ url: new URL(path, SCOPE).href, method: 'GET', ...extra }, SCOPE)

describe('service worker routing', () => {
  it('never answers the API, in any form', () => {
    for (const path of ['/api', '/api/', '/api/ai/messages', '/api/market/quote?symbol=X', '/api/collab', '/api/page-token', '/api/connections/fetch', '/api/edgar/facts?cik=1']) {
      expect(get(path)).toEqual({ kind: 'bypass', reason: 'API' })
      expect(get(path, { mode: 'navigate' }).kind).toBe('bypass')
    }
    // Under a sub-path scope too.
    expect(routeRequest({ url: 'https://sheet.test/app/api/ai/status', method: 'GET' }, 'https://sheet.test/app/')).toEqual({ kind: 'bypass', reason: 'API' })
  })

  it('leaves other sites, blob:/data:, non-GET, WebSocket upgrades, range and no-store requests to the browser', () => {
    expect(routeRequest({ url: 'https://cdn.example.com/x.js', method: 'GET' }, SCOPE)).toMatchObject({ kind: 'bypass', reason: 'other origin' })
    expect(routeRequest({ url: 'http://sheet.test/assets/a-12345678.js', method: 'GET' }, SCOPE)).toMatchObject({ kind: 'bypass', reason: 'other origin' })
    expect(routeRequest({ url: 'blob:https://sheet.test/1234', method: 'GET' }, SCOPE)).toMatchObject({ kind: 'bypass' })
    expect(routeRequest({ url: 'data:text/plain,hi', method: 'GET' }, SCOPE)).toMatchObject({ kind: 'bypass' })
    expect(routeRequest({ url: 'not a url', method: 'GET' }, SCOPE)).toMatchObject({ kind: 'bypass' })
    expect(get('/assets/a-12345678.js', { method: 'POST' })).toMatchObject({ kind: 'bypass', reason: 'not GET' })
    expect(get('/assets/a-12345678.js', { method: 'HEAD' })).toMatchObject({ kind: 'bypass', reason: 'not GET' })
    expect(get('/', { headers: { upgrade: 'websocket' } })).toMatchObject({ kind: 'bypass', reason: 'WebSocket upgrade' })
    expect(get('/assets/duckdb-eh-AbCdEf12.wasm', { headers: { range: 'bytes=0-99' } })).toMatchObject({ kind: 'bypass', reason: 'range request' })
    expect(get('/assets/a-12345678.js', { cache: 'no-store' })).toMatchObject({ kind: 'bypass', reason: 'no-store' })
    expect(get('/sw.js')).toMatchObject({ kind: 'bypass' })
    expect(get('/.collab-data/x')).toMatchObject({ kind: 'bypass', reason: 'not an app file' })
    expect(routeRequest({ url: 'https://sheet.test/other/x.js', method: 'GET' }, 'https://sheet.test/app/')).toMatchObject({ kind: 'bypass', reason: 'outside the scope' })
  })

  it('page loads are network-first (the shell is the fallback)', () => {
    expect(get('/', { mode: 'navigate' })).toEqual({ kind: 'navigate' })
    expect(get('/?perf', { mode: 'navigate' })).toEqual({ kind: 'navigate' })
    expect(get('/index.html', { mode: 'navigate' })).toEqual({ kind: 'navigate' })
  })

  it('hashed build files are cache-first; unhashed app files are network-first', () => {
    expect(get('/assets/setup-BS4ou_5n.js')).toEqual({ kind: 'cache-first', path: 'assets/setup-BS4ou_5n.js' })
    expect(get('/assets/duckdb-eh-CfdE9-rk.wasm')).toEqual({ kind: 'cache-first', path: 'assets/duckdb-eh-CfdE9-rk.wasm' })
    expect(get('/assets/codicon-MIjLT6Vj.ttf')).toMatchObject({ kind: 'cache-first' })
    // The sandbox worker's network switch is part of the key (its CSP depends on it).
    expect(get('/assets/script-sandbox.worker-AbCdEf12.js?network=0')).toEqual({ kind: 'cache-first', path: 'assets/script-sandbox.worker-AbCdEf12.js?network=0' })
    expect(get('/assets/plain.js')).toMatchObject({ kind: 'network-first' })
    expect(get('/duckdb-extensions/v1.5.4/wasm_eh/parquet.duckdb_extension.wasm')).toMatchObject({ kind: 'cache-first' })
    expect(get('/plugins/com.spreadsheetapp.loancalc.saplugin.json')).toMatchObject({ kind: 'network-first' })
    expect(get('/plugins/../api/x.saplugin.json').kind).toBe('bypass')
    expect(get('/icons/icon-192.png')).toMatchObject({ kind: 'network-first' })
    expect(get('/manifest.webmanifest')).toMatchObject({ kind: 'network-first' })
    expect(get('/index.html')).toEqual({ kind: 'network-first', path: 'index.html' })
  })

  it('recognises content-hashed names', () => {
    expect(isHashedAsset('/assets/index-Bw3JFaxS.js')).toBe(true)
    expect(isHashedAsset('/assets/jszip.min-BzHT90n_.js')).toBe(true)
    expect(isHashedAsset('/assets/index.js')).toBe(false)
    expect(isHashedAsset('/icons/icon-12345678.png')).toBe(false)
  })

  it('stores only complete same-origin answers that allow it', () => {
    const headers = (h: Record<string, string> = {}) => ({ get: (n: string) => h[n] ?? null })
    expect(cacheableResponse({ status: 200, type: 'basic', headers: headers() })).toBe(true)
    expect(cacheableResponse({ status: 206, type: 'basic', headers: headers() })).toBe(false)
    expect(cacheableResponse({ status: 404, type: 'basic', headers: headers() })).toBe(false)
    expect(cacheableResponse({ status: 200, type: 'opaque', headers: headers() })).toBe(false)
    expect(cacheableResponse({ status: 200, type: 'cors', headers: headers() })).toBe(false)
    expect(cacheableResponse({ status: 200, type: 'basic', headers: headers({ 'cache-control': 'private, no-store' }) })).toBe(false)
  })

  it('keeps the current precache and the runtime cache, drops older precaches and the Workbox caches', () => {
    const names = [precacheName('aaa'), precacheName('bbb'), RUNTIME_CACHE, 'workbox-precache-v2-https://sheet.test/', 'large-assets', 'someone-else']
    expect(staleCaches(names, 'bbb')).toEqual([precacheName('aaa'), 'workbox-precache-v2-https://sheet.test/', 'large-assets'])
  })

  it('evicts least recently used entries past the cap, never the one just stored', () => {
    const limits = { maxBytes: 100, maxEntries: 10 }
    expect(planEviction([{ url: 'a', bytes: 50, used: 1 }, { url: 'b', bytes: 50, used: 2 }], limits)).toEqual([])
    expect(planEviction([{ url: 'a', bytes: 50, used: 3 }, { url: 'b', bytes: 40, used: 1 }, { url: 'c', bytes: 30, used: 2 }], limits, 'a')).toEqual(['b'])
    // Down to 90% of the cap.
    expect(planEviction([{ url: 'old', bytes: 20, used: 1 }, { url: 'mid', bytes: 5, used: 2 }, { url: 'new', bytes: 78, used: 3 }], limits, 'new')).toEqual(['old'])
    expect(planEviction([{ url: 'old', bytes: 10, used: 1 }, { url: 'mid', bytes: 10, used: 2 }, { url: 'new', bytes: 90, used: 3 }], limits, 'new')).toEqual(['old', 'mid'])
    // By count.
    const many = Array.from({ length: 12 }, (_, i) => ({ url: `u${i}`, bytes: 1, used: i }))
    expect(planEviction(many, limits)).toEqual(['u0', 'u1', 'u2'])
    // Unknown sizes count as zero bytes but still as entries.
    expect(planEviction([{ url: 'x', bytes: -5, used: 0 }], { maxBytes: 0, maxEntries: 0 })).toEqual(['x'])
  })

  it('warms only same-origin app files from the resource timing list', () => {
    const urls = ['https://sheet.test/assets/a-12345678.js', 'https://sheet.test/api/ai/status', 'https://other.test/x.js', 'https://sheet.test/assets/a-12345678.js', 'https://sheet.test/']
    expect(warmable(urls, SCOPE)).toEqual(['https://sheet.test/assets/a-12345678.js', 'https://sheet.test/'])
  })
})

describe('service worker registration', () => {
  const env = { production: true, supported: true, secure: true, protocol: 'https:', desktop: false }
  it('registers only in production builds over https or localhost, never in the desktop app', () => {
    expect(serviceWorkerBlocked(env)).toBeNull()
    expect(serviceWorkerBlocked({ ...env, protocol: 'http:' })).toBeNull() // localhost is a secure context
    expect(serviceWorkerBlocked({ ...env, production: false })).toBe('development build')
    expect(serviceWorkerBlocked({ ...env, desktop: true })).toBe('desktop app')
    expect(serviceWorkerBlocked({ ...env, supported: false })).toBe('not supported by this browser')
    expect(serviceWorkerBlocked({ ...env, protocol: 'file:' })).toBe('not served over http(s)')
    expect(serviceWorkerBlocked({ ...env, protocol: 'http:', secure: false })).toBe('needs https (or localhost)')
  })
})

describe('serving the worker and the shell', () => {
  const dist = '/srv/app/dist'
  it('sends the worker script with no-cache and its own CSP, the shell with no-cache, hashed files as immutable', () => {
    const sw = staticHeaders(join(dist, 'sw.js'), '/sw.js', { local: true }, dist)
    expect(sw['cache-control']).toBe('no-cache')
    expect(sw['content-security-policy']).toBe(SW_CSP)
    expect(sw['content-type']).toMatch(/^text\/javascript/)
    expect(staticHeaders(join(dist, 'index.html'), '/', { local: true }, dist)['cache-control']).toBe('no-cache')
    expect(staticHeaders(join(dist, 'manifest.webmanifest'), '/manifest.webmanifest', { local: true }, dist)['content-type']).toBe('application/manifest+json')
    expect(cacheControl(join(dist, 'manifest.webmanifest'), dist)).toBe('no-cache')
    expect(cacheControl(join(dist, 'assets', 'setup-BS4ou_5n.js'), dist)).toMatch(/immutable/)
    expect(cacheControl(join(dist, 'icons', 'icon-192.png'), dist)).toBeNull()
    // A file named sw.js elsewhere is not the worker.
    expect(staticHeaders(join(dist, 'assets', 'sw.js'), '/assets/sw.js', { local: true }, dist)['content-security-policy']).toBeUndefined()
  })
})

describe('offline state', () => {
  it('names the feature an API path belongs to', () => {
    expect(featureOfPath('/api/ai/messages')).toBe('ai')
    expect(featureOfPath('/api/market/quote')).toBe('market')
    expect(featureOfPath('/api/edgar/facts')).toBe('edgar')
    expect(featureOfPath('/api/collab/docs')).toBe('collab')
    expect(featureOfPath('/api/connections/fetch')).toBe('connections')
    expect(featureOfPath('/api/page-token')).toBe('server')
  })

  it('gives a clear message instead of a network error', () => {
    const error = new OfflineError('market')
    expect(isOfflineError(error)).toBe(true)
    expect(isOfflineError(new TypeError('Failed to fetch'))).toBe(false)
    expect(error.message).toBe(offlineMessage('market'))
    expect(error.message).toMatch(/^You're offline\. Market data needs/)
    expect(new OfflineError('ai', 'unreachable').message).toMatch(/server can't be reached\. The AI assistant needs it/)
    expect(serverErrorMessage(error, 'fallback')).toBe(error.message)
    expect(serverErrorMessage(new Error('x'), 'fallback')).toBe('fallback')
  })
})
