import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { afterEach, describe, expect, it } from 'vitest'
import { createMarketProxy } from '../../server/market-proxy.mjs'
import { createProvider } from '../../server/market/providers/fake.mjs'
import { createProvider as createNone } from '../../server/market/providers/none.mjs'
import { validateProfileQuery, validateSearchQuery } from '../../server/market/validate.mjs'
import { fetchProfiles, searchStocks, stockEntity } from '../../src/linked/stocks'

const TODAY = '2026-12-09'
let server: Server | null = null

afterEach(() => {
  server?.close()
  server = null
})

async function start(provider: Parameters<typeof createMarketProxy>[0]['provider']) {
  const proxy = createMarketProxy({ provider })
  server = createServer((req, res) => {
    void proxy.handle(req, res).then((handled) => {
      if (!handled) res.writeHead(404).end()
    })
  })
  await new Promise<void>((resolve) => server!.listen(0, '127.0.0.1', resolve))
  const base = `http://127.0.0.1:${(server!.address() as AddressInfo).port}`
  // What the browser's fetch does for the app's own page: a relative URL on the same origin.
  const fetcher = (url: string, init: RequestInit) => fetch(`${base}${url}`, init)
  return { proxy, base, fetcher }
}

describe('stock profile and search requests', () => {
  it('validates the query strings', () => {
    expect(validateProfileQuery(new URLSearchParams('symbols=msft, XNAS:AAPL,msft'))).toEqual({ ok: true, params: { symbols: ['MSFT', 'XNAS:AAPL'] } })
    expect(validateProfileQuery(new URLSearchParams('symbols=')).ok).toBe(false)
    expect(validateProfileQuery(new URLSearchParams('symbols=MS FT')).ok).toBe(false)
    expect(validateProfileQuery(new URLSearchParams(`symbols=${Array.from({ length: 21 }, (_, i) => `A${i}`).join(',')}`)).ok).toBe(false)
    expect(validateProfileQuery(new URLSearchParams('symbols=MSFT&url=http://x')).ok).toBe(false)
    expect(validateSearchQuery(new URLSearchParams('q=  Microsoft  Corp ')).ok).toBe(true)
    expect(validateSearchQuery(new URLSearchParams({ q: 'AT&T' })).ok).toBe(true)
    expect(validateSearchQuery(new URLSearchParams('q=Café du Monde')).ok).toBe(true)
    for (const bad of ['', 'x'.repeat(61), '<script>', 'a/b', 'a;b']) expect(validateSearchQuery(new URLSearchParams({ q: bad })).ok, bad).toBe(false)
  })
})

describe('the fake provider through the server route', () => {
  it('gives deterministic profiles, one result per symbol', async () => {
    const { fetcher, base } = await start(createProvider({ today: () => TODAY }))
    const answer = await fetchProfiles(['MSFT', 'XNYS:IBM', 'INVALIDX'], fetcher)
    expect(answer.ok).toBe(true)
    if (!answer.ok) return
    const [msft, ibm, bad] = answer.results
    expect(msft).toMatchObject({ symbol: 'MSFT', profile: { name: 'Microsoft Corp', exchange: 'XNAS', currency: 'USD', lastTradeTime: '2026-12-09T20:00:00Z' } })
    expect(ibm).toMatchObject({ symbol: 'XNYS:IBM', profile: { symbol: 'IBM', exchange: 'XNYS' } })
    expect(bad).toMatchObject({ symbol: 'INVALIDX', error: expect.stringContaining('Unknown symbol') })
    if (!('profile' in msft)) throw new Error('no profile')
    const p = msft.profile
    expect(p.low52!).toBeLessThanOrEqual(p.price)
    expect(p.high52!).toBeGreaterThanOrEqual(p.price)
    expect(p.change).toBeCloseTo(p.price - p.previousClose!, 2)
    // Same answer again (deterministic, and cached by the route).
    const again = await fetchProfiles(['MSFT'], fetcher)
    expect(again.ok && again.results[0]).toEqual(msft)
    const entity = stockEntity(p, 0)
    expect(entity).toMatchObject({ type: 'stock', id: 'XNAS:MSFT', display: 'Microsoft Corp (XNAS:MSFT)' })
    expect(entity.fields['Last trade time']).toBeCloseTo(Date.parse('2026-12-09T20:00:00Z') / 86_400_000 + 25569, 6)
    // The route refuses requests from other sites.
    const foreign = await fetch(`${base}/api/market/profile?symbols=MSFT`, { headers: { 'sec-fetch-site': 'cross-site' } })
    expect(foreign.status).toBe(403)
  })

  it('searches by name and by ticker', async () => {
    const { fetcher } = await start(createProvider({ today: () => TODAY }))
    const names = async (q: string) => {
      const answer = await searchStocks(q, fetcher)
      if (!answer.ok) throw new Error(answer.message)
      return answer.hits.map((hit) => hit.symbol)
    }
    expect(await names('Microsoft')).toEqual(['MSFT'])
    expect(await names('microsoft corp')).toEqual(['MSFT'])
    expect((await names('Alphabet')).sort()).toEqual(['GOOG', 'GOOGL'])
    expect(await names('KO')).toEqual(['KO'])
    expect(await names('ZZZZ')).toEqual(['ZZZZ'])
    expect(await names('France')).toEqual([])
    const bad = await searchStocks('<x>', fetcher)
    expect(bad).toMatchObject({ ok: false, code: 'invalid-request' })
  })

  it('reports "not configured" with the none provider', async () => {
    const { fetcher } = await start(createNone())
    expect(await searchStocks('Microsoft', fetcher)).toMatchObject({ ok: false, code: 'not-configured', message: expect.stringContaining('docs/market-data.md') })
    expect(await fetchProfiles(['MSFT'], fetcher)).toMatchObject({ ok: false, code: 'not-configured' })
  })
})
