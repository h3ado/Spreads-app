import { createServer, request, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { afterEach, describe, expect, it } from 'vitest'
import { createMarketProxy, loadMarketProvider } from '../../server/market-proxy.mjs'
import { aggregate } from '../../server/market/provider.mjs'
import { createProvider } from '../../server/market/providers/fake.mjs'
import { checkSymbol, validateHistoryRequest, validateQuoteRequest } from '../../server/market/validate.mjs'

const TODAY = '2026-12-09'
let server: Server | null = null

afterEach(() => {
  server?.close()
  server = null
})

async function start(options: Partial<Parameters<typeof createMarketProxy>[0]> = {}) {
  const provider = createProvider({ today: () => TODAY, delayMs: 20 })
  const proxy = createMarketProxy({ provider, ...options })
  server = createServer((req, res) => {
    void proxy.handle(req, res).then((handled) => {
      if (!handled) res.writeHead(404).end()
    })
  })
  await new Promise<void>((resolve) => server!.listen(0, '127.0.0.1', resolve))
  const port = (server!.address() as AddressInfo).port
  const base = `http://127.0.0.1:${port}`
  const post = (path: string, body: unknown, headers: Record<string, string> = {}) => fetch(`${base}${path}`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', origin: base, ...headers },
    body: typeof body === 'string' ? body : JSON.stringify(body),
  })
  return { proxy, provider, base, post }
}

describe('market request validation', () => {
  it('accepts tickers with and without a market code, upper-cased', () => {
    expect(checkSymbol(' msft ')).toEqual({ ok: true, value: 'MSFT' })
    expect(checkSymbol('XNAS:MSFT')).toEqual({ ok: true, value: 'XNAS:MSFT' })
    expect(checkSymbol('BRK.B')).toEqual({ ok: true, value: 'BRK.B' })
    expect(checkSymbol('^GSPC')).toEqual({ ok: true, value: '^GSPC' })
  })

  it('refuses symbols that are not tickers', () => {
    for (const bad of ['', 'MS FT', '../etc', 'A'.repeat(30), 'XNAS:', 'https://x', 'MSFT;DROP', 42, null]) expect(checkSymbol(bad).ok, String(bad)).toBe(false)
  })

  it('checks dates, order, interval, extra fields and the size of the range', () => {
    const ok = validateHistoryRequest({ symbol: 'MSFT', start: '2024-01-01', end: '2024-02-01', interval: 1 })
    expect(ok).toEqual({ ok: true, params: { symbol: 'MSFT', start: '2024-01-01', end: '2024-02-01', interval: 1 } })
    expect(validateHistoryRequest({ symbol: 'MSFT', start: '2024-01-01' })).toMatchObject({ ok: true, params: { end: '2024-01-01', interval: 0 } })
    expect(validateHistoryRequest({ symbol: 'MSFT', start: '2024-02-30' }).ok).toBe(false)
    expect(validateHistoryRequest({ symbol: 'MSFT', start: '01/02/2024' }).ok).toBe(false)
    expect(validateHistoryRequest({ symbol: 'MSFT', start: '2024-02-01', end: '2024-01-01' }).ok).toBe(false)
    expect(validateHistoryRequest({ symbol: 'MSFT', start: '2024-01-01', interval: 3 }).ok).toBe(false)
    expect(validateHistoryRequest({ symbol: 'MSFT', start: '2024-01-01', url: 'http://x' }).ok).toBe(false)
    // Daily data is capped at 20 years, monthly at 100.
    expect(validateHistoryRequest({ symbol: 'MSFT', start: '1990-01-01', end: '2024-01-01', interval: 0 }).ok).toBe(false)
    expect(validateHistoryRequest({ symbol: 'MSFT', start: '1990-01-01', end: '2024-01-01', interval: 2 }).ok).toBe(true)
    expect(validateHistoryRequest({ symbol: 'MSFT', start: '1800-01-01', end: '1801-01-01' }).ok).toBe(false)
    expect(validateQuoteRequest({ symbol: 'MSFT', extra: 1 }).ok).toBe(false)
    expect(validateQuoteRequest([]).ok).toBe(false)
  })

  it('aggregates daily bars into Excel periods', () => {
    const bar = (date: string, close: number) => ({ date, open: close - 1, high: close + 1, low: close - 2, close, volume: 10 })
    const daily = [bar('2024-01-31', 5), bar('2024-02-01', 6), bar('2024-02-02', 7), bar('2024-02-05', 8)]
    expect(aggregate(daily, 2)).toEqual([
      { date: '2024-01-01', open: 4, high: 6, low: 3, close: 5, volume: 10 },
      { date: '2024-02-01', open: 5, high: 9, low: 4, close: 8, volume: 30 },
    ])
    // Weekly rows are dated by their first trading day (Wednesday 31 January here).
    expect(aggregate(daily, 1).map((row) => [row.date, row.close, row.volume])).toEqual([['2024-01-31', 7, 30], ['2024-02-05', 8, 10]])
  })
})

describe('market proxy', () => {
  it('answers history and quotes from the provider', async () => {
    const { post } = await start()
    const history = await (await post('/api/market/history', { symbol: 'msft', start: '2024-01-08', end: '2024-01-12', interval: 0 })).json()
    expect(history.ok).toBe(true)
    expect(history.data.symbol).toBe('MSFT')
    expect(history.data.rows.map((row: { date: string }) => row.date)).toEqual(['2024-01-08', '2024-01-09', '2024-01-10', '2024-01-11', '2024-01-12'])
    const quote = await (await post('/api/market/quote', { symbol: 'MSFT' })).json()
    expect(quote).toMatchObject({ ok: true, data: { symbol: 'MSFT', asOf: TODAY, price: expect.any(Number) } })
  })

  it('rejects other origins, foreign hosts, missing origins and cross-site requests', async () => {
    const { post, base } = await start()
    const body = { symbol: 'MSFT' }
    expect((await post('/api/market/quote', body, { origin: 'https://evil.example' })).status).toBe(403)
    expect((await post('/api/market/quote', body, { 'sec-fetch-site': 'cross-site' })).status).toBe(403)
    // DNS rebinding: the right address under another name (fetch cannot set Host, so a raw request).
    const port = new URL(base).port
    const status = await new Promise<number>((resolve, reject) => {
      const req = request({ host: '127.0.0.1', port, path: '/api/market/quote', method: 'POST', headers: { host: `evil.example:${port}`, origin: `http://evil.example:${port}`, 'content-type': 'application/json' } }, (res) => {
        res.resume()
        resolve(res.statusCode ?? 0)
      })
      req.on('error', reject)
      req.end(JSON.stringify(body))
    })
    expect(status).toBe(403)
    const noOrigin = await fetch(`${base}/api/market/quote`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) })
    expect(noOrigin.status).toBe(403)
  })

  it('rejects bad symbols, oversized ranges, wrong methods and big bodies', async () => {
    const { post, base } = await start()
    const bad = await post('/api/market/history', { symbol: 'MS FT', start: '2024-01-01' })
    expect(bad.status).toBe(400)
    expect(await bad.json()).toMatchObject({ ok: false, error: { code: 'invalid-request' } })
    expect((await post('/api/market/history', { symbol: 'MSFT', start: '1990-01-01', end: '2020-01-01' })).status).toBe(400)
    expect((await post('/api/market/history', '{not json')).status).toBe(400)
    expect((await post('/api/market/quote', { symbol: 'A'.repeat(10_000) })).status).toBe(413)
    expect((await fetch(`${base}/api/market/quote`, { headers: { origin: base } })).status).toBe(404)
    expect((await post('/api/market/quote', 'symbol=MSFT', { 'content-type': 'text/plain' })).status).toBe(400)
  })

  it('reports unknown symbols and empty ranges', async () => {
    const { post } = await start()
    const unknown = await post('/api/market/quote', { symbol: 'INVALID' })
    expect(unknown.status).toBe(404)
    expect(await unknown.json()).toMatchObject({ ok: false, error: { code: 'not-found' } })
    expect(await (await post('/api/market/history', { symbol: 'MSFT', start: '2024-01-06', end: '2024-01-07' })).json()).toMatchObject({ error: { code: 'no-data' } })
  })

  it('shares identical requests in flight and caches answers', async () => {
    const { post, proxy, provider } = await start()
    const body = { symbol: 'ABC', start: '2024-01-01', end: '2024-06-30', interval: 1 }
    const answers = await Promise.all([post('/api/market/history', body), post('/api/market/history', body), post('/api/market/history', body)])
    expect(answers.every((response) => response.status === 200)).toBe(true)
    await post('/api/market/history', body)
    expect(provider.calls).toBe(1)
    expect(proxy.upstreamCalls).toBe(1)
  })

  it('rate-limits calls that reach the provider', async () => {
    const { post } = await start({ ratePerMinute: 2 })
    expect((await post('/api/market/quote', { symbol: 'A' })).status).toBe(200)
    expect((await post('/api/market/quote', { symbol: 'B' })).status).toBe(200)
    const limited = await post('/api/market/quote', { symbol: 'C' })
    expect(limited.status).toBe(429)
    expect(await limited.json()).toMatchObject({ error: { code: 'rate-limited' } })
    // Cached answers are not limited.
    expect((await post('/api/market/quote', { symbol: 'A' })).status).toBe(200)
  })

  it('says when no provider is configured', async () => {
    const { base, post } = await start({ provider: loadMarketProvider({ name: 'none' }) })
    expect(await (await fetch(`${base}/api/market/status`)).json()).toMatchObject({ provider: 'none', configured: false })
    const response = await post('/api/market/quote', { symbol: 'MSFT' })
    expect(response.status).toBe(503)
    expect(await response.json()).toMatchObject({ error: { code: 'not-configured', message: expect.stringContaining('docs/market-data.md') } })
  })

  it('loads providers by file name and keeps the fake one out of production', async () => {
    expect((await loadMarketProvider({ name: 'none' })).name).toBe('none')
    expect((await loadMarketProvider({})).name).toBe('none')
    await expect(loadMarketProvider({ name: 'fake' })).rejects.toThrow(/development only/)
    expect((await loadMarketProvider({ name: 'fake', allowFake: true })).name).toBe('fake')
    await expect(loadMarketProvider({ name: '../ai-proxy' })).rejects.toThrow(/not a valid provider/)
    await expect(loadMarketProvider({ name: 'no-such-provider' })).rejects.toThrow()
  })
})
