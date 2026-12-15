/**
 * The live market-data adapters (server/market/providers/{fmp,alphavantage,polygon,frankfurter}.mjs)
 * against canned JSON served by an injected fetch (server/market/providers/fixtures): no network.
 */
import { mkdtempSync, writeFileSync } from 'node:fs'
import { createServer, type Server } from 'node:http'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { AddressInfo } from 'node:net'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { guardedFetch } from '../../server/connections/net.mjs'
import { loadServerEnv } from '../../server/env.mjs'
import { checkDist } from '../../scripts/ai-check-dist.mjs'
import { combineProviders, createMarketProxy, loadMarketProvider, providerFromEnv } from '../../server/market-proxy.mjs'
import { pickFundamental, ttmFromQuarters } from '../../server/market/fundamentals.mjs'
import { createHttp, num } from '../../server/market/http.mjs'
import { FUNDAMENTAL_FIELDS, type MarketProvider, scrubSecrets } from '../../server/market/provider.mjs'
import { createProvider as createAlphaVantage } from '../../server/market/providers/alphavantage.mjs'
import { createProvider as createFake } from '../../server/market/providers/fake.mjs'
import { ALPHA_VANTAGE_ROUTES, FMP_ROUTES, fixtureFetch, FRANKFURTER_ROUTES, POLYGON_ROUTES, type Route } from '../../server/market/providers/fixtures/index.mjs'
import { createProvider as createFmp } from '../../server/market/providers/fmp.mjs'
import { createProvider as createFrankfurter } from '../../server/market/providers/frankfurter.mjs'
import { createProvider as createPolygon } from '../../server/market/providers/polygon.mjs'
import { validateFundamentalRequest } from '../../server/market/validate.mjs'

const KEY = 'TEST-KEY-123'
const NOW = Date.parse('2024-12-15T12:00:00Z')
/** The day after the Polygon fixture's last bar. */
const POLYGON_NOW = Date.parse('2024-01-12T20:00:00Z')
type Factory = typeof createFmp
const ADAPTERS: Array<{ name: string, create: Factory, routes: Route, symbol: string }> = [
  { name: 'fmp', create: createFmp, routes: FMP_ROUTES, symbol: 'MSFT' },
  { name: 'alphavantage', create: createAlphaVantage as Factory, routes: ALPHA_VANTAGE_ROUTES, symbol: 'IBM' },
  { name: 'polygon', create: createPolygon as Factory, routes: POLYGON_ROUTES, symbol: 'MSFT' },
]

function make(create: Factory, routes: Route, extra: Record<string, unknown> = {}) {
  const { fetch, calls } = fixtureFetch(routes)
  const provider = create({ apiKey: KEY, env: {}, fetch, now: () => NOW, ...extra })
  return { provider, calls }
}

/** Every warning printed while a test runs, to check no key reaches a log line. */
let warnings: string[] = []
beforeEach(() => {
  warnings = []
  vi.spyOn(console, 'warn').mockImplementation((...args: unknown[]) => {
    warnings.push(args.map(String).join(' '))
  })
  vi.spyOn(console, 'error').mockImplementation((...args: unknown[]) => {
    warnings.push(args.map(String).join(' '))
  })
})
afterEach(() => {
  vi.restoreAllMocks()
  expect(warnings.join('\n')).not.toContain(KEY)
})

/** The error a promise rejects with, checked to carry no key anywhere. */
async function failure(promise: Promise<unknown>): Promise<{ code: string, message: string }> {
  const error = await promise.then(() => null, (e: unknown) => e)
  expect(error, 'expected a failure').toBeInstanceOf(Error)
  const e = error as Error & { code: string }
  for (const text of [e.message, e.stack ?? '', JSON.stringify(e), String(e)]) expect(text).not.toContain(KEY)
  return { code: e.code, message: e.message }
}

describe('helpers', () => {
  it('reads only finite plain numbers', () => {
    expect(num('123.5')).toBe(123.5)
    expect(num(' -1e3 ')).toBe(-1000)
    expect(num(7)).toBe(7)
    for (const bad of ['None', '', '-', 'NaN', 'Infinity', '1,000', '0x10', null, undefined, {}, [], Number.NaN, Number.POSITIVE_INFINITY]) expect(num(bad), String(bad)).toBeNull()
  })

  it('scrubs keys, raw and URL-encoded, and key-like query parameters', () => {
    expect(scrubSecrets(`https://x/?apikey=${KEY}&a=1 and ${KEY} and ${encodeURIComponent('k/ey+12')}`, [KEY, 'k/ey+12']))
      .toBe('https://x/?apikey=[redacted]&a=1 and [redacted] and [redacted]')
    expect(scrubSecrets('token=abc&apiKey=def', [])).toBe('token=[redacted]&apiKey=[redacted]')
  })

  it('sums four consecutive quarters for TTM and refuses gaps', () => {
    const q = (end: string, revenue: number, cash: number) => ({ fiscalYear: null, period: 'Q', periodEnd: end, currency: 'USD', values: { revenue, cash } })
    const ttm = ttmFromQuarters([q('2024-03-31', 4, 40), q('2023-12-31', 3, 30), q('2023-09-30', 2, 20), q('2023-06-30', 1, 10), q('2023-03-31', 100, 0)])
    expect(ttm?.values).toEqual({ revenue: 10, cash: 40 })
    expect(ttm?.periodEnd).toBe('2024-03-31')
    expect(ttmFromQuarters([q('2024-03-31', 4, 0), q('2023-12-31', 3, 0), q('2023-06-30', 2, 0), q('2023-03-31', 1, 0)])).toBeNull()
    expect(ttmFromQuarters([q('2024-03-31', 4, 0)])).toBeNull()
  })

  it('picks the newest row or a fiscal year, and says no-data for missing fields', () => {
    const rows = [
      { fiscalYear: 2023, period: 'FY', periodEnd: '2023-12-31', currency: 'USD', values: { revenue: 2 } },
      { fiscalYear: 2024, period: 'FY', periodEnd: '2024-12-31', currency: 'USD', values: { revenue: 3 } },
    ]
    const args = { label: 'X', symbol: 'A', field: 'revenue' as const, period: 'annual' as const, rows }
    expect(pickFundamental({ ...args, fiscalYear: null })).toMatchObject({ value: 3, fiscalYear: 2024, periodEnd: '2024-12-31' })
    expect(pickFundamental({ ...args, fiscalYear: 2023 }).value).toBe(2)
    expect(() => pickFundamental({ ...args, fiscalYear: 2020 })).toThrow(/fiscal 2020/)
    expect(() => pickFundamental({ ...args, field: 'ebitda', fiscalYear: null })).toThrow(/no ebitda/)
  })

  it('validates FUNDAMENTAL requests', () => {
    expect(validateFundamentalRequest({ symbol: 'msft', field: 'Revenue' })).toEqual({ ok: true, params: { symbol: 'MSFT', field: 'revenue', period: 'annual', fiscalYear: null } })
    expect(validateFundamentalRequest({ symbol: 'MSFT', field: 'eps', period: 'quarter', fiscalYear: 2023 }).ok).toBe(true)
    for (const bad of [
      { symbol: 'MSFT', field: 'salary' }, { symbol: 'MSFT', field: 'eps', period: 'weekly' }, { symbol: 'MSFT', field: 'eps', fiscalYear: 20.5 },
      { symbol: 'MSFT', field: 'eps', period: 'ttm', fiscalYear: 2023 }, { symbol: 'MS FT', field: 'eps' }, { symbol: 'MSFT', field: 'eps', url: 'x' },
    ]) expect(validateFundamentalRequest(bad).ok, JSON.stringify(bad)).toBe(false)
  })
})

describe('the built app', () => {
  it('the dist check finds a MARKET_API_KEY value bundled by mistake, and names no value', () => {
    const dist = mkdtempSync(join(tmpdir(), 'market-dist-'))
    const value = 'MARKET-VALUE-0123456789'
    writeFileSync(join(dist, 'chunk.js'), `const k = "${value}"`)
    writeFileSync(join(dist, 'clean.js'), 'const k = 1')
    const before = process.env.MARKET_API_KEY
    process.env.MARKET_API_KEY = value
    try {
      const result = checkDist(dist)
      expect(result.ok).toBe(false)
      expect(result.scanned).toBe(2)
      expect(result.problems).toHaveLength(1)
      expect(result.problems.join('\n')).not.toContain(value)
    } finally {
      if (before === undefined) delete process.env.MARKET_API_KEY
      else process.env.MARKET_API_KEY = before
    }
  })
})

describe('outbound requests', () => {
  it('only goes to the provider\'s own host, over https', async () => {
    const { fetch, calls } = fixtureFetch(() => ({ body: {} }))
    const http = createHttp({ label: 'Test', hosts: ['api.example.com'], fetch })
    // A path that would change the host (user info) is refused before anything is sent.
    expect((await failure(http.getJson('@evil.example/steal'))).message).toMatch(/Refused to contact evil\.example/)
    expect(calls).toHaveLength(0)
    expect(http.allowUrl(new URL('https://api.example.com/x'))).toBe(true)
    for (const url of ['http://api.example.com/x', 'https://evil.example/x', 'https://api.example.com:8443/x', 'https://u:p@api.example.com/x']) expect(http.allowUrl(new URL(url)), url).toBe(false)
  })

  it('the guarded fetch refuses a first URL or a redirect off the allowed hosts', async () => {
    await expect(guardedFetch('https://evil.example/', { allowUrl: (url) => url.hostname === 'good.example' })).rejects.toMatchObject({ code: 'blocked' })
    // A local server that redirects to another host name: the redirect is refused before it is followed.
    const server: Server = createServer((_req, res) => res.writeHead(302, { location: `http://localhost:${(server.address() as AddressInfo).port}/next` }).end())
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
    try {
      const port = (server.address() as AddressInfo).port
      await expect(guardedFetch(`http://127.0.0.1:${port}/`, { allowPrivate: true, allowUrl: (url) => url.hostname === '127.0.0.1' })).rejects.toMatchObject({ code: 'blocked' })
    } finally {
      server.close()
    }
  })

  it('puts the key where each provider wants it', async () => {
    const fmp = make(createFmp, FMP_ROUTES)
    await fmp.provider.quote('MSFT')
    expect(new URL(fmp.calls[0].url).searchParams.get('apikey')).toBe(KEY)
    const av = make(createAlphaVantage as Factory, ALPHA_VANTAGE_ROUTES)
    await av.provider.quote('IBM')
    expect(new URL(av.calls[0].url).searchParams.get('apikey')).toBe(KEY)
    const polygon = make(createPolygon as Factory, POLYGON_ROUTES, { now: () => POLYGON_NOW })
    await polygon.provider.quote('MSFT')
    for (const call of polygon.calls) {
      expect(call.url).not.toContain(KEY)
      expect(call.headers.authorization).toBe(`Bearer ${KEY}`)
    }
    const fx = fixtureFetch(FRANKFURTER_ROUTES)
    await createFrankfurter({ env: {}, fetch: fx.fetch }).fx('EUR', 'USD', null)
    expect(fx.calls[0].url).toBe('https://api.frankfurter.dev/v1/latest?base=EUR&symbols=USD')
  })

  it('without a key every call is "not configured" and nothing is sent', async () => {
    for (const { create, routes, symbol } of ADAPTERS) {
      const { fetch, calls } = fixtureFetch(routes)
      const provider = create({ env: {}, fetch })
      expect(provider.configured).toBe(false)
      expect((await failure(provider.quote(symbol))).code).toBe('not-configured')
      expect(calls).toHaveLength(0)
    }
  })
})

describe.each(ADAPTERS)('$name: errors', ({ create, symbol }) => {
  it.each([
    [401, 'not-configured'], [402, 'not-configured'], [403, 'not-configured'], [404, 'not-found'], [429, 'rate-limited'], [500, 'upstream'], [503, 'upstream'], [418, 'upstream'],
  ])('HTTP %i → %s, with no key or raw text in the message', async (status, code) => {
    const { provider } = make(create, () => ({ status, body: { message: `raw provider text with ${KEY}`, error: KEY } }))
    const error = await failure(provider.quote(symbol))
    expect(error.code).toBe(code)
    expect(error.message).not.toMatch(/raw provider text/)
  })

  it('a provider that never answers times out', async () => {
    const { provider } = make(create, () => 'hang', { timeoutMs: 50 })
    expect(await failure(provider.quote(symbol))).toMatchObject({ code: 'upstream', message: expect.stringMatching(/too long/) })
  })

  it('an oversized answer is refused (by length header or by size read)', async () => {
    const big = JSON.stringify({ padding: 'x'.repeat(5000) })
    const byBody = make(create, () => ({ body: big }), { maxBytes: 1024 })
    expect(await failure(byBody.provider.quote(symbol))).toMatchObject({ code: 'upstream', message: expect.stringMatching(/larger than/) })
    const byHeader = make(create, () => ({ body: '{}', headers: { 'content-length': String(10 * 1024 * 1024) } }), { maxBytes: 1024 })
    expect(await failure(byHeader.provider.quote(symbol))).toMatchObject({ code: 'upstream', message: expect.stringMatching(/larger than/) })
  })

  it('an answer that is not JSON, or JSON of the wrong shape, is an error, not a crash', async () => {
    const html = make(create, () => ({ body: '<html>oops</html>' }))
    expect((await failure(html.provider.quote(symbol))).code).toBe('upstream')
    const wrong = make(create, () => ({ body: [1, 2, 3] }))
    expect(['not-found', 'upstream']).toContain((await failure(wrong.provider.quote(symbol))).code)
  })
})

describe('Financial Modeling Prep', () => {
  it('maps quotes, history, profiles and search strictly', async () => {
    const { provider } = make(createFmp, FMP_ROUTES)
    expect(await provider.quote('XNAS:MSFT')).toEqual({
      symbol: 'MSFT', name: 'Microsoft Corporation', currency: 'USD', price: 415.5, change: 4.93, changePercent: 0.012, volume: 21000000, marketCap: 3088000000000, asOf: '2024-11-30',
    })
    const history = await provider.history('MSFT', '2024-01-05', '2024-01-12', 0)
    // The malformed rows (bad date, NaN open) are dropped; oldest first.
    expect(history.rows.map((r) => r.date)).toEqual(['2024-01-08', '2024-01-09', '2024-01-10', '2024-01-11', '2024-01-12'])
    expect(history.rows[0]).toEqual({ date: '2024-01-08', open: 369.3, high: 375.2, low: 369.01, close: 374.69, volume: 23134000 })
    expect(history.name).toBe('Microsoft Corporation')
    const weekly = await provider.history('MSFT', '2024-01-08', '2024-01-12', 1)
    expect(weekly.rows).toEqual([{ date: '2024-01-08', open: 369.3, high: 390.68, low: 369.01, close: 388.47, volume: 23134000 + 20830000 + 25514200 + 27850800 + 21661100 }])
    const profile = await provider.profile('MSFT')
    expect(profile).toMatchObject({ exchange: 'XNAS', high52: 468.35, low52: 366.5, open: 410.2, high: 417.2, low: 409.1, previousClose: 410.57, pe: null })
    expect(Object.keys(profile)).not.toContain('extraFieldIgnored')
    expect(await provider.search('Microsoft')).toEqual([
      { symbol: 'MSFT', name: 'Microsoft Corporation', exchange: 'XNAS' },
      { symbol: 'MSF.DE', name: 'Microsoft Corporation', exchange: 'XETR' },
    ])
    expect((await failure(provider.quote('NOPE'))).code).toBe('not-found')
    expect((await failure(provider.history('NOPE', '2024-01-01', '2024-01-31', 0))).code).toBe('no-data')
  })

  it('exchange rates: latest from the quote, a day from the daily closes', async () => {
    const { provider } = make(createFmp, FMP_ROUTES)
    expect(await provider.fx('EUR', 'USD', null)).toEqual({ from: 'EUR', to: 'USD', rate: 1.0832, date: '2024-11-30' })
    expect(await provider.fx('EUR', 'USD', '2024-06-30')).toEqual({ from: 'EUR', to: 'USD', rate: 1.0705, date: '2024-06-28' })
    expect((await failure(provider.fx('ABC', 'USD', null))).code).toBe('not-found')
  })

  it('maps every fundamental field', async () => {
    const { provider } = make(createFmp, FMP_ROUTES)
    const value = async (field: typeof FUNDAMENTAL_FIELDS[number], period: 'annual' | 'quarter' | 'ttm' = 'annual', year: number | null = null) => (await provider.fundamentals('MSFT', field, period, year)).value
    expect(await value('revenue')).toBe(245122000000)
    expect(await value('revenue', 'annual', 2023)).toBe(211915000000)
    expect(await value('gross_profit')).toBe(171008000000)
    expect(await value('ebitda')).toBe(133009000000)
    expect(await value('operating_income')).toBe(109433000000)
    expect(await value('net_income')).toBe(88136000000)
    expect(await value('eps')).toBe(11.8)
    expect(await value('shares_out')).toBe(7469000000)
    expect(await value('total_assets')).toBe(512163000000)
    expect(await value('total_debt')).toBe(97852000000)
    expect(await value('cash')).toBe(18315000000)
    expect(await value('free_cash_flow')).toBe(74071000000)
    expect(await value('market_cap')).toBe(3322000000000)
    expect(await value('ev')).toBe(3401000000000)
    expect(await value('ev_ebitda')).toBe(25.57)
    expect(await value('pe')).toBe(37.69)
    expect(await value('revenue', 'quarter')).toBe(65585000000)
    // Fiscal 2024's last quarter in the answer (FMP's own fiscal year, not the calendar's).
    expect(await value('revenue', 'quarter', 2024)).toBe(64727000000)
    expect(await value('revenue', 'ttm')).toBe(65585000000 + 64727000000 + 61858000000 + 62020000000)
    expect(await value('pe', 'ttm')).toBe(34.9)
    expect(await value('ev', 'ttm')).toBe(3150000000000)
    expect(await provider.fundamentals('MSFT', 'revenue', 'annual', null)).toEqual({ symbol: 'MSFT', field: 'revenue', period: 'annual', fiscalYear: 2024, periodEnd: '2024-06-30', value: 245122000000, currency: 'USD' })
    expect((await failure(provider.fundamentals('MSFT', 'revenue', 'annual', 2015))).code).toBe('no-data')
    expect((await failure(provider.fundamentals('MSFT', 'total_debt', 'ttm', null))).code).toBe('no-data')
  })

  it('reads FMP\'s JSON error answers ("Error Message") as rate limits and refusals', async () => {
    const limited = make(createFmp, () => ({ body: { 'Error Message': 'Limit Reach . Please upgrade your plan' } }))
    expect((await failure(limited.provider.quote('MSFT'))).code).toBe('rate-limited')
    const badKey = make(createFmp, () => ({ status: 401, body: { 'Error Message': `Invalid API KEY ${KEY}` } }))
    expect(await failure(badKey.provider.quote('MSFT'))).toMatchObject({ code: 'not-configured', message: expect.stringMatching(/MARKET_API_KEY/) })
  })

  it('caches statements, so several fields of one statement cost one request', async () => {
    const { provider, calls } = make(createFmp, FMP_ROUTES)
    await provider.fundamentals('MSFT', 'revenue', 'annual', null)
    await provider.fundamentals('MSFT', 'net_income', 'annual', null)
    await provider.fundamentals('MSFT', 'eps', 'annual', null)
    expect(calls.filter((c) => c.url.includes('/income-statement'))).toHaveLength(1)
  })
})

describe('Alpha Vantage', () => {
  it('maps quotes, history (daily, monthly re-dated), profiles and search', async () => {
    const { provider } = make(createAlphaVantage as Factory, ALPHA_VANTAGE_ROUTES)
    expect(await provider.quote('IBM')).toEqual({
      symbol: 'IBM', name: 'IBM', currency: '', price: 169.68, change: 0.76, changePercent: 0.004499, volume: 3954780, marketCap: null, asOf: '2024-06-28',
    })
    const daily = await provider.history('IBM', '2024-06-25', '2024-06-30', 0)
    expect(daily.rows.map((r) => [r.date, r.close])).toEqual([['2024-06-26', 167.9], ['2024-06-27', 168.92], ['2024-06-28', 169.68]])
    const monthly = await provider.history('IBM', '2024-05-01', '2024-06-30', 2)
    expect(monthly.rows.map((r) => [r.date, r.close])).toEqual([['2024-05-01', 166.85], ['2024-06-01', 172.95]])
    expect(await provider.profile('IBM')).toMatchObject({
      name: 'International Business Machines', exchange: 'XNYS', currency: 'USD', price: 169.68, marketCap: 156000000000, high52: 199.18, low52: 135.87, pe: 19.1, previousClose: 168.92, lastTradeTime: '2024-06-28',
    })
    expect(await provider.search('IBM')).toEqual([
      { symbol: 'IBM', name: 'International Business Machines Corp', exchange: '' },
      { symbol: 'IBM.LON', name: 'International Business Machines Corp', exchange: '' },
    ])
    expect((await failure(provider.quote('NOPE'))).code).toBe('not-found')
    expect((await failure(provider.quote('INVALID'))).code).toBe('not-found')
  })

  it('exchange rates: realtime and daily', async () => {
    const { provider } = make(createAlphaVantage as Factory, ALPHA_VANTAGE_ROUTES)
    expect(await provider.fx('USD', 'JPY', null)).toEqual({ from: 'USD', to: 'JPY', rate: 160.86, date: '2024-06-28' })
    expect(await provider.fx('EUR', 'USD', '2024-06-30')).toEqual({ from: 'EUR', to: 'USD', rate: 1.0713, date: '2024-06-28' })
  })

  it('"Note" and "Information" answers are rate limits, premium endpoints "not configured"; the echoed key never leaks', async () => {
    const note = make(createAlphaVantage as Factory, () => ({ body: { Note: 'Thank you for using Alpha Vantage! Our standard API call frequency is 5 calls per minute.' } }))
    expect((await failure(note.provider.quote('IBM'))).code).toBe('rate-limited')
    // Alpha Vantage repeats the key in its daily-limit message.
    const info = make(createAlphaVantage as Factory, () => ({ body: { Information: `We have detected your API key as ${KEY} and our standard API rate limit is 25 requests per day.` } }))
    expect((await failure(info.provider.quote('IBM'))).code).toBe('rate-limited')
    const premium = make(createAlphaVantage as Factory, () => ({ body: { Information: 'This is a premium endpoint.' } }))
    expect((await failure(premium.provider.history('IBM', '2010-01-01', '2010-02-01', 0))).code).toBe('not-configured')
    const badKey = make(createAlphaVantage as Factory, () => ({ body: { 'Error Message': 'the parameter apikey is invalid or missing.' } }))
    expect((await failure(badKey.provider.quote('IBM'))).code).toBe('not-configured')
  })

  it('asks for the full daily series only when the range starts more than ~100 trading days ago', async () => {
    const { provider, calls } = make(createAlphaVantage as Factory, () => ({ body: { 'Time Series (Daily)': {} } }))
    await provider.history('IBM', '2024-11-01', '2024-12-13', 0).catch(() => undefined)
    await provider.history('IBM', '2020-01-01', '2020-02-01', 0).catch(() => undefined)
    expect(calls.map((c) => new URL(c.url).searchParams.get('outputsize'))).toEqual(['compact', 'full'])
  })

  it('maps every fundamental field it has', async () => {
    const { provider } = make(createAlphaVantage as Factory, ALPHA_VANTAGE_ROUTES)
    const value = async (field: typeof FUNDAMENTAL_FIELDS[number], period: 'annual' | 'quarter' | 'ttm' = 'annual', year: number | null = null) => (await provider.fundamentals('IBM', field, period, year)).value
    expect(await value('revenue')).toBe(61860000000)
    expect(await value('revenue', 'annual', 2022)).toBe(60530000000)
    expect(await value('gross_profit')).toBe(34300000000)
    expect(await value('ebitda')).toBe(14600000000)
    expect(await value('operating_income')).toBe(10300000000)
    expect(await value('net_income')).toBe(7502000000)
    expect(await value('eps')).toBe(9.62)
    expect(await value('shares_out')).toBe(916000000)
    expect(await value('total_assets')).toBe(135241000000)
    expect(await value('total_debt')).toBe(56548000000)
    expect(await value('total_debt', 'quarter')).toBe(56000000000)
    expect(await value('cash')).toBe(13068000000)
    expect(await value('free_cash_flow')).toBe(13931000000 - 1245000000)
    expect(await value('market_cap')).toBe(156000000000)
    expect(await value('pe', 'ttm')).toBe(19.1)
    expect(await value('ev_ebitda')).toBe(13.3)
    expect(await value('ev')).toBe(Math.round(13.3 * 14600000000))
    expect(await value('revenue', 'ttm')).toBe(14462000000 + 17381000000 + 14752000000 + 15475000000)
    expect(await provider.fundamentals('IBM', 'revenue', 'annual', null)).toMatchObject({ fiscalYear: 2023, periodEnd: '2023-12-31', currency: 'USD' })
    // "None" is missing, not zero.
    expect((await failure(provider.fundamentals('IBM', 'ebitda', 'annual', 2022))).code).toBe('no-data')
    expect((await failure(provider.fundamentals('IBM', 'market_cap', 'annual', 2022))).code).toBe('no-data')
    expect((await failure(provider.fundamentals('IBM', 'free_cash_flow', 'ttm', null))).code).toBe('no-data')
  })
})

describe('Polygon', () => {
  it('maps aggregates (New York dates), quotes, profiles and search', async () => {
    const { provider } = make(createPolygon as Factory, POLYGON_ROUTES, { now: () => POLYGON_NOW })
    const history = await provider.history('MSFT', '2024-01-08', '2024-01-12', 0)
    expect(history).toEqual({
      symbol: 'MSFT', name: 'Microsoft Corp', currency: 'USD',
      rows: [
        { date: '2024-01-08', open: 369.3, high: 375.2, low: 369.01, close: 374.69, volume: 23134000 },
        { date: '2024-01-09', open: 372.01, high: 375.99, low: 371.19, close: 375.79, volume: 20830000 },
        { date: '2024-01-10', open: 376.37, high: 384.17, low: 376.32, close: 382.77, volume: 25514200 },
      ],
    })
    const quote = await provider.quote('MSFT')
    expect(quote).toMatchObject({ name: 'Microsoft Corp', currency: 'USD', price: 382.77, marketCap: 3088000000000, asOf: '2024-01-10' })
    expect(quote.change).toBeCloseTo(6.98, 6)
    expect(await provider.profile('MSFT')).toMatchObject({ exchange: 'XNAS', price: 382.77, previousClose: 375.79, high52: 384.17, low52: 369.01, pe: null })
    expect(await provider.search('Microsoft')).toEqual([
      { symbol: 'MSFT', name: 'Microsoft Corp', exchange: 'XNAS' },
      { symbol: 'MSFU', name: 'Direxion Daily MSFT Bull 2X Shares', exchange: 'BATS' },
    ])
    expect(await provider.fx('EUR', 'USD', null)).toEqual({ from: 'EUR', to: 'USD', rate: 1.0715, date: '2024-06-28' })
    expect((await failure(provider.quote('NOPE'))).code).toBe('not-found')
  })

  it('maps fundamentals it has; #N/A for the rest; NOT_AUTHORIZED is "not configured"', async () => {
    const { provider } = make(createPolygon as Factory, POLYGON_ROUTES)
    expect(await provider.fundamentals('MSFT', 'revenue', 'annual', null)).toEqual({ symbol: 'MSFT', field: 'revenue', period: 'annual', fiscalYear: 2024, periodEnd: '2024-06-30', value: 245122000000, currency: 'USD' })
    expect((await provider.fundamentals('MSFT', 'revenue', 'annual', 2023)).value).toBe(211915000000)
    expect((await provider.fundamentals('MSFT', 'eps', 'annual', null)).value).toBe(11.8)
    expect((await provider.fundamentals('MSFT', 'net_income', 'annual', null)).value).toBe(88136000000)
    expect((await provider.fundamentals('MSFT', 'total_assets', 'annual', null)).value).toBe(512163000000)
    expect((await provider.fundamentals('MSFT', 'market_cap', 'ttm', null)).value).toBe(3088000000000)
    for (const field of ['ebitda', 'free_cash_flow', 'pe', 'ev', 'ev_ebitda'] as const) expect((await failure(provider.fundamentals('MSFT', field, 'annual', null))).code, field).toBe('no-data')
    expect((await failure(provider.fundamentals('MSFT', 'cash', 'annual', null))).code).toBe('no-data')
    expect((await failure(provider.fundamentals('MSFT', 'revenue', 'quarter', null))).code).toBe('not-configured')
  })
})

describe('Frankfurter', () => {
  it('latest and dated ECB rates; weekends take the Friday; unknown codes; nothing else', async () => {
    const { fetch } = fixtureFetch(FRANKFURTER_ROUTES)
    const provider = createFrankfurter({ env: {}, fetch })
    expect(provider.configured).toBe(true)
    expect(await provider.fx('EUR', 'USD', null)).toEqual({ from: 'EUR', to: 'USD', rate: 1.0505, date: '2024-12-13' })
    expect(await provider.fx('EUR', 'USD', '2024-06-29')).toEqual({ from: 'EUR', to: 'USD', rate: 1.0705, date: '2024-06-28' })
    expect((await failure(provider.fx('EUR', 'USD', '1990-01-02'))).code).toBe('no-data')
    expect((await failure(provider.fx('XXX', 'USD', null))).code).toBe('not-found')
    expect((await failure(provider.quote('MSFT'))).code).toBe('not-configured')
    expect((await failure(provider.fundamentals('MSFT', 'revenue', 'annual', null))).code).toBe('not-configured')
  })

  it('combines with an equity provider: rates from Frankfurter, the rest from the other', async () => {
    const fmp = make(createFmp, FMP_ROUTES)
    const fx = fixtureFetch(FRANKFURTER_ROUTES)
    const combined = combineProviders(fmp.provider, createFrankfurter({ env: {}, fetch: fx.fetch }))
    expect(combined.name).toBe('fmp')
    expect(combined.fxName).toBe('frankfurter')
    expect(await combined.fx!('EUR', 'USD', null)).toMatchObject({ rate: 1.0505 })
    expect((await combined.quote('MSFT')).price).toBe(415.5)
    expect(fx.calls).toHaveLength(1)
    expect(fmp.calls.some((c) => c.url.includes('EURUSD'))).toBe(false)
    // Also with no equity provider at all.
    const fxOnly = combineProviders(await loadMarketProvider({ name: 'none' }), createFrankfurter({ env: {}, fetch: fx.fetch }))
    expect(await fxOnly.fx!('USD', 'EUR', '2024-06-28')).toMatchObject({ rate: 0.9341 })
    await expect(fxOnly.quote('MSFT')).rejects.toMatchObject({ code: 'not-configured' })
  })

  it('.env.local: FX_PROVIDER is read by the server (and no other FX_ variable)', () => {
    const dir = mkdtempSync(join(tmpdir(), 'market-env-'))
    writeFileSync(join(dir, '.env.local'), 'FX_PROVIDER=frankfurter\nFX_OTHER=1\n')
    const before = process.env.FX_PROVIDER
    delete process.env.FX_PROVIDER
    try {
      expect(loadServerEnv(dir)).toEqual(['FX_PROVIDER'])
      expect(process.env.FX_PROVIDER).toBe('frankfurter')
      expect(process.env.FX_OTHER).toBeUndefined()
    } finally {
      if (before === undefined) delete process.env.FX_PROVIDER
      else process.env.FX_PROVIDER = before
    }
  })

  it('FX_PROVIDER in the environment: loaded next to MARKET_PROVIDER', async () => {
    const saved = { ...process.env }
    try {
      Object.assign(process.env, { MARKET_PROVIDER: 'fmp', MARKET_API_KEY: KEY, FX_PROVIDER: 'frankfurter' })
      delete process.env.MARKET_FAKE
      const provider = await providerFromEnv({ dev: false })
      expect(provider).toMatchObject({ name: 'fmp', fxName: 'frankfurter', configured: true, fxConfigured: true })
      process.env.FX_PROVIDER = '../evil'
      expect((await providerFromEnv({ dev: false })).fxName).toBeUndefined()
      expect(warnings.join('\n')).toMatch(/not a valid provider name/)
    } finally {
      for (const key of ['MARKET_PROVIDER', 'MARKET_API_KEY', 'FX_PROVIDER', 'MARKET_FAKE']) {
        if (saved[key] === undefined) delete process.env[key]
        else process.env[key] = saved[key]
      }
    }
  })
})

describe('the proxy with a real adapter', () => {
  let server: Server | null = null
  afterEach(() => {
    server?.close()
    server = null
  })

  async function start(provider: MarketProvider | Promise<MarketProvider>, extra: Partial<Parameters<typeof createMarketProxy>[0]> = {}) {
    const proxy = createMarketProxy({ provider, secrets: [KEY], ...extra })
    server = createServer((req, res) => {
      void proxy.handle(req, res).then((handled) => {
        if (!handled) res.writeHead(404).end()
      })
    })
    await new Promise<void>((resolve) => server!.listen(0, '127.0.0.1', resolve))
    const base = `http://127.0.0.1:${(server!.address() as AddressInfo).port}`
    const post = async (path: string, body: unknown) => {
      const response = await fetch(`${base}${path}`, { method: 'POST', headers: { 'content-type': 'application/json', origin: base }, body: JSON.stringify(body) })
      const text = await response.text()
      expect(text).not.toContain(KEY)
      return { status: response.status, json: JSON.parse(text) }
    }
    const status = async () => (await fetch(`${base}/api/market/status`, { headers: { origin: base } })).json()
    return { proxy, post, status }
  }

  it('answers FUNDAMENTAL, caches it per provider with a TTL, and counts calls and cache hits', async () => {
    let now = NOW
    const fmp = make(createFmp, FMP_ROUTES)
    const { post, status, proxy } = await start(fmp.provider, { now: () => now, fundamentalTtlMs: 1000 })
    const first = await post('/api/market/fundamental', { symbol: 'MSFT', field: 'revenue' })
    expect(first).toEqual({ status: 200, json: { ok: true, data: expect.objectContaining({ value: 245122000000, fiscalYear: 2024 }) } })
    await post('/api/market/fundamental', { symbol: 'MSFT', field: 'revenue' })
    expect(proxy.upstreamCalls).toBe(1)
    expect(await status()).toMatchObject({ provider: 'fmp', configured: true, fundamentals: true, callsToday: 1, cacheHits: 1, lastError: null })
    now += 1001
    await post('/api/market/fundamental', { symbol: 'MSFT', field: 'revenue' })
    expect(proxy.upstreamCalls).toBe(2)
    expect((await post('/api/market/fundamental', { symbol: 'MSFT', field: 'salary' })).status).toBe(400)
    expect((await post('/api/market/fundamental', { symbol: 'MSFT', field: 'ebitda', fiscalYear: 2015 })).json).toMatchObject({ ok: false, error: { code: 'no-data' } })
    expect((await status()).lastError).toMatchObject({ code: 'no-data' })
  })

  it('respects the rate limit for fundamentals too', async () => {
    const { post } = await start(make(createFmp, FMP_ROUTES).provider, { ratePerMinute: 1 })
    expect((await post('/api/market/fundamental', { symbol: 'MSFT', field: 'revenue' })).status).toBe(200)
    expect((await post('/api/market/fundamental', { symbol: 'MSFT', field: 'cash' })).status).toBe(429)
  })

  it('Test connection: one call each to stocks and exchange rates; failures scrubbed', async () => {
    const fmp = make(createFmp, FMP_ROUTES)
    const combined = combineProviders(fmp.provider, createFrankfurter({ env: {}, fetch: fixtureFetch(FRANKFURTER_ROUTES).fetch }))
    const { post, status } = await start(combined)
    expect(await post('/api/market/test', {})).toMatchObject({ status: 200, json: { ok: true, data: { provider: 'fmp', fxProvider: 'frankfurter', checked: ['stocks', 'exchange rates'] } } })
    expect(fmp.calls).toHaveLength(1)
    expect(await status()).toMatchObject({ provider: 'fmp', fxProvider: 'frankfurter', fxConfigured: true, callsToday: 2 })
    expect((await post('/api/market/test', { extra: 1 })).status).toBe(400)

    const refused = make(createFmp, () => ({ status: 401, body: { 'Error Message': `Invalid API KEY ${KEY}` } }))
    const second = await start(refused.provider)
    const answer = await second.post('/api/market/test', {})
    expect(answer).toMatchObject({ status: 503, json: { ok: false, error: { code: 'not-configured' } } })
    expect((await second.status()).lastError).toMatchObject({ code: 'not-configured' })
  })

  it('status and test with no provider', async () => {
    const { post, status } = await start(loadMarketProvider({ name: 'none' }))
    expect(await status()).toMatchObject({ provider: 'none', configured: false, fxProvider: 'none', fxConfigured: false, fundamentals: false, callsToday: 0 })
    expect((await post('/api/market/test', {})).json).toMatchObject({ ok: false, error: { code: 'not-configured' } })
  })

  it('a provider error carrying the key in its message is scrubbed on the way out', async () => {
    const leaky: MarketProvider = {
      name: 'leaky',
      quote: async () => {
        throw Object.assign(new Error(`failed for https://x/?apikey=${KEY}`), { code: 'upstream' })
      },
      history: async () => {
        throw new Error(KEY)
      },
    }
    const { post } = await start(leaky)
    expect((await post('/api/market/quote', { symbol: 'MSFT' })).json.error.message).toContain('[redacted]')
    expect((await post('/api/market/history', { symbol: 'MSFT', start: '2024-01-02' })).json.error.message).toBe('The market-data provider could not answer.')
  })

  it('the fake provider answers fundamentals deterministically', async () => {
    const fake = createFake({ today: () => '2026-12-15' })
    const a = await fake.fundamentals('MSFT', 'revenue', 'annual', null)
    expect(a).toMatchObject({ symbol: 'MSFT', fiscalYear: 2025, periodEnd: '2025-12-31', currency: 'USD' })
    expect((await fake.fundamentals('MSFT', 'revenue', 'annual', null)).value).toBe(a.value)
    expect((await fake.fundamentals('MSFT', 'revenue', 'ttm', null)).periodEnd).toBe('2026-09-30')
    await expect(fake.fundamentals('INVALID', 'revenue', 'annual', null)).rejects.toMatchObject({ code: 'not-found' })
    await expect(fake.fundamentals('MSFT', 'pe', 'annual', 2020)).rejects.toMatchObject({ code: 'no-data' })
  })
})
