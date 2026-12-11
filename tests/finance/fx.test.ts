import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import type { Injector, IWorkbookData } from '@univerjs/presets'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createMarketProxy, loadMarketProvider } from '../../server/market-proxy.mjs'
import { createProvider } from '../../server/market/providers/fake.mjs'
import { createProvider as createNone } from '../../server/market/providers/none.mjs'
import { checkCurrency, validateFxRequest } from '../../server/market/validate.mjs'
import { type MarketHost, resetMarketFunctions, setLocalMarketHost } from '../../src/finance/market/functions'
import { MarketDataHost } from '../../src/finance/market/host'
import { type FxRate, isEntryData, type MarketEntry, type MarketRequest, requestKey, requestOfKey } from '../../src/finance/market/protocol'
import { FinanceStore, readFinanceState } from '../../src/finance/store'
import { FileReport } from '../../src/io/index'
import { exportWorkbook, readParts } from '../io/helpers'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const TODAY = '2026-12-09'

let server: Server | null = null
let engine: HeadlessEngine | null = null
afterEach(() => {
  server?.close()
  server = null
  engine?.dispose()
  engine = null
  resetMarketFunctions()
})

/** Answers FX requests the way the UI thread does, from a provider (fake or none). */
function providerHost(provider: { fx: (from: string, to: string, date: string | null) => Promise<unknown> }) {
  const requests: MarketRequest[] = []
  const host: MarketHost = {
    async request(_unitId, _key, request) {
      requests.push(request)
      if (request.kind !== 'fx') throw new Error('only fx here')
      try {
        return { state: 'done', data: await provider.fx(request.from, request.to, request.date) as FxRate, fetchedAt: 0 } satisfies MarketEntry
      } catch (error) {
        const e = error as { code?: string; message: string }
        return { state: 'error', code: (e.code ?? 'upstream') as never, message: e.message }
      }
    },
  }
  return { host, requests }
}

async function settle(e: HeadlessEngine, stored: () => number, count: number) {
  await vi.waitFor(() => expect(stored()).toBeGreaterThanOrEqual(count))
  e.univerAPI.getFormula().executeCalculation()
  await e.set({})
  await new Promise((r) => setTimeout(r, 50))
}

describe('fake provider exchange rates', () => {
  const fake = createProvider({ today: () => TODAY })

  it('gives the same rate for the same pair and day, and the inverse the other way', async () => {
    const a = await fake.fx('USD', 'EUR', '2024-06-28')
    const b = await fake.fx('USD', 'EUR', '2024-06-28')
    expect(a).toEqual(b)
    expect(a).toMatchObject({ from: 'USD', to: 'EUR', date: '2024-06-28' })
    expect(a.rate).toBeGreaterThan(0.8)
    expect(a.rate).toBeLessThan(1.05)
    const back = await fake.fx('EUR', 'USD', '2024-06-28')
    expect(back.rate * a.rate).toBeCloseTo(1, 4)
    // Cross rates go through the dollar.
    const eurGbp = await fake.fx('EUR', 'GBP', '2024-06-28')
    const usdGbp = await fake.fx('USD', 'GBP', '2024-06-28')
    expect(eurGbp.rate).toBeCloseTo(usdGbp.rate / a.rate, 4)
    // Rates move from day to day.
    expect((await fake.fx('USD', 'EUR', '2024-09-02')).rate).not.toBe(a.rate)
  })

  it('uses Friday on weekends, today for the latest rate, and has nothing outside its range', async () => {
    expect((await fake.fx('USD', 'JPY', '2024-06-29')).date).toBe('2024-06-28')
    expect((await fake.fx('USD', 'JPY', '2024-06-30')).rate).toBe((await fake.fx('USD', 'JPY', '2024-06-28')).rate)
    // 2026-12-09 is a Wednesday.
    expect((await fake.fx('USD', 'JPY', null)).date).toBe(TODAY)
    expect((await fake.fx('USD', 'JPY', '2030-01-01')).date).toBe(TODAY)
    await expect(fake.fx('USD', 'JPY', '1999-06-01')).rejects.toMatchObject({ code: 'no-data' })
    await expect(fake.fx('USD', 'XYZ', null)).rejects.toMatchObject({ code: 'not-found', message: 'Unknown currency XYZ.' })
  })

  it('the none provider refuses with the not-configured message', async () => {
    await expect(createNone().fx('USD', 'EUR', null)).rejects.toMatchObject({ code: 'not-configured', message: expect.stringContaining('docs/market-data.md') })
  })
})

describe('fx request validation', () => {
  it('takes two different three-letter codes and an optional ISO date', () => {
    expect(checkCurrency(' eur ')).toEqual({ ok: true, value: 'EUR' })
    for (const bad of ['EURO', 'E1R', '', 'US', 12, null]) expect(checkCurrency(bad).ok, String(bad)).toBe(false)
    expect(validateFxRequest({ from: 'usd', to: 'eur' })).toEqual({ ok: true, params: { from: 'USD', to: 'EUR', date: null } })
    expect(validateFxRequest({ from: 'USD', to: 'EUR', date: '2024-06-28' })).toEqual({ ok: true, params: { from: 'USD', to: 'EUR', date: '2024-06-28' } })
    expect(validateFxRequest({ from: 'USD', to: 'USD' }).ok).toBe(false)
    expect(validateFxRequest({ from: 'USD', to: 'EUR', date: '2024-02-30' }).ok).toBe(false)
    expect(validateFxRequest({ from: 'USD', to: 'EUR', date: '28/06/2024' }).ok).toBe(false)
    expect(validateFxRequest({ from: 'USD', to: 'EUR', amount: 5 }).ok).toBe(false)
    expect(validateFxRequest(['USD', 'EUR']).ok).toBe(false)
  })
})

describe('fx route', () => {
  async function start(provider: Parameters<typeof createMarketProxy>[0]['provider'], options: Partial<Parameters<typeof createMarketProxy>[0]> = {}) {
    const proxy = createMarketProxy({ provider, ...options })
    server = createServer((req, res) => {
      void proxy.handle(req, res).then((handled) => {
        if (!handled) res.writeHead(404).end()
      })
    })
    await new Promise<void>((resolve) => server!.listen(0, '127.0.0.1', resolve))
    const base = `http://127.0.0.1:${(server!.address() as AddressInfo).port}`
    const post = (body: unknown, headers: Record<string, string> = {}) => fetch(`${base}/api/market/fx`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', origin: base, ...headers },
      body: typeof body === 'string' ? body : JSON.stringify(body),
    })
    return { proxy, post }
  }

  it('answers rates, validates, caches and keeps to the origin rules', async () => {
    const provider = createProvider({ today: () => TODAY })
    let now = 0
    const { proxy, post } = await start(provider, { now: () => now })
    const answer = await post({ from: 'usd', to: 'gbp', date: '2024-06-29' })
    expect(answer.status).toBe(200)
    expect(await answer.json()).toEqual({ ok: true, data: await createProvider({ today: () => TODAY }).fx('USD', 'GBP', '2024-06-29') })
    expect((await post({ from: 'USD', to: 'GBP', date: '2024-06-29' })).status).toBe(200)
    expect(proxy.upstreamCalls).toBe(1)
    // A latest rate is kept a minute, a dated one ten.
    await post({ from: 'USD', to: 'GBP' })
    now = 120_000
    await post({ from: 'USD', to: 'GBP' })
    await post({ from: 'USD', to: 'GBP', date: '2024-06-29' })
    expect(proxy.upstreamCalls).toBe(3)

    for (const bad of [{ from: 'USD' }, { from: 'USD', to: 'USD' }, { from: 'US', to: 'EUR' }, { from: 'USD', to: 'EUR', date: 'soon' }, { from: 'USD', to: 'EUR', url: 'x' }]) {
      const response = await post(bad)
      expect(response.status, JSON.stringify(bad)).toBe(400)
      expect(await response.json()).toMatchObject({ ok: false, error: { code: 'invalid-request' } })
    }
    expect((await post('{nope')).status).toBe(400)
    expect((await post({ from: 'USD', to: 'EUR' }, { origin: 'https://evil.example' })).status).toBe(403)
    const unknown = await post({ from: 'USD', to: 'XYZ' })
    expect(unknown.status).toBe(404)
    expect(await unknown.json()).toMatchObject({ error: { code: 'not-found', message: 'Unknown currency XYZ.' } })
  })

  it('says when no provider is configured, or when the provider has no exchange rates', async () => {
    const none = await start(loadMarketProvider({ name: 'none' }))
    const response = await none.post({ from: 'USD', to: 'EUR' })
    expect(response.status).toBe(503)
    expect(await response.json()).toMatchObject({ error: { code: 'not-configured', message: expect.stringContaining('docs/market-data.md') } })
    server?.close()
    const stocksOnly = await start({ name: 'stocks-only', history: async () => { throw new Error('x') }, quote: async () => { throw new Error('x') } })
    expect(await (await stocksOnly.post({ from: 'USD', to: 'EUR' })).json()).toMatchObject({ error: { code: 'not-configured', message: expect.stringContaining('no exchange rates') } })
  })
})

describe('FXRATE and FXCONVERT in the formula engine', () => {
  it('returns rates and converted amounts, latest and dated, asking once per pair and day', async () => {
    engine = createHeadlessEngine()
    const fake = createProvider({ today: () => TODAY })
    const { host, requests } = providerHost(fake)
    let stored = 0
    setLocalMarketHost(host, () => stored++)
    await engine.set({
      A1: '=FXRATE("usd","eur")',
      A2: '=FXRATE("USD","EUR","2024-06-28")',
      A3: '=FXCONVERT(100,"USD","EUR","2024-06-28")',
      A4: '=FXCONVERT(250,"usd","EUR",DATE(2024,6,28))',
      A5: '=FXRATE("EUR","EUR")',
      A6: '=FXCONVERT(10,"GBP","GBP","2024-06-28")',
    })
    expect(engine.get('A1')).toBe('#GETTING_DATA')
    await settle(engine, () => stored, 2)
    const latest = (await fake.fx('USD', 'EUR', null)).rate
    const dated = (await fake.fx('USD', 'EUR', '2024-06-28')).rate
    expect(engine.get('A1')).toBe(latest)
    expect(engine.get('A2')).toBe(dated)
    expect(engine.get('A3')).toBeCloseTo(100 * dated, 9)
    expect(engine.get('A4')).toBeCloseTo(250 * dated, 9)
    expect(engine.get('A5')).toBe(1)
    expect(engine.get('A6')).toBe(10)
    // Two keys (latest and 2024-06-28), each asked once; the same currency asks nothing.
    expect(requests.map(requestKey).sort()).toEqual(['["fx","USD","EUR","2024-06-28"]', '["fx","USD","EUR",null]'])
    // Recalculating does not ask again: answers stay until a refresh.
    await engine.set({ B1: 5 })
    engine.univerAPI.getFormula().executeCalculation()
    await engine.set({})
    expect(requests).toHaveLength(2)
  })

  it('spills over ranges of amounts and dates', async () => {
    engine = createHeadlessEngine()
    const fake = createProvider({ today: () => TODAY })
    const { host } = providerHost(fake)
    let stored = 0
    setLocalMarketHost(host, () => stored++)
    await engine.set({ A1: 10, A2: 20, A3: 30, B1: '2024-06-03', B2: '2024-06-04', B3: '2024-06-05', C1: '=FXCONVERT(A1:A3,"USD","JPY",B1:B3)' })
    await settle(engine, () => stored, 3)
    const rates = await Promise.all(['2024-06-03', '2024-06-04', '2024-06-05'].map(async (day) => (await fake.fx('USD', 'JPY', day)).rate))
    const column = engine.getRange('C1:C3').map((row) => row[0] as number)
    column.forEach((value, i) => expect(value).toBeCloseTo([10, 20, 30][i] * rates[i], 6))
  })

  it('gives #VALUE! for malformed codes and dates, and #N/A with a message without a provider', async () => {
    engine = createHeadlessEngine()
    const { host, requests } = providerHost(createNone())
    let stored = 0
    setLocalMarketHost(host, () => stored++)
    await engine.set({ A1: '=FXRATE("EURO","USD")', A2: '=FXRATE("EUR","USD","not a date")', A3: '=FXCONVERT("x","EUR","USD")', A4: '=FXRATE("EUR","USD")' })
    await settle(engine, () => stored, 1)
    expect(engine.getRange('A1:A3').map((row) => row[0])).toEqual(['#VALUE!', '#VALUE!', '#VALUE!'])
    expect(engine.get('A4')).toBe('#N/A')
    expect(requests).toHaveLength(1)
  })

  it('the UI-thread host keeps rates with the workbook and explains a failure on the cell', async () => {
    engine = createHeadlessEngine()
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    const store = new FinanceStore(injector)
    const fake = createProvider({ today: () => TODAY })
    let fail = false
    const calls: string[] = []
    const fetcher = async (url: string, init: RequestInit) => {
      calls.push(url)
      if (fail) return new Response(JSON.stringify({ ok: false, error: { code: 'not-configured', message: 'Market data provider not configured — see docs/market-data.md' } }), { status: 503 })
      const body = JSON.parse(String(init.body))
      return new Response(JSON.stringify({ ok: true, data: await fake.fx(body.from, body.to, body.date ?? null) }), { status: 200 })
    }
    const host = new MarketDataHost({ store, fetch: fetcher as never })
    const key = requestKey({ kind: 'fx', from: 'USD', to: 'CHF', date: '2024-06-28' })
    expect(await host.request('wb', key)).toMatchObject({ state: 'done', data: { from: 'USD', to: 'CHF', date: '2024-06-28' } })
    expect(await host.request('wb', key)).toMatchObject({ state: 'done' })
    expect(calls).toEqual(['/api/market/fx'])
    // Saved and read back like any market answer.
    expect(Object.keys(readFinanceState(JSON.parse(JSON.stringify(store.get('wb')))).market)).toEqual([key])
    expect(requestOfKey(key)).toEqual({ kind: 'fx', from: 'USD', to: 'CHF', date: '2024-06-28' })
    expect(isEntryData({ kind: 'fx', from: 'USD', to: 'CHF', date: null }, { from: 'USD', to: 'CHF', date: 'x', rate: -1 })).toBe(false)

    fail = true
    const latest = requestKey({ kind: 'fx', from: 'USD', to: 'CHF', date: null })
    host.used({ key: latest, unitId: 'wb', sheetId: 's1', row: 0, column: 0 })
    expect(await host.request('wb', latest)).toMatchObject({ state: 'error', code: 'not-configured' })
    expect(host.problemAt('wb', 's1', 0, 0)).toContain('docs/market-data.md')
  })
})

describe('xlsx export of FX functions', () => {
  it('writes FXRATE and FXCONVERT as their values with a report line', async () => {
    const workbook = {
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'S', cellData: { 0: { 0: { f: '=FXRATE("USD","EUR")', v: 0.92, t: 2 }, 1: { f: '=FXCONVERT(100,"USD","EUR")', v: 92, t: 2 } } } } },
    } as unknown as IWorkbookData
    const report = new FileReport()
    const parts = await readParts(await exportWorkbook(workbook, report))
    const sheetXml = await parts.text('xl/worksheets/sheet1.xml')
    expect(sheetXml).toMatch(/<c r="A1"[^>]*><v>0\.92<\/v><\/c>/)
    expect(sheetXml).toMatch(/<c r="B1"[^>]*><v>92<\/v><\/c>/)
    expect(sheetXml).not.toContain('FX')
    expect(report.items.map((item) => item.message).join('\n')).toContain('FXRATE')
  })
})
