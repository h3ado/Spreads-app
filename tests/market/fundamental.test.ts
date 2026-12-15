/**
 * =FUNDAMENTAL through the real formula engine headless, answered by the fake provider the way
 * the UI thread answers from the server (src/finance/market/host.ts).
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createProvider } from '../../server/market/providers/fake.mjs'
import { type MarketHost, resetMarketFunctions, setLocalMarketHost } from '../../src/finance/market/functions'
import { fundamentalField, fundamentalPeriod, isEntryData, type MarketEntry, type MarketRequest, requestKey, requestOfKey } from '../../src/finance/market/protocol'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const TODAY = '2026-12-15'

function fakeHost() {
  const provider = createProvider({ today: () => TODAY })
  const requests: MarketRequest[] = []
  const host: MarketHost = {
    async request(_unitId, _key, request) {
      requests.push(request)
      if (request.kind !== 'fundamental') return { state: 'error', code: 'invalid-request', message: 'unexpected' }
      try {
        const data = await provider.fundamentals(request.symbol, request.field, request.period, request.fiscalYear)
        return { state: 'done', data, fetchedAt: 0 } satisfies MarketEntry
      } catch (error) {
        const e = error as { code?: string; message: string }
        return { state: 'error', code: (e.code ?? 'upstream') as never, message: e.message }
      }
    },
  }
  return { host, requests, provider }
}

async function settle(engine: HeadlessEngine, stored: () => number, count: number) {
  await vi.waitFor(() => expect(stored()).toBeGreaterThanOrEqual(count))
  engine.univerAPI.getFormula().executeCalculation()
  await engine.set({})
  await new Promise((r) => setTimeout(r, 50))
}

describe('FUNDAMENTAL arguments', () => {
  it('reads fields and periods as typed, with a few aliases', () => {
    expect(fundamentalField('Revenue')).toBe('revenue')
    expect(fundamentalField('net income')).toBe('net_income')
    expect(fundamentalField('EV/EBITDA')).toBe('ev_ebitda')
    expect(fundamentalField('FCF')).toBe('free_cash_flow')
    expect(fundamentalField('salary')).toBeNull()
    expect(fundamentalPeriod('')).toBe('annual')
    expect(fundamentalPeriod('Quarterly')).toBe('quarter')
    expect(fundamentalPeriod('LTM')).toBe('ttm')
    expect(fundamentalPeriod('weekly')).toBeNull()
  })

  it('keys round-trip and answers are checked', () => {
    const request: MarketRequest = { kind: 'fundamental', symbol: 'MSFT', field: 'eps', period: 'quarter', fiscalYear: 2024 }
    expect(requestOfKey(requestKey(request))).toEqual(request)
    expect(requestOfKey(JSON.stringify(['fundamental', 'MSFT', 'salary', 'annual', null]))).toBeNull()
    expect(isEntryData(request, { symbol: 'MSFT', value: 1, fiscalYear: 2024, currency: 'USD' })).toBe(true)
    expect(isEntryData(request, { symbol: 'MSFT', value: Number.NaN, fiscalYear: null, currency: null })).toBe(false)
    expect(isEntryData(request, { symbol: 'MSFT', value: '1', fiscalYear: null, currency: null })).toBe(false)
  })
})

describe('FUNDAMENTAL in the formula engine', () => {
  afterEach(() => resetMarketFunctions())

  it('returns the fake provider\'s figures for each period and fiscal year, asking once per request', async () => {
    const engine = createHeadlessEngine()
    const { host, requests, provider } = fakeHost()
    let stored = 0
    setLocalMarketHost(host, () => stored++)
    await engine.set({
      A1: '=FUNDAMENTAL("MSFT","revenue")',
      A2: '=FUNDAMENTAL("msft","Net Income","annual",2020)',
      A3: '=FUNDAMENTAL("MSFT","eps","quarter")',
      A4: '=FUNDAMENTAL("MSFT","revenue","ttm")',
      A5: '=FUNDAMENTAL("MSFT","market_cap")',
      A6: '=FUNDAMENTAL("MSFT","revenue",,2019)',
      A7: '=FUNDAMENTAL("MSFT","revenue")*2',
    })
    expect(engine.get('A1')).toBe('#GETTING_DATA')
    await settle(engine, () => stored, 6)
    const expected = async (field: Parameters<typeof provider.fundamentals>[1], period: Parameters<typeof provider.fundamentals>[2], year: number | null) => (await provider.fundamentals('MSFT', field, period, year)).value
    expect(engine.get('A1')).toBe(await expected('revenue', 'annual', null))
    expect(engine.get('A2')).toBe(await expected('net_income', 'annual', 2020))
    expect(engine.get('A3')).toBe(await expected('eps', 'quarter', null))
    expect(engine.get('A4')).toBe(await expected('revenue', 'ttm', null))
    expect(engine.get('A5')).toBe(await expected('market_cap', 'annual', null))
    expect(engine.get('A6')).toBe(await expected('revenue', 'annual', 2019))
    expect(engine.get('A7')).toBe(2 * (await expected('revenue', 'annual', null)))
    // A1 and A7 share one request.
    expect(requests.filter((r) => r.kind === 'fundamental' && r.field === 'revenue' && r.period === 'annual' && r.fiscalYear === null)).toHaveLength(1)
    expect(requests).toHaveLength(6)
    engine.dispose()
  })

  it('spills over a range of tickers or fields', async () => {
    const engine = createHeadlessEngine()
    const { host, provider } = fakeHost()
    let stored = 0
    setLocalMarketHost(host, () => stored++)
    await engine.set({ A1: 'MSFT', A2: 'AAPL', B1: '=FUNDAMENTAL(A1:A2,"revenue")' })
    await settle(engine, () => stored, 2)
    expect(engine.get('B1')).toBe((await provider.fundamentals('MSFT', 'revenue', 'annual', null)).value)
    expect(engine.get('B2')).toBe((await provider.fundamentals('AAPL', 'revenue', 'annual', null)).value)
    engine.dispose()
  })

  it('#VALUE! for bad arguments without asking; #N/A for what the provider lacks', async () => {
    const engine = createHeadlessEngine()
    const { host, requests } = fakeHost()
    let stored = 0
    setLocalMarketHost(host, () => stored++)
    const bad = ['=FUNDAMENTAL("MS FT","revenue")', '=FUNDAMENTAL("MSFT","salary")', '=FUNDAMENTAL("MSFT","revenue","weekly")', '=FUNDAMENTAL("MSFT","revenue","ttm",2023)', '=FUNDAMENTAL("MSFT","revenue","annual",2023.5)', '=FUNDAMENTAL("MSFT","revenue","annual",1800)']
    await engine.set(Object.fromEntries(bad.map((formula, i) => [`A${i + 1}`, formula])))
    for (let i = 1; i <= bad.length; i++) expect(engine.get(`A${i}`), bad[i - 1]).toBe('#VALUE!')
    expect(requests).toHaveLength(0)
    await engine.set({ C1: '=FUNDAMENTAL("INVALID","revenue")', C2: '=FUNDAMENTAL("MSFT","revenue","annual",1990)', C3: '=FUNDAMENTAL("MSFT","pe","annual",2020)' })
    await settle(engine, () => stored, 3)
    expect([engine.get('C1'), engine.get('C2'), engine.get('C3')]).toEqual(['#N/A', '#N/A', '#N/A'])
    engine.dispose()
  })
})
