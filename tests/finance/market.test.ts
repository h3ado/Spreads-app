import { afterEach, describe, expect, it, vi } from 'vitest'
import { createProvider } from '../../server/market/providers/fake.mjs'
import { type MarketHost, resetMarketFunctions, setLocalMarketHost } from '../../src/finance/market/functions'
import {
  historyGrid, isoToSerial, type MarketEntry, type MarketRequest, parseDateText, periodStart, quoteField, requestKey, serialToIso,
} from '../../src/finance/market/protocol'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const TODAY = '2026-12-09'

/** A host that answers from the fake provider, the way the UI thread answers from the server. */
function fakeHost() {
  const provider = createProvider({ today: () => TODAY })
  const requests: MarketRequest[] = []
  const host: MarketHost = {
    async request(_unitId, _key, request) {
      requests.push(request)
      try {
        const data = request.kind === 'history'
          ? await provider.history(request.symbol, request.start, request.end, request.interval)
          : await provider.quote((request as { symbol: string }).symbol)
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

describe('market data helpers', () => {
  it('converts dates both ways and reads typed dates', () => {
    expect(serialToIso(45292)).toBe('2024-01-01')
    expect(isoToSerial('2024-01-01')).toBe(45292)
    expect(parseDateText('1/15/2024')).toBe(isoToSerial('2024-01-15'))
    expect(parseDateText('2024-01-15')).toBe(isoToSerial('2024-01-15'))
    expect(parseDateText('Jan 15, 2024')).toBe(isoToSerial('2024-01-15'))
    expect(parseDateText('15 Jan 2024')).toBe(isoToSerial('2024-01-15'))
    expect(parseDateText('2/30/2024')).toBeNull()
    expect(parseDateText('soon')).toBeNull()
  })

  it('starts weekly rows on Monday and monthly rows on the 1st', () => {
    expect(periodStart('2024-01-17', 1)).toBe('2024-01-15')
    expect(periodStart('2024-01-15', 1)).toBe('2024-01-15')
    expect(periodStart('2019-12-31', 2)).toBe('2019-12-01')
    expect(periodStart('2024-01-17', 0)).toBe('2024-01-17')
  })

  it('reads quote fields by name or number', () => {
    expect(quoteField('')).toBe('price')
    expect(quoteField('Change Percent')).toBe('changePercent')
    expect(quoteField('marketcap')).toBe('marketCap')
    expect(quoteField(3)).toBe('volume')
    expect(quoteField('bid')).toBeNull()
  })

  it('lays out headers, identifier and properties in the order given', () => {
    const history = { symbol: 'MSFT', name: 'Microsoft', currency: 'USD', rows: [{ date: '2024-01-02', open: 1, high: 3, low: 0.5, close: 2, volume: 100 }] }
    expect(historyGrid(history, 1, [0, 1])).toEqual([['Date', 'Close'], [45293, 2]])
    expect(historyGrid(history, 0, [5, 3, 4])).toEqual([[100, 3, 0.5]])
    expect(historyGrid(history, 2, [1, 2])).toEqual([['Microsoft (MSFT)', null], ['Close', 'Open'], [2, 1]])
  })
})

describe('STOCKHISTORY and STOCKQUOTE in the formula engine', () => {
  afterEach(() => resetMarketFunctions())

  it('spills dates and closes under a header row, oldest first, and asks only once', async () => {
    const engine = createHeadlessEngine()
    const { host, requests } = fakeHost()
    let stored = 0
    setLocalMarketHost(host, () => stored++)
    await engine.set({ A1: '=STOCKHISTORY("msft", "2024-01-08", "2024-01-12")' })
    expect(engine.get('A1')).toBe('#GETTING_DATA')
    await settle(engine, () => stored, 1)
    const rows = engine.getRange('A1:B7')
    expect(rows[0]).toEqual(['Date', 'Close'])
    // Monday 8 to Friday 12 January 2024: five trading days.
    expect(rows.slice(1, 6).map((row) => row[0])).toEqual([45299, 45300, 45301, 45302, 45303])
    expect(rows.slice(1, 6).every((row) => typeof row[1] === 'number')).toBe(true)
    expect(rows[6]).toEqual([null, null])
    expect(requests).toEqual([{ kind: 'history', symbol: 'MSFT', start: '2024-01-08', end: '2024-01-12', interval: 0 }])
    // Editing elsewhere recalculates without asking the server again.
    await engine.set({ D1: 5 })
    engine.univerAPI.getFormula().executeCalculation()
    await new Promise((r) => setTimeout(r, 50))
    expect(requests).toHaveLength(1)
    engine.dispose()
  })

  it('returns the chosen properties, no headers, weekly and monthly periods', async () => {
    const engine = createHeadlessEngine()
    const { host, provider } = fakeHost()
    let stored = 0
    setLocalMarketHost(host, () => stored++)
    await engine.set({
      A1: '=STOCKHISTORY("XNAS:ABC", DATE(2024,1,10), DATE(2024,3,20), 2, 0, 0, 2, 5)',
      F1: '=STOCKHISTORY("ABC", DATE(2024,1,17), DATE(2024,1,31), 1, 2, 0, 1)',
      J1: '=STOCKHISTORY("ABC", DATE(2024,1,8))',
    })
    await settle(engine, () => stored, 3)
    const monthly = engine.getRange('A1:C4')
    expect(monthly.map((row) => row[0])).toEqual([isoToSerial('2024-01-01'), isoToSerial('2024-02-01'), isoToSerial('2024-03-01'), null])
    const daily = await provider.history('XNAS:ABC', '2024-01-01', '2024-01-31', 0)
    expect(monthly[0][1]).toBe(daily.rows[0].open)
    expect(monthly[0][2]).toBe(daily.rows.reduce((sum, bar) => sum + bar.volume, 0))
    const weekly = engine.getRange('F1:G6')
    expect(weekly[0][0]).toBe('ABC Corp (fake data) (ABC)')
    expect(weekly[1]).toEqual(['Date', 'Close'])
    // The week of the 17th starts on Monday the 15th: the first row is earlier than start_date.
    expect(weekly.slice(2, 5).map((row) => row[0])).toEqual([isoToSerial('2024-01-15'), isoToSerial('2024-01-22'), isoToSerial('2024-01-29')])
    expect(weekly[5]).toEqual([null, null])
    // end_date defaults to start_date: one day.
    expect(engine.getRange('J1:K3')).toEqual([['Date', 'Close'], [isoToSerial('2024-01-08'), expect.any(Number)], [null, null]])
    engine.dispose()
  })

  it('gives #VALUE! for bad arguments without asking anything', async () => {
    const engine = createHeadlessEngine()
    const { host, requests } = fakeHost()
    setLocalMarketHost(host)
    const bad = [
      '=STOCKHISTORY("", "2024-01-01")',
      '=STOCKHISTORY("MS FT", "2024-01-01")',
      '=STOCKHISTORY("MSFT", "not a date")',
      '=STOCKHISTORY("MSFT", "2024-01-10", "2024-01-01")',
      '=STOCKHISTORY("MSFT", "2024-01-01", , 3)',
      '=STOCKHISTORY("MSFT", "2024-01-01", , 0, 3)',
      '=STOCKHISTORY("MSFT", "2024-01-01", , 0, 1, 6)',
      '=STOCKHISTORY("MSFT", "2024-01-01", , 0, 1, -1)',
      '=STOCKHISTORY("MSFT", "1980-01-01", "2024-01-01", 0)',
      '=STOCKQUOTE("MSFT", "bid")',
      '=STOCKQUOTE("")',
    ]
    expect(await engine.evaluateAll(bad)).toEqual(bad.map(() => '#VALUE!'))
    expect(requests).toEqual([])
    // Too few arguments is Excel's #N/A for a function call; too many is refused by the parser.
    expect(await engine.evaluate('=STOCKHISTORY("MSFT")')).toMatch(/^#/)
    engine.dispose()
  })

  it('shows #N/A for unknown symbols and when nothing can answer', async () => {
    const engine = createHeadlessEngine()
    expect(await engine.evaluate('=STOCKQUOTE("MSFT")')).toBe('#N/A')
    resetMarketFunctions()
    const { host } = fakeHost()
    let stored = 0
    setLocalMarketHost(host, () => stored++)
    await engine.set({ A1: '=STOCKHISTORY("INVALID", "2024-01-08")', A2: '=STOCKHISTORY("MSFT", "2024-01-06")' })
    await settle(engine, () => stored, 2)
    expect(engine.get('A1')).toBe('#N/A')
    // A Saturday: no trading data.
    expect(engine.get('A2')).toBe('#N/A')
    engine.dispose()
  })

  it('returns quote fields', async () => {
    const engine = createHeadlessEngine()
    const { host, provider, requests } = fakeHost()
    let stored = 0
    setLocalMarketHost(host, () => stored++)
    await engine.set({ A1: '=STOCKQUOTE("ABC")', A2: '=STOCKQUOTE("ABC","name")', A3: '=STOCKQUOTE("abc","changePercent")', A4: '=STOCKQUOTE("ABC", 4)' })
    await settle(engine, () => stored, 1)
    const quote = await provider.quote('ABC')
    expect(engine.getRange('A1:A4').map((row) => row[0])).toEqual([quote.price, quote.name, quote.changePercent, quote.marketCap])
    expect(requests).toHaveLength(1)
    expect(requestKey(requests[0])).toBe('["quote","ABC"]')
    engine.dispose()
  })
})
