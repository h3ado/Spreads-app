import type { Injector, IWorkbookData } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createProvider } from '../../server/market/providers/fake.mjs'
import type { MarketWorkerLink } from '../../src/finance/market/functions'
import { fetchMarket, MarketDataHost } from '../../src/finance/market/host'
import { type History, requestKey } from '../../src/finance/market/protocol'
import { FinanceStore, readFinanceState, SET_IGNORED_FINDINGS_MUTATION } from '../../src/finance/store'
import { FileReport } from '../../src/io/index'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { exportWorkbook, readParts } from '../io/helpers'

let engine: HeadlessEngine | null = null
afterEach(() => {
  engine?.dispose()
  engine = null
})

const KEY = requestKey({ kind: 'history', symbol: 'ABC', start: '2024-03-04', end: '2024-03-08', interval: 0 })

/** A fetch that answers like the app's server, from the fake provider. */
function serverFetch() {
  const provider = createProvider({ today: () => '2026-12-09' })
  const calls: string[] = []
  let fail = false
  const fetcher = vi.fn(async (url: string, init: RequestInit) => {
    calls.push(url)
    if (fail) return new Response(JSON.stringify({ ok: false, error: { code: 'not-configured', message: 'Market data provider not configured — see docs/market-data.md' } }), { status: 503 })
    const body = JSON.parse(String(init.body))
    const data = url.endsWith('/quote') ? await provider.quote(body.symbol) : await provider.history(body.symbol, body.start, body.end, body.interval)
    return new Response(JSON.stringify({ ok: true, data }), { status: 200 })
  })
  return { fetcher, calls, failNext: () => (fail = true) }
}

function setup() {
  engine = createHeadlessEngine()
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  const store = new FinanceStore(injector)
  return { injector, store }
}

describe('market data host (UI thread)', () => {
  it('fetches once, keeps the answer with the workbook, and answers a reopened workbook without fetching', async () => {
    const { store } = setup()
    const server = serverFetch()
    const host = new MarketDataHost({ store, fetch: server.fetcher as never })
    const first = await host.request('wb', KEY)
    expect(first.state).toBe('done')
    expect(await host.request('wb', KEY)).toMatchObject({ state: 'done' })
    expect(server.calls).toEqual(['/api/market/history'])
    expect(store.market('wb', KEY)).toBeTruthy()

    // A fresh session (new host) with the saved state read back from the file: no request at all.
    const saved = readFinanceState(JSON.parse(JSON.stringify(store.get('wb'))))
    const other = setup().store
    for (const [key, entry] of Object.entries(saved.market)) other.putMarket('wb2', key, entry)
    const reopened = new MarketDataHost({ store: other, fetch: server.fetcher as never })
    expect(await reopened.request('wb2', KEY)).toMatchObject({ state: 'done' })
    expect(server.calls).toHaveLength(1)
  })

  it('refreshes on demand, keeps old values when a refresh fails, and reports problems once', async () => {
    const { store } = setup()
    const server = serverFetch()
    const problems: string[] = []
    const host = new MarketDataHost({ store, fetch: server.fetcher as never, onProblem: (message) => problems.push(message) })
    const sent: string[] = []
    host.connect({ respond: (key: string) => sent.push(key), prime: () => {}, forget: () => {}, dispose: () => {} } as MarketWorkerLink)
    await host.request('wb', KEY)
    host.used({ key: KEY, unitId: 'wb', sheetId: 's1', row: 2, column: 3 })
    expect(host.keysIn('wb', 's1', { startRow: 0, endRow: 5, startColumn: 0, endColumn: 5 })).toEqual([KEY])
    expect(host.keysIn('wb', 's1', { startRow: 3, endRow: 5, startColumn: 0, endColumn: 5 })).toEqual([])
    expect(await host.refresh('wb')).toMatchObject({ refreshed: 1, failed: 0 })
    expect(sent).toEqual([KEY])
    expect(server.calls).toHaveLength(2)
    server.failNext()
    expect(await host.refresh('wb')).toMatchObject({ refreshed: 0, failed: 1 })
    await host.refresh('wb')
    // The cell keeps its last good value (nothing pushed), the saved data stays, one message.
    expect(sent).toEqual([KEY])
    expect(store.market('wb', KEY)).toBeTruthy()
    expect(problems).toEqual(['Market data provider not configured — see docs/market-data.md'])
    expect(host.problemAt('wb', 's1', 2, 3)).toContain('docs/market-data.md')
  })

  it('turns network failures and missing routes into error entries', async () => {
    const request = { kind: 'quote', symbol: 'MSFT' } as const
    expect(await fetchMarket(request, async () => { throw new TypeError('offline') })).toMatchObject({ state: 'error', code: 'unavailable' })
    expect(await fetchMarket(request, async () => new Response('Not found', { status: 404 }))).toMatchObject({ state: 'error', code: 'not-configured' })
    expect(await fetchMarket(request, async () => new Response(JSON.stringify({ ok: true, data: { nonsense: 1 } })))).toMatchObject({ state: 'error' })
  })
})

describe('finance store', () => {
  it('reads saved state defensively', () => {
    const history: History = { symbol: 'ABC', name: 'ABC', currency: 'USD', rows: [{ date: '2024-03-04', open: 1, high: 2, low: 0.5, close: 1.5, volume: 10 }] }
    const state = readFinanceState({
      market: { [KEY]: { data: history, fetchedAt: 5 }, 'not a key': { data: history }, [requestKey({ kind: 'quote', symbol: 'X' })]: { data: { symbol: 'X' } } },
      ignored: ['hardCoded|s1|1,2', 'bad', 3],
      allow: [0, 1, 'x', 12],
    })
    expect(Object.keys(state.market)).toEqual([KEY])
    expect(state.ignored).toEqual(['hardCoded|s1|1,2'])
    expect(state.allow).toEqual([0, 1, 12])
    expect(readFinanceState('garbage')).toEqual({ version: 1, market: {}, ignored: [], allow: null })
  })

  it('moves ignore marks with inserted rows', async () => {
    const { injector, store } = setup()
    const unitId = engine!.univerAPI.getActiveWorkbook()!.getId()
    injector.get(ICommandService).syncExecuteCommand(SET_IGNORED_FINDINGS_MUTATION, { unitId, ignored: ['hardCoded|s1|5,1'] })
    engine!.univerAPI.getActiveWorkbook()!.getActiveSheet().insertRowsBefore(2, 3)
    expect(store.get(unitId).ignored).toEqual(['hardCoded|s1|8,1'])
  })
})

describe('xlsx export of market functions', () => {
  it('writes STOCKHISTORY as a dynamic array with its cached results, and STOCKQUOTE as its value', async () => {
    const workbook = {
      sheetOrder: ['s'],
      sheets: {
        s: {
          id: 's',
          name: 'S',
          cellData: {
            0: { 0: { f: '=STOCKHISTORY("MSFT","2024-01-02","2024-01-03",0,0,1)', v: 370.6, t: 2 }, 3: { f: '=STOCKQUOTE("MSFT")', v: 410.5, t: 2 } },
          },
        },
      },
    } as unknown as IWorkbookData
    const report = new FileReport()
    const spills = { s: { ranges: { 0: { 0: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 } } }, cells: { 0: { 0: { v: 370.6, t: 2 } }, 1: { 0: { v: 372.5, t: 2 } } } } }
    const bytes = await exportWorkbook(workbook, report, { spills: spills as never })
    const parts = await readParts(bytes)
    const sheetXml = await parts.text('xl/worksheets/sheet1.xml')
    expect(sheetXml).toMatch(/<c r="A1"[^>]*cm="1"[^>]*><f t="array" ref="A1:A2">_xlfn\.STOCKHISTORY\("MSFT","2024-01-02","2024-01-03",0,0,1\)<\/f><v>370\.6<\/v><\/c>/)
    expect(sheetXml).toMatch(/<c r="A2"[^>]*><v>372\.5<\/v><\/c>/)
    expect(sheetXml).toMatch(/<c r="D1"[^>]*><v>410\.5<\/v><\/c>/)
    expect(sheetXml).not.toContain('STOCKQUOTE')
    expect(parts.paths).toContain('xl/metadata.xml')
    expect(report.items.map((item) => item.message).join('\n')).toContain('STOCKQUOTE')
  })
})
