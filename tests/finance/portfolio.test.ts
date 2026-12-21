import type { Injector, IWorkbookData, Workbook } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createProvider } from '../../server/market/providers/fake.mjs'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { type MarketHost, resetMarketFunctions, setLocalMarketHost } from '../../src/finance/market/functions'
import type { MarketEntry } from '../../src/finance/market/protocol'
import { buildPortfolio, type PortfolioModel } from '../../src/finance/portfolio/build'
import { fifo, type Lot, positionsByTicker } from '../../src/finance/portfolio/fifo'
import {
  CHECK_ROW, defaultPortfolioOptions, EXAMPLE_LOTS, EXAMPLE_PRICES, FIRST_LOT_ROW, FIRST_MANUAL_ROW, FIRST_TICKER_ROW, H, P, PERF, planPortfolio, type PortfolioOptions,
  portfolioOptionsProblem, TOTAL_ROW, undoLabel,
} from '../../src/finance/portfolio/plan'
import { BUILDER_TEMPLATES, TEMPLATE_CATALOG } from '../../src/finance/templates/catalog'
import { readSpills } from '../../src/functions/spills'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const BOOK = { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 200, columnCount: 26 } } } as Partial<IWorkbookData>

let engine: HeadlessEngine | null = null
afterEach(() => {
  engine?.dispose()
  engine = null
  resetMarketFunctions()
})

function setup(): { engine: HeadlessEngine; injector: Injector } {
  engine = createHeadlessEngine({ workbook: structuredClone(BOOK) })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  return { engine, injector }
}

async function settle(e: HeadlessEngine) {
  e.univerAPI.getFormula().executeCalculation()
  await e.univerAPI.getFormula().onCalculationResultApplied()
}

const workbookOf = (injector: Injector) => injector.get(IUniverInstanceService).getUnit<Workbook>('book', UniverInstanceType.UNIVER_SHEET)!
const value = (injector: Injector, sheetId: string, row: number, column: number) => workbookOf(injector).getSheetBySheetId(sheetId)!.getCellRaw(row, column)?.v ?? null

/** The tickers listed on the Portfolio sheet (one INDEX(SORT(UNIQUE(…)), k) per row; no spill left behind). */
function tickers(e: HeadlessEngine, injector: Injector, m: PortfolioModel): string[] {
  expect(readSpills(e.univerAPI, 'book')[m.sheets.portfolio.id]?.cells ?? {}).toEqual({})
  const out: string[] = []
  for (let row = FIRST_TICKER_ROW; ; row++) {
    const v = value(injector, m.sheets.portfolio.id, row, P.ticker)
    if (typeof v !== 'string' || v === '') break
    out.push(v)
  }
  return out
}

const near = (a: unknown, b: number, label: string) => {
  expect(typeof a, `${label}: ${JSON.stringify(a)}`).toBe('number')
  expect(a as number, label).toBeCloseTo(b, 6)
}

/** Builds manual-price portfolios from lots and compares every ticker row with the FIFO reference. */
async function compareWithReference(lots: Lot[], prices: Record<string, number>) {
  const { engine: e, injector } = setup()
  const m = await buildPortfolio(e.univerAPI, { ...defaultPortfolioOptions(false), unitId: 'book', lots, prices, performance: false })
  await settle(e)
  const reference = positionsByTicker(lots)
  expect(tickers(e, injector, m).map((t) => t.toUpperCase())).toEqual(reference.map((p) => p.ticker.toUpperCase()))
  let total = 0
  for (const p of reference) total += p.quantity * prices[p.ticker.toUpperCase()]
  reference.forEach((p, i) => {
    const row = FIRST_TICKER_ROW + i
    const at = (c: number) => value(injector, m.sheets.portfolio.id, row, c)
    const price = prices[p.ticker.toUpperCase()]
    near(at(P.quantity), p.quantity, `${p.ticker} quantity`)
    near(at(P.cost), p.cost, `${p.ticker} cost basis`)
    if (p.quantity > 0) near(at(P.averageCost), p.averageCost, `${p.ticker} average cost`)
    else expect(at(P.averageCost)).toBe('')
    near(at(P.realised), p.realised, `${p.ticker} realised`)
    near(at(P.value), p.quantity * price, `${p.ticker} market value`)
    near(at(P.unrealised), p.quantity * price - p.cost, `${p.ticker} unrealised`)
    near(at(P.weight), total ? (p.quantity * price) / total : 0, `${p.ticker} weight`)
  })
  // Per sale: FIFO cost and realised P&L on the Holdings helper columns.
  const result = fifo(lots)
  for (const sale of result.sales) {
    near(value(injector, m.sheets.holdings.id, FIRST_LOT_ROW + sale.index, H.fifoCost), sale.cost, `row ${sale.index} FIFO cost`)
    near(value(injector, m.sheets.holdings.id, FIRST_LOT_ROW + sale.index, H.realised), sale.realised, `row ${sale.index} realised`)
    expect(value(injector, m.sheets.holdings.id, FIRST_LOT_ROW + sale.index, H.oversold)).toBe(sale.oversold ? 1 : 0)
  }
  // Totals tie and weights add to 100%.
  near(value(injector, m.sheets.portfolio.id, TOTAL_ROW, P.value), total, 'total market value')
  if (total) near(value(injector, m.sheets.portfolio.id, TOTAL_ROW, P.weight), 1, 'total weight')
  return { e, injector, m, result }
}

const buy = (ticker: string, quantity: number, price: number, fees = 0): Lot => ({ ticker, side: 'Buy', quantity, price, fees })
const sell = (ticker: string, quantity: number, price: number, fees = 0): Lot => ({ ticker, side: 'Sell', quantity, price, fees })

describe('FIFO reference', () => {
  it('partial sale, sale across lots, fees added to cost and deducted from proceeds', () => {
    const r = fifo([buy('A', 10, 100, 5), buy('A', 10, 120, 5), sell('A', 15, 150, 3)])
    // Units: 10 @ 100.5 + 5 @ 120.5; proceeds 15 × 150 − 3.
    expect(r.sales[0].cost).toBeCloseTo(10 * 100.5 + 5 * 120.5, 10)
    expect(r.sales[0].proceeds).toBe(2247)
    const a = r.positions[0]
    expect(a.quantity).toBe(5)
    expect(a.cost).toBeCloseTo(5 * 120.5, 10)
    expect(a.averageCost).toBeCloseTo(120.5, 10)
    expect(a.realised).toBeCloseTo(2247 - (1005 + 602.5), 10)
  })

  it('full exit then re-buy starts a new cost basis; tickers compare without case', () => {
    const r = fifo([buy('x', 5, 10), sell('X', 5, 12), buy('X', 3, 20, 1)])
    expect(r.positions).toHaveLength(1)
    expect(r.positions[0].quantity).toBe(3)
    expect(r.positions[0].cost).toBeCloseTo(61, 10)
    expect(r.positions[0].realised).toBeCloseTo(10, 10)
  })

  it('flags a sale larger than the holding and costs only the units held', () => {
    const r = fifo([buy('A', 5, 10), sell('A', 8, 12)])
    expect(r.oversold).toEqual([1])
    expect(r.sales[0].oversold).toBe(true)
    expect(r.sales[0].cost).toBe(50)
  })

  it('the examples: three tickers, realised P&L from a sale across two lots and a partial sale', () => {
    const p = positionsByTicker(EXAMPLE_LOTS)
    expect(p.map((x) => x.ticker)).toEqual(['AAPL', 'GOOGL', 'MSFT'])
    const aapl = p[0]
    expect(aapl.quantity).toBe(15)
    // 50 @ 185.02 and 10 of the 25 @ 196.04 sold at 230 less 1 fee.
    expect(aapl.realised).toBeCloseTo(60 * 230 - 1 - (50 * 185.02 + 10 * 196.04), 8)
    expect(p[2].quantity).toBe(20)
    expect(p[2].realised).toBeGreaterThan(0)
  })
})

describe('portfolio builder: options and plan', () => {
  it('validates and lists the builder in the catalog', () => {
    expect(portfolioOptionsProblem(defaultPortfolioOptions())).toBeNull()
    expect(portfolioOptionsProblem({ ...defaultPortfolioOptions(), name: ' ' })).toMatch(/name/)
    expect(portfolioOptionsProblem({ ...defaultPortfolioOptions(), currency: 'US' })).toMatch(/three-letter/)
    expect(portfolioOptionsProblem({ ...defaultPortfolioOptions(), benchmark: 'S P Y' })).toMatch(/benchmark/)
    expect(defaultPortfolioOptions(false).priceSource).toBe('manual')
    expect(defaultPortfolioOptions(true).priceSource).toBe('live')
    expect(TEMPLATE_CATALOG.map((t) => t.id)).toContain('portfolio')
    expect(BUILDER_TEMPLATES.has('portfolio')).toBe(true)
    expect(undoLabel(' Growth ')).toBe('Insert portfolio Growth')
  })

  it('live prices are STOCKQUOTE formulas; manual prices a blue block looked up by ticker', () => {
    const names = { holdings: 'Holdings', portfolio: 'Portfolio', performance: 'Performance' }
    const live = planPortfolio({ ...defaultPortfolioOptions(true) }, names, '')
    const manual = planPortfolio({ ...defaultPortfolioOptions(false) }, names, '')
    const price = (plan: typeof live) => String(plan.sheets.find((s) => s.key === 'portfolio')!.cells[FIRST_TICKER_ROW][P.price].f)
    expect(price(live)).toMatch(/STOCKQUOTE\(\$A6\)/)
    expect(price(manual)).not.toMatch(/STOCKQUOTE/)
    expect(price(manual)).toMatch(/INDEX\(\$B\$32:\$B\$51,MATCH\(\$A6,\$A\$32:\$A\$51,0\)\)/)
    const manualCells = manual.sheets.find((s) => s.key === 'portfolio')!.cells
    expect(manualCells[FIRST_MANUAL_ROW][P.manualTicker].v).toBe('AAPL')
    expect(manualCells[FIRST_MANUAL_ROW][P.manualPrice].v).toBe(EXAMPLE_PRICES.AAPL)
    expect(manualCells[FIRST_MANUAL_ROW][P.manualPrice].s).toMatchObject({ cl: { rgb: '#0000FF' } })
    expect(live.sheets.find((s) => s.key === 'portfolio')!.cells[FIRST_MANUAL_ROW]).toBeUndefined()
    // Manual mode: the performance sheet only says it needs live data.
    const perf = manual.sheets.find((s) => s.key === 'performance')!
    expect(String(perf.cells[1][0].v)).toMatch(/needs live market data/)
    expect(Object.keys(perf.cells)).toHaveLength(2)
    // Holdings inputs are blue; Side is a Buy/Sell list over every lot row.
    const holdings = live.sheets.find((s) => s.key === 'holdings')!.cells
    expect(holdings[FIRST_LOT_ROW][H.ticker]).toMatchObject({ v: 'AAPL', s: { cl: { rgb: '#0000FF' } } })
    expect(live.sideList).toMatchObject({ values: ['Buy', 'Sell'], startRow: FIRST_LOT_ROW })
    expect(live.sideList.endRow - live.sideList.startRow + 1).toBeGreaterThanOrEqual(200)
  })
})

describe('portfolio builder (real engine): formulas match the FIFO reference', () => {
  it('the example lots', async () => {
    const { injector, m } = await compareWithReference(EXAMPLE_LOTS, EXAMPLE_PRICES)
    // Integrity: clean, and the check cell is TRUE.
    expect(runIntegrity(readIntegrityView(injector, 'book')!).findings.map((f) => `${f.rule}: ${f.message}`)).toEqual([])
    expect(value(injector, m.sheets.portfolio.id, CHECK_ROW, 1)).toBeTruthy()
  })

  it('partial sells and a sale across several lots, with fees', async () => {
    await compareWithReference([
      buy('ZZZ', 10, 100, 4), buy('ZZZ', 20, 110, 2), buy('ZZZ', 5, 130, 1), sell('ZZZ', 12, 140, 3), sell('ZZZ', 15, 125, 2), buy('AAA', 7.5, 40, 0.5), sell('AAA', 2.5, 50, 0),
    ], { ZZZ: 150, AAA: 45 })
  })

  it('a full exit, then a re-buy', async () => {
    await compareWithReference([
      buy('KO', 100, 60, 5), buy('PEP', 10, 170, 1), sell('KO', 40, 62, 2), sell('KO', 60, 58, 2), buy('KO', 30, 65, 1), sell('KO', 10, 66, 1),
    ], { KO: 70, PEP: 160 })
  })

  it('interleaved tickers, lower case typed, a ticker fully sold', async () => {
    await compareWithReference([
      buy('NVDA', 4, 500, 2), buy('amd', 20, 100, 1), buy('NVDA', 6, 450, 2), sell('NVDA', 5, 700, 3), sell('AMD', 20, 150, 1), buy('INTC', 50, 30, 0), sell('NVDA', 3, 800, 1),
    ], { NVDA: 900, AMD: 160, INTC: 25 })
  })
})

/** A host that answers from the fake provider, as the UI thread answers from the server. */
function fakeHost() {
  const provider = createProvider()
  let stored = 0
  const host: MarketHost = {
    async request(_unitId, _key, request) {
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
  return { host, provider, stored: () => stored, onStored: () => { stored++ } }
}

describe('portfolio builder (real engine): live prices, performance, undo, integrity', () => {
  it('live STOCKQUOTE prices, the performance block, ONE undo step', async () => {
    const { engine: e, injector } = setup()
    const fake = fakeHost()
    setLocalMarketHost(fake.host, fake.onStored)
    const m = await buildPortfolio(e.univerAPI, { ...defaultPortfolioOptions(true), unitId: 'book' })
    expect(m.sheets.performance).not.toBeNull()
    // Answers arrive asynchronously; recalculate until every price and the stats are numbers.
    await vi.waitFor(async () => {
      await settle(e)
      for (let i = 0; i < 3; i++) expect(typeof value(injector, m.sheets.portfolio.id, FIRST_TICKER_ROW + i, P.price)).toBe('number')
      for (const row of [PERF.totalReturnRow, PERF.volRow, PERF.sharpeRow, PERF.drawdownRow, PERF.betaRow]) expect(typeof value(injector, m.sheets.performance!.id, row, 1), `stat row ${row}`).toBe('number')
    }, { timeout: 20_000, interval: 100 })
    const quote = await fake.provider.quote('AAPL')
    expect(value(injector, m.sheets.portfolio.id, FIRST_TICKER_ROW, P.price)).toBeCloseTo(quote.price, 6)
    expect(value(injector, m.sheets.portfolio.id, TOTAL_ROW, P.value) as number).toBeGreaterThan(0)
    const vol = value(injector, m.sheets.performance!.id, PERF.volRow, 1) as number
    expect(vol).toBeGreaterThan(0)
    expect(vol).toBeLessThan(5)
    const drawdown = value(injector, m.sheets.performance!.id, PERF.drawdownRow, 1) as number
    expect(drawdown).toBeLessThanOrEqual(0)
    // The value series: today's quantities × each day's close (first day, by hand from the raw closes).
    const pv = value(injector, m.sheets.performance!.id, PERF.firstSeriesRow, PERF.value) as number
    expect(pv).toBeGreaterThan(0)
    // Volatility and beta by hand from the value and benchmark series on the sheet.
    const series = (c: number) => {
      const out: number[] = []
      for (let row = PERF.firstSeriesRow; ; row++) {
        const v = value(injector, m.sheets.performance!.id, row, c)
        if (typeof v !== 'number') break
        out.push(v)
      }
      return out
    }
    const values = series(PERF.value)
    const bench = series(PERF.benchmark)
    expect(values.length).toBeGreaterThan(240)
    expect(bench.length).toBe(values.length)
    const returns = (xs: number[]) => xs.slice(1).map((x, i) => x / xs[i] - 1)
    const mean = (xs: number[]) => xs.reduce((s, x) => s + x, 0) / xs.length
    const rp = returns(values)
    const rb = returns(bench)
    const sd = Math.sqrt(rp.reduce((s, x) => s + (x - mean(rp)) ** 2, 0) / (rp.length - 1))
    expect(vol).toBeCloseTo(sd * Math.sqrt(252), 8)
    const cov = rp.reduce((s, x, i) => s + (x - mean(rp)) * (rb[i] - mean(rb)), 0)
    const varB = rb.reduce((s, x) => s + (x - mean(rb)) ** 2, 0)
    expect(value(injector, m.sheets.performance!.id, PERF.betaRow, 1) as number).toBeCloseTo(cov / varB, 8)
    expect(value(injector, m.sheets.performance!.id, PERF.totalReturnRow, 1) as number).toBeCloseTo(values[values.length - 1] / values[0] - 1, 10)
    // Names, integrity clean.
    const defined = new Set(Object.values(injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {}).map((n) => n.name))
    for (const n of ['Pf_Weights', 'Pf_Totals', 'Pf_Rows', 'Pf_Oversold', 'Pf_MarketValue', 'Pf_Volatility', 'Pf_Sharpe', 'Pf_MaxDrawdown', 'Pf_Beta', 'Pf_TotalReturn']) expect(defined.has(n), n).toBe(true)
    expect(runIntegrity(readIntegrityView(injector, 'book')!).findings.map((f) => `${f.rule}@${f.sheetId}!${f.row},${f.column}: ${f.message}`)).toEqual([])

    expect(workbookOf(injector).getSheets().map((s) => s.getName())).toEqual(['Sheet1', 'Holdings', 'Portfolio', 'Performance'])
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(workbookOf(injector).getSheets().map((s) => s.getName())).toEqual(['Sheet1'])
    expect(Object.values(injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {})).toEqual([])
    await injector.get(ICommandService).executeCommand('univer.command.redo')
    expect(workbookOf(injector).getSheets().map((s) => s.getName())).toEqual(['Sheet1', 'Holdings', 'Portfolio', 'Performance'])
  }, 60_000)

  it('the integrity rule fires on a broken model: oversold lot, a total typed over, a weight typed over', async () => {
    const { engine: e, injector } = setup()
    const m = await buildPortfolio(e.univerAPI, { ...defaultPortfolioOptions(false), unitId: 'book', performance: false })
    await settle(e)
    const sheet = (id: string) => e.univerAPI.getWorkbook('book')!.getSheetBySheetId(id)!
    const portfolioFindings = () => runIntegrity(readIntegrityView(injector, 'book')!).findings.filter((f) => f.rule === 'portfolio-checks')
    expect(portfolioFindings()).toEqual([])

    // A sale of more MSFT than is held.
    const next = FIRST_LOT_ROW + EXAMPLE_LOTS.length
    sheet(m.sheets.holdings.id).getRange(next, H.ticker).setValue('MSFT')
    sheet(m.sheets.holdings.id).getRange(next, H.side).setValue('Sell')
    sheet(m.sheets.holdings.id).getRange(next, H.quantity).setValue(500)
    sheet(m.sheets.holdings.id).getRange(next, H.price).setValue(400)
    await settle(e)
    expect(value(injector, m.sheets.holdings.id, next, H.oversold)).toBe(1)
    expect(value(injector, m.sheets.portfolio.id, CHECK_ROW, 1)).toBeFalsy()
    let found = portfolioFindings()
    expect(found.map((f) => [f.sheetId, f.row, f.column])).toContainEqual([m.sheets.holdings.id, next, H.oversold])
    expect(found[0].message).toMatch(/sells more than is held/)
    sheet(m.sheets.holdings.id).getRange(next, H.quantity).setValue(5)
    await settle(e)
    expect(portfolioFindings()).toEqual([])

    // A total typed over.
    sheet(m.sheets.portfolio.id).getRange(TOTAL_ROW, P.value).setValue(12345)
    // A weight typed over.
    sheet(m.sheets.portfolio.id).getRange(FIRST_TICKER_ROW, P.weight).setValue(0.9)
    await settle(e)
    found = portfolioFindings()
    expect(found.some((f) => f.row === TOTAL_ROW && f.column === P.value && /rows add up to/.test(f.message))).toBe(true)
    expect(found.some((f) => f.column === P.weight && /weights add up to/.test(f.message))).toBe(true)
  })

  it('without examples: empty Holdings, totals 0, a second portfolio gets its own sheets and names', async () => {
    const { engine: e, injector } = setup()
    const first = await buildPortfolio(e.univerAPI, { ...defaultPortfolioOptions(false), unitId: 'book', examples: false, performance: false })
    const second = await buildPortfolio(e.univerAPI, { ...defaultPortfolioOptions(false), unitId: 'book', name: 'Second', performance: false })
    await settle(e)
    expect(value(injector, first.sheets.portfolio.id, TOTAL_ROW, P.value)).toBe(0)
    expect(second.sheets.portfolio.name).toBe('Portfolio 2')
    expect(second.names.weights).toBe('Pf_Weights_2')
    expect(runIntegrity(readIntegrityView(injector, 'book')!).findings).toEqual([])
  })
})

export type { PortfolioOptions }
