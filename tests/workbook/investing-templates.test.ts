import type { ICellData, IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { INVESTING_TEMPLATES } from '../../src/workbook/templates/investing'

const resource = (data: Partial<IWorkbookData>, name: string) => JSON.parse(data.resources!.find((r) => r.name === name)!.data) as Record<string, any>
const cellsOf = (data: Partial<IWorkbookData>): ICellData[] =>
  data.sheetOrder!.flatMap((id) => Object.values(data.sheets![id]!.cellData!).flatMap((row) => Object.values(row) as ICellData[]))
const formulas = (data: Partial<IWorkbookData>) => cellsOf(data).map((c) => c.f ?? '').filter(Boolean)

/** The Investing templates (src/workbook/templates/investing.ts): structure only; the e2e calculates them. */
describe('Investing templates', () => {
  it('has the eight templates, with unique titles and real descriptions', () => {
    expect(INVESTING_TEMPLATES.map((t) => t.id)).toEqual(['stock-analysis', 'option-pricer', 'bond-calculator', 'portfolio-risk', 'retirement', 'rebalancing', 'trading-journal', 'dividends'])
    expect(new Set(INVESTING_TEMPLATES.map((t) => t.title)).size).toBe(INVESTING_TEMPLATES.length)
    for (const t of INVESTING_TEMPLATES) expect(t.description.length, t.id).toBeGreaterThan(40)
  })

  it('builds each one with formulas, yellow inputs and a described chart', () => {
    for (const t of INVESTING_TEMPLATES) {
      const data = t.build()
      const cells = cellsOf(data)
      expect(cells.filter((c) => c.f).length, t.id).toBeGreaterThan(10)
      expect(cells.some((c) => (c.s as { bg?: { rgb?: string } } | undefined)?.bg?.rgb === '#FFF2CC'), t.id).toBe(true)
      // No text that looks like a number (the "number stored as text" check would flag it).
      for (const c of cells) if (c.t === 1 && typeof c.v === 'string') expect(/^\s*[-+]?\d+(\.\d+)?\s*%?\s*$/.test(c.v), `${t.id}: "${c.v}"`).toBe(false)
      const drawings = Object.values(resource(data, 'SHEET_DRAWING_PLUGIN')).flatMap((sheet: any) => Object.values(sheet.data)) as Array<{ description?: string; data: { spec: { title: string } } }>
      expect(drawings.length, t.id).toBeGreaterThan(0)
      for (const d of drawings) {
        expect(d.description?.length ?? 0, `${t.id}: alt text`).toBeGreaterThan(30)
        expect(d.data.spec.title.length, `${t.id}: chart title`).toBeGreaterThan(5)
      }
    }
  })

  it('makes the same sample data every time (a seeded generator, not Math.random)', () => {
    for (const t of INVESTING_TEMPLATES) expect(JSON.stringify(t.build()), t.id).toBe(JSON.stringify(t.build()))
  })

  it('uses the app\'s own finance functions where Excel has none', () => {
    const uses = (id: string, name: string) => formulas(INVESTING_TEMPLATES.find((t) => t.id === id)!.build()).some((f) => f.includes(name))
    for (const name of ['TA.SMA', 'TA.BOLLINGER', 'TA.RSI', 'PERF.DRAWDOWN', 'PERF.SHARPE']) expect(uses('stock-analysis', name), name).toBe(true)
    for (const name of ['BS.PRICE', 'BS.DELTA', 'BS.IMPLIEDVOL']) expect(uses('option-pricer', name), name).toBe(true)
    for (const name of ['PRICE(', 'DURATION(', 'BOND.CONVEXITY']) expect(uses('bond-calculator', name), name).toBe(true)
    for (const name of ['PERF.VOL', 'PERF.SORTINO', 'PERF.VAR', 'PERF.BETA', 'CORREL']) expect(uses('portfolio-risk', name), name).toBe(true)
    expect(uses('trading-journal', 'PERF.MAXDRAWDOWN')).toBe(true)
  })

  it('wraps every spilling formula of the stock sheet in IFERROR, so its warm-up rows are blank and not #N/A', () => {
    const spilling = formulas(INVESTING_TEMPLATES[0].build()).filter((f) => /TA\.(SMA|EMA|RSI|BOLLINGER|MACD)|PERF\.DRAWDOWN\(/.test(f))
    expect(spilling.length).toBeGreaterThan(3)
    for (const f of spilling) expect(f.startsWith('=IFERROR('), f).toBe(true)
  })

  it('reads a chart\'s categories from a column apart from its series (dates beside RSI, age beside the pot)', () => {
    const spec = (id: string, sheet: string, chart: string) => resource(INVESTING_TEMPLATES.find((t) => t.id === id)!.build(), 'SHEET_DRAWING_PLUGIN')[sheet].data[chart].data.spec
    const rsi = spec('stock-analysis', 'stock', 'stock-rsi')
    expect(rsi).toMatchObject({ headers: true, categories: true })
    expect(rsi.source.range.startColumn).toBe(0)
    expect(rsi.extraRanges).toHaveLength(1)
    expect(rsi.extraRanges[0]).toMatchObject({ startRow: rsi.source.range.startRow, endRow: rsi.source.range.endRow, startColumn: 7, endColumn: 7 })
    const pot = spec('retirement', 'retire', 'retire-pot')
    expect(pot.extraRanges[0]).toMatchObject({ startColumn: 6, endColumn: 7, startRow: pot.source.range.startRow, endRow: pot.source.range.endRow })
  })

  it('opens the retirement planner on a plan that works: the sample inputs last past the planning age', () => {
    // The same sums as the sheet, so a change to the sample inputs that breaks the plan is caught here.
    const data = INVESTING_TEMPLATES.find((t) => t.id === 'retirement')!.build()
    const cell = (row: number, column: number) => Object.values(data.sheets!)[0]!.cellData![row][column].v as number
    const input = (row: number) => cell(row - 1, 1)
    const [now, retire, until, saved, save, rise, saving, retired, inflation, want, other] = [4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14].map(input)
    let pot = saved
    for (let age = now; age <= until; age++) {
      const working = age < retire
      const paidIn = working ? save * (1 + rise) ** (age - now) : 0
      const spent = working ? 0 : (want - other) * (1 + inflation) ** (age - now)
      pot = pot + paidIn - spent + Math.max(0, pot + paidIn - spent) * (working ? saving : retired)
      expect(pot, `age ${age}`).toBeGreaterThan(0)
    }
  })
})
