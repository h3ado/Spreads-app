import type { ICellData, Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { type CellInfo, createChecker, type RuleSheet } from '../../src/audit/errors/rules'
import { DEFAULT_RULES } from '../../src/audit/store'
import { columnName, parseCell } from '../../src/io/a1'
import { CALCULATOR_TEMPLATES } from '../../src/workbook/templates/calculators'
import { CORPORATE_FINANCE_TEMPLATES } from '../../src/workbook/templates/corporate'
import { BUSINESS_TEMPLATES, PERSONAL_TEMPLATES } from '../../src/workbook/templates/everyday'
import { GENERAL_TEMPLATES } from '../../src/workbook/templates/general'
import { INVESTING_TEMPLATES } from '../../src/workbook/templates/investing'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

type Value = string | number | boolean | null

let engine: HeadlessEngine | null = null
afterEach(() => {
  engine?.dispose()
  engine = null
})

/** Opens a template in the real formula engine (headless) and waits for it to calculate. */
async function open(data: Partial<IWorkbookData>) {
  engine = createHeadlessEngine()
  const api = engine.univerAPI
  const injector = (api as unknown as { _injector: Injector })._injector
  const unitId = 'template'
  const workbook = api.createWorkbook({ ...(JSON.parse(JSON.stringify(data)) as Partial<IWorkbookData>), id: unitId })
  injector.get(IUniverInstanceService).focusUnit(unitId)
  await api.getFormula().onCalculationResultApplied()
  await new Promise((resolve) => setTimeout(resolve, 50))
  const raw = (sheetName: string, row: number, column: number) => workbook.getSheetByName(sheetName)!.getSheet().getCellRaw(row, column) as ICellData | null | undefined
  const value = (sheetName: string, address: string): Value => {
    const { row, column } = parseCell(address)!
    const cell = raw(sheetName, row, column)
    const v = cell?.v ?? null
    return cell?.t === 3 ? v === 1 || v === true : (v as Value)
  }
  return { workbook, value, raw }
}

type Opened = Awaited<ReturnType<typeof open>>

/** What the e2e's expectTemplateClean looks for, without a browser: formula errors and the background error checks. */
function problems({ workbook }: Opened): string[] {
  const found: string[] = []
  for (const sheet of workbook.getSheets()) {
    const inner = sheet.getSheet()
    const name = sheet.getSheetName()
    const read = (target: typeof inner) => (row: number, column: number): CellInfo | null => {
      const cell = target.getCellRaw(row, column) as ICellData | null | undefined
      if (!cell) return null
      const formula = typeof cell.f === 'string' && cell.f.startsWith('=') ? cell.f : null
      let v = (cell.v ?? null) as CellInfo['value']
      if (v === '') v = null
      if (cell.t === 3 && v !== null) v = v === 1 || v === true || v === 'TRUE'
      const text = typeof v === 'string' && (cell.t === 1 || cell.t === 4 || cell.t == null)
      if (v === null && !formula) return null
      return { value: v, formula, text }
    }
    const view: RuleSheet = {
      rowCount: inner.getRowCount(),
      columnCount: inner.getColumnCount(),
      cell: read(inner),
      cellOn: (other, row, column) => {
        const target = workbook.getSheetByName(other)?.getSheet()
        return target ? read(target)(row, column) : undefined
      },
      protection: null,
      tables: [],
    }
    const checker = createChecker(view, DEFAULT_RULES)
    const used = inner.getCellMatrix().getDataRange()
    for (let row = 0; row <= used.endRow; row++) {
      for (let column = 0; column <= used.endColumn; column++) {
        const cell = inner.getCellRaw(row, column) as ICellData | null | undefined
        const at = `${name}!${columnName(column)}${row + 1}`
        if (cell?.f && (cell.v === undefined || cell.v === null || (typeof cell.v === 'string' && cell.v.startsWith('#')))) found.push(`${at} ${cell.f} → ${String(cell.v)}`)
        const issue = checker.check(row, column)
        if (issue) found.push(`${at} ${issue.rule} ${cell?.f ?? JSON.stringify(cell?.v)}`)
      }
    }
  }
  return found
}

describe('the clean check itself', () => {
  it('flags what the browser would: an error, an omitted cell, an odd formula in a run, a number typed as text', async () => {
    const cell = (value: string | number): ICellData => (typeof value === 'string' && value.startsWith('=') ? { f: value } : { v: value, t: typeof value === 'number' ? 2 : 1 })
    const grid = (rows: Array<Array<string | number | null>>) => Object.fromEntries(rows.map((row, r) => [r, Object.fromEntries(row.flatMap((value, c) => (value === null ? [] : [[c, cell(value)]])))]))
    const opened = await open({
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'S', rowCount: 20, columnCount: 10, cellData: grid([
        [1, 2, '=A1/0', '12'],
        [3, 4, '=SUM(A1:A2)', null],
        [5, 6, '=A3+B3', '=B3*2', '=C3+D3'],
      ]) } },
    })
    expect(problems(opened).sort()).toEqual([
      'S!C1 =A1/0 → #DIV/0!', 'S!C1 errorValue =A1/0', 'S!C2 omittedCells =SUM(A1:A2)', 'S!D1 numberAsText "12"', 'S!D3 inconsistentFormula =B3*2',
    ].sort())
  })
})

const IDS = ['project-appraisal', 'wacc', 'budget-vs-actual', 'cash-13-week', 'ratios', 'saas-metrics', 'cap-table', 'debt-schedule', 'merger', 'lease-vs-buy', 'working-capital', 'revenue-forecast']
const template = (id: string) => CORPORATE_FINANCE_TEMPLATES.find((t) => t.id === id)!
const resource = (data: Partial<IWorkbookData>, name: string) => JSON.parse(data.resources?.find((r) => r.name === name)?.data ?? '{}') as Record<string, any>
const cellsOf = (data: Partial<IWorkbookData>): ICellData[] =>
  data.sheetOrder!.flatMap((id) => Object.values(data.sheets![id]!.cellData!).flatMap((row) => Object.values(row) as ICellData[]))

describe('Corporate finance templates', () => {
  it('has the twelve templates in order, with sentence-case titles no other template uses', () => {
    expect(CORPORATE_FINANCE_TEMPLATES.map((t) => t.id)).toEqual(IDS)
    const titles = [...CORPORATE_FINANCE_TEMPLATES, ...INVESTING_TEMPLATES, ...CALCULATOR_TEMPLATES, ...GENERAL_TEMPLATES, ...PERSONAL_TEMPLATES, ...BUSINESS_TEMPLATES].map((t) => t.title)
    expect(new Set(titles).size).toBe(titles.length)
    for (const t of CORPORATE_FINANCE_TEMPLATES) {
      expect(t.description.length, t.id).toBeGreaterThan(40)
      expect(t.title[0], t.id).toMatch(/[A-Z0-9]/)
      expect(/ [A-Z][a-z]/.test(t.title.replace(/\(.*\)/, '')), `${t.id}: sentence case`).toBe(false)
    }
  })

  it('builds each one with a title, a subtitle, formulas, yellow inputs and no text that is only a number', () => {
    for (const t of CORPORATE_FINANCE_TEMPLATES) {
      const data = t.build()
      const cells = cellsOf(data)
      expect(cells.filter((c) => c.f).length, t.id).toBeGreaterThan(20)
      expect(cells.some((c) => (c.s as { bg?: { rgb?: string } } | undefined)?.bg?.rgb === '#FFF2CC'), t.id).toBe(true)
      for (const c of cells) if (c.t === 1 && typeof c.v === 'string') expect(/^\s*[-+]?\d+(\.\d+)?\s*%?\s*$/.test(c.v), `${t.id}: "${c.v}"`).toBe(false)
      const ids = data.sheetOrder!
      expect(new Set(ids).size, t.id).toBe(ids.length)
      for (const id of ids) {
        const sheet = data.sheets![id]!
        expect(typeof sheet.cellData![0][0].v, `${t.id} ${id}: title`).toBe('string')
        expect(String(sheet.cellData![1][0].v).length, `${t.id} ${id}: subtitle`).toBeGreaterThan(40)
        // expectTemplateClean reads the first 80 rows and 40 columns.
        expect(Math.max(...Object.keys(sheet.cellData!).map(Number)), `${t.id} ${id}: rows`).toBeLessThan(80)
        // Header rows only: a frozen first column clips the title.
        expect(sheet.freeze?.xSplit ?? 0, `${t.id} ${id}`).toBe(0)
      }
    }
  })

  it('gives every template the brief asks a chart of one with a title and alt text', () => {
    const charts = (id: string) => Object.values(resource(template(id).build(), 'SHEET_DRAWING_PLUGIN')).flatMap((sheet: any) => Object.values(sheet.data)) as Array<{ description?: string; data: { spec: { title: string; type: string; subtype: string } } }>
    for (const id of IDS.filter((id) => id !== 'merger')) {
      expect(charts(id).length, id).toBeGreaterThan(0)
      for (const d of charts(id)) {
        expect(d.description?.length ?? 0, `${id}: alt text`).toBeGreaterThan(40)
        expect(d.data.spec.title.length, `${id}: chart title`).toBeGreaterThan(10)
      }
    }
    expect(charts('saas-metrics')).toHaveLength(2)
    expect(charts('cap-table')[0].data.spec).toMatchObject({ type: 'pie', subtype: 'doughnut' })
    expect(charts('debt-schedule')[0].data.spec).toMatchObject({ type: 'column', subtype: 'stacked', orientation: 'rows' })
  })

  it('reads rows that sit apart as one block only where the areas stack (never two single rows)', () => {
    for (const t of CORPORATE_FINANCE_TEMPLATES) {
      for (const sheet of Object.values(resource(t.build(), 'SHEET_DRAWING_PLUGIN')) as any[]) {
        for (const drawing of Object.values(sheet.data) as any[]) {
          const { source, extraRanges, orientation } = drawing.data.spec
          // Series down columns are joined side by side on purpose; series in rows must stack.
          if (!extraRanges.length || orientation !== 'rows') continue
          const height = (r: { startRow: number; endRow: number }) => r.endRow - r.startRow + 1
          const width = (r: { startColumn: number; endColumn: number }) => r.endColumn - r.startColumn + 1
          const areas = [source.range, ...extraRanges]
          const sameHeight = areas.every((a) => height(a) === height(areas[0]))
          const sameWidth = areas.every((a) => width(a) === width(areas[0]))
          expect(!sameHeight && sameWidth, `${t.id} ${drawing.drawingId}`).toBe(true)
        }
      }
    }
  })

  it('makes the same sample data every time (a seeded generator, not Math.random)', () => {
    for (const t of CORPORATE_FINANCE_TEMPLATES) expect(JSON.stringify(t.build()), t.id).toBe(JSON.stringify(t.build()))
  })

  it('uses the app\'s own finance functions and says so on the sheet', () => {
    const uses = (id: string, name: string) => cellsOf(template(id).build()).some((c) => c.f?.includes(name))
    const says = (id: string) => cellsOf(template(id).build()).some((c) => typeof c.v === 'string' && c.v.includes('of this app: Excel does not have'))
    for (const [id, names] of [['project-appraisal', ['PAYBACK(', 'DISCOUNTED.PAYBACK(', 'NPV(', 'IRR(', 'MIRR(']], ['wacc', ['CAPM(', 'WACC(']], ['saas-metrics', ['CAGR(']], ['revenue-forecast', ['CAGR(', 'RSQ(', 'SLOPE(', 'INTERCEPT(']]] as Array<[string, string[]]>) {
      for (const name of names) expect(uses(id, name), `${id} ${name}`).toBe(true)
      expect(says(id), id).toBe(true)
    }
    for (const name of ['IPMT(', 'PPMT(', 'SLN(']) expect(uses('lease-vs-buy', name), name).toBe(true)
  })

  it('keeps every sample value under a dropdown inside its list', () => {
    for (const t of CORPORATE_FINANCE_TEMPLATES) {
      const data = t.build()
      for (const [sheetId, rules] of Object.entries(resource(data, 'SHEET_DATA_VALIDATION_PLUGIN')) as Array<[string, any[]]>) {
        for (const rule of rules) {
          if (rule.type !== 'list' || rule.formula1.startsWith('=')) continue
          const items = JSON.parse(rule.formula1) as string[]
          for (const range of rule.ranges) for (let r = range.startRow; r <= range.endRow; r++) for (let c = range.startColumn; c <= range.endColumn; c++) {
            const v = data.sheets![sheetId]!.cellData![r]?.[c]?.v
            if (v !== undefined && v !== '') expect(items, `${t.id} ${sheetId} ${columnName(c)}${r + 1}`).toContain(v)
          }
        }
      }
    }
  })

  for (const t of CORPORATE_FINANCE_TEMPLATES) {
    it(`${t.id}: calculates with no errors and nothing for the error checks to flag`, async () => {
      expect(problems(await open(t.build()))).toEqual([])
    })
  }
})

/** Each figure is worked out here from the sample inputs, not read back from the sheet. */
describe('Corporate finance templates: the sample numbers', () => {
  const npv = (rate: number, flows: number[]) => flows.reduce((sum, flow, t) => sum + flow / (1 + rate) ** t, 0)

  it('project appraisal: NPV, IRR, payback and a project worth doing', async () => {
    const { value } = await open(template('project-appraisal').build())
    const flows = [-650, 70, 115, 145, 160, 125, 165, 158, 150, 135, 120].map((k) => k * 1000)
    expect(value('Appraisal', 'F4')).toBeCloseTo(npv(0.1, flows), 4)
    let [low, high] = [0, 1]
    for (let i = 0; i < 80; i++) [low, high] = npv((low + high) / 2, flows) > 0 ? [(low + high) / 2, high] : [low, (low + high) / 2]
    expect(value('Appraisal', 'F5')).toBeCloseTo(low, 7)
    expect(value('Appraisal', 'F7')).toBeCloseTo(5 + 35 / 165, 9)
    expect(value('Appraisal', 'H29')).toBeCloseTo(npv(0.1, flows), 4)
    expect(value('Appraisal', 'L17')).toBe(693000)
    expect(String(value('Appraisal', 'B14'))).toMatch(/^Worth doing/)
  })

  it('cost of capital: CAPM, WACC and the relevered beta', async () => {
    const { value } = await open(template('wacc').build())
    expect(value('WACC', 'F4')).toBeCloseTo(0.04 + 1.1 * 0.055 + 0.01, 12)
    expect(value('WACC', 'F8')).toBeCloseTo(0.75 * 0.1105 + 0.25 * 0.06 * 0.75, 12)
    expect(value('WACC', 'G9')).toBe('✓ they agree')
    expect(value('WACC', 'E23')).toBeCloseTo(1.1 / 1.225 * 1.25, 9)
    expect(value('WACC', 'K7')).toBeCloseTo(0.8 * (0.04 + 1.2 * 0.055 + 0.01) + 0.2 * 0.045, 12)
  })

  it('budget against actual: the year to date is the first eight months, and it is ahead of budget', async () => {
    const data = template('budget-vs-actual').build()
    const typed = (sheet: string, row: number) => Array.from({ length: 12 }, (_, m) => Number(data.sheets![sheet]!.cellData![row - 1][1 + m]?.v ?? 0))
    const profit = (sheet: string, months: number) => {
      const sum = (rows: number[]) => rows.reduce((total, row) => total + typed(sheet, row).slice(0, months).reduce((a, b) => a + b, 0), 0)
      return sum([8, 9, 10]) - sum([13, 14]) - sum([18, 19, 20, 21, 22, 23])
    }
    expect(typed('actual', 8).filter(Boolean)).toHaveLength(8)
    const { value } = await open(data)
    expect(value('Variance', 'B4')).toBe('Aug 2026')
    expect(value('Variance', 'G5')).toBe(profit('budget', 8))
    expect(value('Variance', 'G4')).toBe(profit('actual', 8))
    expect(value('Variance', 'H6')).toBe('Favourable')
    expect(value('Variance', 'G7')).toBe('Materials')
    expect(value('Variance', 'Q28')).toBe('')
  })

  it('13-week cash forecast: the lowest week stays above the minimum', async () => {
    const { value } = await open(template('cash-13-week').build())
    expect(value('Cash forecast', 'G4')).toBe(42000)
    expect(value('Cash forecast', 'G5')).toBe('23 Feb')
    expect(value('Cash forecast', 'G6')).toBe(0)
    expect(value('Cash forecast', 'N24')).toBe(55000 + 901000 - 845000)
  })

  it('ratios: a balance sheet that balances, and DuPont that reconciles', async () => {
    const { value } = await open(template('ratios').build())
    for (const c of 'BCD') expect(value('Statements', `${c}30`)).toBe('✓')
    expect(value('Ratios', 'D6')).toBeCloseTo(2040 / 840, 12)
    expect(value('Ratios', 'D12')).toBeCloseTo(730 / 48, 12)
    expect(value('Ratios', 'D18')).toBeCloseTo(511 / 2390, 12)
    expect(value('Ratios', 'D25')).toBeCloseTo((740 / 5400 + (610 - 520) / 3130) * 365, 9)
    for (const c of 'KLM') expect(value('Ratios', `${c}9`)).toBe('✓')
    const statuses = Array.from({ length: 23 }, (_, i) => value('Ratios', `H${6 + i}`)).filter(Boolean)
    expect(statuses.filter((s) => s === 'Off target')).toHaveLength(1)
    expect(statuses.filter((s) => s === 'On target').length).toBeGreaterThan(14)
  })

  it('subscription metrics: MRR rolls forward, LTV to CAC is healthy', async () => {
    const { value } = await open(template('saas-metrics').build())
    expect(value('Metrics', 'G11')).toBe(400 * 150 + 36 * 150 + 600 - 11 * 150)
    expect(value('Metrics', 'O11')).toBeCloseTo(150 * 0.8 / (11 / 400), 9)
    expect(value('Metrics', 'I4')).toBe((value('Metrics', 'G28') as number) * 12)
    expect(value('Metrics', 'I7')).toBeGreaterThan(3)
    expect(value('Metrics', 'O4')).toBeGreaterThan(12)
  })

  it('cap table: the rounds price as their valuations say and ownership adds up', async () => {
    const { value } = await open(template('cap-table').build())
    expect(value('Cap table', 'C10')).toBe(Math.round(9000000 / 0.7))
    const after = Math.round((12857142 - 1285714) / (1 - 0.2 - 0.12))
    expect(value('Cap table', 'D10')).toBe(after)
    expect(value('Cap table', 'D11')).toBeCloseTo(20000000 / after, 12)
    expect(value('Cap table', 'M19')).toBeCloseTo(4000000 / 17016806, 12)
    for (const c of 'DHM') expect(value('Cap table', `${c}31`)).toBe('✓')
    expect(value('Cap table', 'P30')).toBeCloseTo(60000000, 4)
  })

  it('debt schedule: inside every covenant, tightest on DSCR', async () => {
    const { value } = await open(template('debt-schedule').build())
    expect(value('Debt', 'N4')).toBe(1150000)
    expect(value('Debt', 'N5')).toBe('Year 7')
    expect(value('Debt', 'D29')).toBeCloseTo(449000 / (270000 + 19800 + 28000 + 9000), 12)
    expect(value('Debt', 'N6')).toBeCloseTo(585000 / 428000 / 1.2 - 1, 12)
    for (const r of [26, 28, 30]) for (const c of 'BCDEFGH') expect(value('Debt', `${c}${r}`)).toBe('Pass')
  })

  it('merger: accretive, and the grid agrees with the model', async () => {
    const { value } = await open(template('merger').build())
    const debt = 2080 * 0.5 + 35
    const eps = (600 + 96 + 80 * 0.75 - debt * 0.06 * 0.75) / (200 + 1040 / 50)
    expect(value('Merger', 'F4')).toBeCloseTo(eps, 12)
    expect(value('Merger', 'F5')).toBeCloseTo(eps / 3 - 1, 12)
    expect(value('Merger', 'K8')).toBeCloseTo(eps / 3 - 1, 12)
    expect(value('Merger', 'F17')).toBeCloseTo((3 * 220.8 - 696 + debt * 0.06 * 0.75) / 0.75, 9)
  })

  it('lease or buy: the present value of each, and buying is cheaper', async () => {
    const { value } = await open(template('lease-vs-buy').build())
    const payment = 120000 * 0.065 / (1 - 1.065 ** -5)
    let [balance, buy, lease] = [120000, 0, 0]
    for (let year = 1; year <= 8; year++) {
      const interest = year <= 5 ? balance * 0.065 : 0
      const principal = year <= 5 ? payment - interest : 0
      balance -= principal
      const cost = interest + principal + 2500 - (interest + 2500 + (120000 - 15000) / 8) * 0.25 - (year === 8 ? 15000 : 0)
      buy += cost / 1.07 ** year
      lease += 23000 * 0.75 / 1.07 ** year
    }
    expect(value('Lease or buy', 'G4')).toBeCloseTo(buy, 4)
    expect(value('Lease or buy', 'G5')).toBeCloseTo(lease, 4)
    expect(String(value('Lease or buy', 'D7'))).toMatch(/^Buying is cheaper than leasing by 6,941 /)
    expect(value('Lease or buy', 'A25')).toBe('')
  })

  it('working capital: the cycle, and the table\'s year matches the accounts', async () => {
    const data = template('working-capital').build()
    const { value } = await open(data)
    const n = (cell: string) => value('Working capital', cell) as number
    const sales = Array.from({ length: 12 }, (_, m) => n(`B${22 + m}`)).reduce((a, b) => a + b, 0)
    expect(n('B5')).toBe(sales)
    expect(n('B7')).toBe(n('D33'))
    expect(n('B15')).toBeCloseTo((n('B7') / n('B5') + (n('B8') - n('B9')) / n('B6')) * 365, 9)
    expect(n('C15')).toBeCloseTo((680 / 4750 + (580 - 470) / 2800) * 365, 9)
    expect(n('B15')).toBeLessThan(n('C15'))
    expect(n('I8')).toBeCloseTo((n('B12') - 45) * n('B5') / 365 + (n('B13') - 65) * n('B6') / 365 + (65 - n('B14')) * n('B6') / 365, 6)
  })

  it('revenue forecast: a trend that fits, and forecast months of trend × season × extra growth', async () => {
    const { value } = await open(template('revenue-forecast').build())
    const n = (cell: string) => value('Forecast', cell) as number
    expect(n('H7')).toBeGreaterThan(0.9)
    expect(n('C36')).toBeCloseTo((n('H8') + n('H9') * 25) * n('N11') * 1.02, 6)
    const indexes = Array.from({ length: 12 }, (_, m) => n(`N${11 + m}`))
    expect(indexes.reduce((a, b) => a + b, 0) / 12).toBeCloseTo(1, 9)
    expect(Math.max(...indexes)).toBe(n('N22'))
    const history = Array.from({ length: 24 }, (_, i) => n(`B${11 + i}`))
    const lastTwelve = history.slice(12).reduce((a, b) => a + b, 0)
    expect(n('H5')).toBeCloseTo(n('H4') / lastTwelve - 1, 9)
    expect(n('H6')).toBeCloseTo(lastTwelve / history.slice(0, 12).reduce((a, b) => a + b, 0) - 1, 9)
    expect(value('Forecast', 'A36')).toBe(46023)
  })
})
