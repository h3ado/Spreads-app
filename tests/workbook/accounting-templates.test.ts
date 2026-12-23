import type { ICellData, Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { type CellInfo, createChecker, type RuleSheet } from '../../src/audit/errors/rules'
import { DEFAULT_RULES } from '../../src/audit/store'
import { columnName, parseCell } from '../../src/io/a1'
import { ACCOUNTING_TEMPLATES } from '../../src/workbook/templates/accounting'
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

const IDS = ['general-ledger', 'financial-statements', 'bank-reconciliation', 'receivables-aging', 'payables-schedule', 'depreciation-schedule', 'payroll', 'sales-tax', 'petty-cash', 'job-costing']
const TITLES = [
  'General ledger and trial balance', 'Financial statements', 'Bank reconciliation', 'Accounts receivable aging', 'Accounts payable schedule',
  'Depreciation schedule', 'Payroll register', 'Sales tax and VAT return', 'Petty cash book', 'Job costing',
]
const CHARTED = ['financial-statements', 'receivables-aging', 'payables-schedule', 'depreciation-schedule', 'sales-tax', 'petty-cash', 'job-costing']
const template = (id: string) => ACCOUNTING_TEMPLATES.find((t) => t.id === id)!
const resource = (data: Partial<IWorkbookData>, name: string) => JSON.parse(data.resources?.find((r) => r.name === name)?.data ?? '{}') as Record<string, any>
const cellsOf = (data: Partial<IWorkbookData>): ICellData[] =>
  data.sheetOrder!.flatMap((id) => Object.values(data.sheets![id]!.cellData!).flatMap((row) => Object.values(row) as ICellData[]))
const isInput = (cell: ICellData) => (cell.s as { bg?: { rgb?: string } } | undefined)?.bg?.rgb === '#FFF2CC'
/** The template as it is once someone has cleared every yellow cell: only their look is left. */
const emptied = (data: Partial<IWorkbookData>): Partial<IWorkbookData> => ({
  ...data,
  sheets: Object.fromEntries(Object.entries(data.sheets!).map(([id, sheet]) => [id, {
    ...sheet,
    cellData: Object.fromEntries(Object.entries(sheet!.cellData!).map(([r, row]) => [r, Object.fromEntries(Object.entries(row as Record<string, ICellData>).map(([c, cell]) => [c, isInput(cell) ? { s: cell.s } : cell]))])),
  }])) as IWorkbookData['sheets'],
})

describe('Accounting templates', () => {
  it('has the ten templates in order, with titles no other template uses', () => {
    expect(ACCOUNTING_TEMPLATES.map((t) => t.id)).toEqual(IDS)
    expect(ACCOUNTING_TEMPLATES.map((t) => t.title)).toEqual(TITLES)
    const all = [...ACCOUNTING_TEMPLATES, ...CORPORATE_FINANCE_TEMPLATES, ...INVESTING_TEMPLATES, ...CALCULATOR_TEMPLATES, ...GENERAL_TEMPLATES, ...PERSONAL_TEMPLATES, ...BUSINESS_TEMPLATES]
    expect(new Set(all.map((t) => t.title)).size).toBe(all.length)
    expect(new Set(all.map((t) => t.id)).size).toBe(all.length)
    for (const t of ACCOUNTING_TEMPLATES) expect(t.description.length, t.id).toBeGreaterThan(40)
  })

  it('builds each one with titles, subtitles, formulas, yellow inputs and no text that is only a number', () => {
    for (const t of ACCOUNTING_TEMPLATES) {
      const data = t.build()
      const cells = cellsOf(data)
      expect(cells.filter((c) => c.f).length, t.id).toBeGreaterThan(20)
      expect(cells.some(isInput), t.id).toBe(true)
      for (const c of cells) {
        if (isInput(c)) expect(c.f, `${t.id}: an input is typed, not calculated`).toBeUndefined()
        if (c.t !== 1 || typeof c.v !== 'string') continue
        expect(/^\s*[-+]?\d+(\.\d+)?\s*%?\s*$/.test(c.v), `${t.id}: "${c.v}"`).toBe(false)
      }
      for (const id of data.sheetOrder!) {
        const sheet = data.sheets![id]!
        expect((sheet.cellData![0][0].s as { fs?: number }).fs, `${t.id} ${id}: title`).toBe(18)
        expect(String(sheet.cellData![1][0].v).length, `${t.id} ${id}: subtitle`).toBeGreaterThan(40)
        // expectTemplateClean reads the first 80 rows and 40 columns.
        expect(Math.max(...Object.keys(sheet.cellData!).map(Number)), `${t.id} ${id}: rows`).toBeLessThan(80)
        expect(Math.max(...Object.values(sheet.cellData!).flatMap((row) => Object.keys(row).map(Number))), `${t.id} ${id}: columns`).toBeLessThan(40)
        expect(sheet.freeze?.xSplit ?? 0, `${t.id} ${id}`).toBe(0)
      }
    }
  })

  it('describes every chart, keeps it clear of the cells and never puts one on a sheet with frozen rows', () => {
    for (const t of ACCOUNTING_TEMPLATES) {
      const data = t.build()
      const drawings = Object.entries(resource(data, 'SHEET_DRAWING_PLUGIN')) as Array<[string, any]>
      expect(drawings.length > 0, t.id).toBe(CHARTED.includes(t.id))
      for (const [sheetId, sheet] of drawings) {
        expect(data.sheets![sheetId]!.freeze?.ySplit ?? 0, `${t.id} ${sheetId}`).toBe(0)
        for (const d of Object.values(sheet.data) as any[]) {
          expect(d.description.length, `${t.id}: alt text`).toBeGreaterThan(40)
          expect(d.data.spec.title.length, `${t.id}: chart title`).toBeGreaterThan(10)
          const { from, to } = d.axisAlignSheetTransform
          for (let r = from.row; r <= to.row; r++) {
            for (let c = from.column; c <= to.column; c++) {
              const under = data.sheets![sheetId]!.cellData![r]?.[c]
              expect(under?.v ?? under?.f, `${t.id} ${sheetId} ${columnName(c)}${r + 1} is under a chart`).toBeUndefined()
            }
          }
        }
      }
    }
  })

  it('makes the same sample data every time', () => {
    for (const t of ACCOUNTING_TEMPLATES) expect(JSON.stringify(t.build()), t.id).toBe(JSON.stringify(t.build()))
  })

  it('has strict dropdowns, and every sample value under one is in its list', () => {
    let checked = 0
    for (const t of ACCOUNTING_TEMPLATES) {
      const data = t.build()
      for (const [sheetId, rules] of Object.entries(resource(data, 'SHEET_DATA_VALIDATION_PLUGIN')) as Array<[string, any[]]>) {
        for (const rule of rules) {
          if (rule.type !== 'list') continue
          expect(rule.errorStyle, `${t.id} ${sheetId}`).toBe(1)
          let items: unknown[]
          if (rule.formula1.startsWith('=')) {
            const [, name, c1, r1, r2] = /^=(?:'?([^'!]+)'?!)?\$([A-Z]+)\$(\d+):\$[A-Z]+\$(\d+)$/.exec(rule.formula1)!
            const source = name ? Object.values(data.sheets!).find((s) => s!.name === name)! : data.sheets![sheetId]!
            const { row, column } = parseCell(`${c1}${r1}`)!
            const cells = Array.from({ length: Number(r2) - Number(r1) + 1 }, (_, i) => source.cellData![row + i]?.[column])
            // A list made of formulas: only the browser test can read its items.
            if (cells.some((c) => c?.f)) continue
            items = cells.map((c) => c?.v)
          } else items = JSON.parse(rule.formula1) as unknown[]
          for (const range of rule.ranges) {
            for (let r = range.startRow; r <= range.endRow; r++) {
              for (let c = range.startColumn; c <= range.endColumn; c++) {
                const v = data.sheets![sheetId]!.cellData![r]?.[c]?.v
                if (v === undefined) continue
                expect(items, `${t.id} ${sheetId} ${columnName(c)}${r + 1}`).toContain(v)
                checked++
              }
            }
          }
        }
      }
    }
    expect(checked).toBeGreaterThan(150)
  })

  for (const t of ACCOUNTING_TEMPLATES) {
    it(`${t.id}: calculates with no errors and nothing for the error checks to flag`, async () => {
      expect(problems(await open(t.build()))).toEqual([])
    })
    it(`${t.id}: stays clean with every yellow cell emptied`, async () => {
      expect(problems(await open(emptied(t.build())))).toEqual([])
    })
  }
})

/** Each figure is worked out here from the sample inputs, not read back from the sheet. */
describe('Accounting templates: the sample numbers', () => {
  const column = (value: Opened['value'], sheet: string, c: string, from: number, to: number) => Array.from({ length: to - from + 1 }, (_, i) => value(sheet, `${c}${from + i}`))

  it('general ledger: the trial balance agrees, and the cash account runs to its balance', async () => {
    const { value } = await open(template('general-ledger').build())
    const cash = 40000 + 20000 - 18000 - 2400 - 3600 + 9600 - 7500 + 10000 - 1090 - 4900 - 2000 - 600 - 25
    const profit = 8000 + 12000 + 5000 - (3600 + 5400 + 6200 + 2400 + 310 + 300 + 850 + 240 + 300 + 100 + 25)
    expect([cash, profit]).toEqual([39485, 5275])
    expect(value('Journal', 'G4')).toBe('✓ Balanced')
    expect(value('Journal', 'G5')).toBe(21)
    expect(value('Journal', 'G6')).toBe(0)
    expect(value('Ledger', 'F4')).toBe(cash)
    expect(value('Ledger', 'B7')).toBe(13)
    expect(value('Ledger', 'F22')).toBe(cash)
    expect(value('Ledger', 'F23')).toBe('')
    expect(value('Chart of accounts', 'E8')).toBe(cash)
    expect(value('Chart of accounts', 'F13')).toBe('✓ Contra account')
    expect(value('Trial balance', 'D4')).toBe('✓ They agree')
    expect(value('Trial balance', 'H14')).toBe(profit)
    // Cash, receivables 10,400, inventory 3,500, prepaid 3,300, equipment 18,000 less 300.
    expect(value('Trial balance', 'H10')).toBe(cash + 10400 + 3500 + 3300 + 18000 - 300)
    expect(value('Trial balance', 'H21')).toBe('✓ Yes')
  })

  it('general ledger: says which entry is out, and by how much', async () => {
    const data = template('general-ledger').build()
    data.sheets!.journal!.cellData![8][4].v = 39000
    const { value } = await open(data)
    expect(value('Journal', 'G9')).toBe('Out by 1,000.00')
    expect(value('Journal', 'G4')).toBe('✗ Not yet')
    expect(value('Trial balance', 'D4')).toBe('✗ Out')
  })

  it('financial statements: profit, a balance sheet that balances and a cash flow that reconciles', async () => {
    const { value } = await open(template('financial-statements').build())
    for (const c of 'DEF') expect(value('Trial balance', `${c}5`)).toBe('✓ Yes')
    const operating = 1800000 - 815000 - 392000 - 84000 - 96000 - 70000 - 62000
    const net = operating - 18000 - 65750
    expect(value('Income statement', 'B19')).toBe(operating)
    expect(value('Income statement', 'B4')).toBe(net)
    expect(net).toBe(197250)
    expect(value('Income statement', 'C23')).toBe(139500)
    expect(value('Balance sheet', 'B18')).toBe(195250 + 208000 + 138000 + 17000 + 640000 - 284000)
    expect(value('Balance sheet', 'B32')).toBe(914250)
    for (const cell of ['B35', 'C35', 'B36']) expect(value('Balance sheet', cell)).toBe('✓ Yes')
    const from = 197250 + 62000 - 19000 - 9000 - 1500 + 8000 + 4500 + 7000
    expect(value('Cash flow statement', 'B17')).toBe(from)
    expect(value('Cash flow statement', 'B20')).toBe(-95000)
    expect(value('Cash flow statement', 'B25')).toBe(-45000 + 20000 - 60000)
    expect(value('Cash flow statement', 'B26')).toBe(195250 - 126000)
    expect(value('Cash flow statement', 'C26')).toBe(126000 - 96000)
    for (const cell of ['B31', 'C31']) expect(value('Cash flow statement', cell)).toBe('✓ Yes')
  })

  it('bank reconciliation: both sides come to the same adjusted balance', async () => {
    const { value } = await open(template('bank-reconciliation').build())
    const bank = 19037.8 + 3460 - 415.2 - 725
    expect(value('Reconciliation', 'B11')).toBeCloseTo(bank, 6)
    expect(value('Reconciliation', 'B17')).toBeCloseTo(18420.5 + 19706.35 - 16661.95, 6)
    expect(value('Reconciliation', 'B21')).toBeCloseTo(21464.9 + 14.2 - 32.5 - 89, 6)
    expect(value('Reconciliation', 'B5')).toBe(0)
    expect(value('Reconciliation', 'B25')).toBe('✓ Yes')
    expect(column(value, 'Reconciliation', 'E', 6, 8)).toEqual(['CHQ 1040', 'CHQ 1042', ''])
    expect(value('Reconciliation', 'E16')).toBe('DEP 215')
    expect(column(value, 'Reconciliation', 'G', 23, 26)).toEqual([-89, 14.2, -32.5, ''])
    expect(value('Book transactions', 'G8')).toBe('✓ Matched')
  })

  it('bank reconciliation: a payment typed twice in the books matches once', async () => {
    const data = template('bank-reconciliation').build()
    const rows = data.sheets!.books!.cellData!
    for (const c of [1, 4]) rows[22][c].v = rows[8][c].v
    rows[22][3] = { s: rows[22][3].s }
    rows[22][4].t = 2
    const { value } = await open(data)
    expect(value('Book transactions', 'G9')).toBe('✓ Matched')
    expect(value('Book transactions', 'G23')).toBe('Outstanding')
  })

  it('receivables: the buckets, the customers and the allowance add up', async () => {
    const { value } = await open(template('receivables-aging').build())
    const buckets = [2050 + 1480 + 8100 + 2620 + 1730 + 7450 + 1980 + 560 + 6300, 1860 + 4200 + 640 + 1150 + 3900, 3600 + 1275 + 1140, 980 + 720, 750]
    expect(column(value, 'Aging', 'B', 30, 34)).toEqual(buckets)
    const total = buckets.reduce((a, b) => a + b, 0)
    expect(total).toBe(52485)
    expect(value('Aging', 'G4')).toBe(total)
    expect(value('Aging', 'G24')).toBe(total)
    expect(value('Aging', 'G5')).toBe(total - buckets[0])
    expect(value('Aging', 'G7')).toBeCloseTo(322.7 + 352.5 + 601.5 + 425 + 375, 6)
    expect(value('Aging', 'B7')).toBe('✓ Yes')
    expect(value('Invoices', 'I6')).toBe(100)
    expect(value('Invoices', 'J8')).toBe('Paid')
  })

  it('payables: what is due when, the discounts worth taking and the payment run', async () => {
    const { value } = await open(template('payables-schedule').build())
    const week = 860 + 2400 + 318.4
    const month = week + 3150 + 412.5 + 290 + 5600 + 1980 + 1475 + 2260
    const later = 1150 + 2700 + 4300
    expect(value('Schedule', 'J4')).toBeCloseTo(1240 + month + later, 6)
    expect(column(value, 'Schedule', 'J', 5, 7).map(Number)).toEqual([1240, week, month].map((n) => expect.closeTo(n, 6)))
    expect(value('Schedule', 'J8')).toBeCloseTo(112 + 19.8 + 5.75 + 45.2, 6)
    expect(value('Schedule', 'J9')).toBeCloseTo(112 + 19.8 + 45.2, 6)
    const run = 1240 + week + 5488 + 1960.2 + 2214.8
    expect(value('Schedule', 'F4')).toBeCloseTo(run, 6)
    expect(value('Schedule', 'F6')).toBeCloseTo(20000 - run, 6)
    expect(value('Schedule', 'A14')).toBe('1 Jun')
    expect(value('Schedule', 'B14')).toBeCloseTo(week, 6)
    expect(value('Schedule', 'B23')).toBeCloseTo(0, 6)
    expect(column(value, 'Schedule', 'A', 27, 34)).toEqual(['B-301', 'B-302', 'B-305', 'B-306', 'B-312', 'B-313', 'B-318', ''])
  })

  it('depreciation: four methods worked out by hand, and the switch to equal amounts', async () => {
    const { value } = await open(template('depreciation-schedule').build())
    const [cost, salvage, life] = [50000, 5000, 10]
    let [declining, double] = [cost, cost]
    for (let year = 1; year <= life; year++) {
      const a = Math.max(0, Math.min(declining * 0.25, declining - salvage))
      const b = Math.max(0, Math.min(double - salvage, Math.max(double * 0.2, (double - salvage) / (life - year + 1))))
      declining -= a
      double -= b
      const r = 15 + year
      expect(value('Schedule', `C${r}`)).toBeCloseTo(4500, 6)
      expect(value('Schedule', `D${r}`)).toBeCloseTo(a, 6)
      expect(value('Schedule', `E${r}`)).toBeCloseTo(b, 6)
      expect(value('Schedule', `F${r}`)).toBeCloseTo((45000 * (life - year + 1)) / 55, 6)
      expect(value('Schedule', `I${r}`)).toBeCloseTo(declining, 6)
    }
    expect(value('Schedule', 'J25')).toBeCloseTo(salvage, 6)
    expect(value('Schedule', 'K25')).toBeCloseTo(salvage, 6)
    expect(value('Schedule', 'A26')).toBe('')
    // Year 3 of double declining: 50,000 × 0.8 × 0.8 × 0.2.
    expect(value('Schedule', 'I4')).toBeCloseTo(6400, 6)
    expect(value('Schedule', 'I5')).toBeCloseTo(25600, 6)
    expect(value('Schedule', 'I9')).toBeCloseTo(1 - 0.1 ** 0.1, 9)
  })

  it('payroll: a salaried and an hourly person by hand, and a payslip that agrees', async () => {
    const { value } = await open(template('payroll').build())
    // Salaried 4,800, 6% pension: taxable 4,512, so 512 is taxed at the higher rate.
    expect(value('Register', 'J10')).toBeCloseTo(4512, 6)
    expect(value('Register', 'K10')).toBeCloseTo(3000 * 0.2 + 512 * 0.4, 6)
    expect(value('Register', 'M10')).toBeCloseTo(4800 - 288 - 804.8 - 288, 6)
    expect(value('Register', 'P10')).toBeCloseTo(4800 * 1.14, 6)
    // Hourly: 160 hours and 12 of overtime at 16.25.
    const gross = 160 * 16.25 + 12 * 16.25 * 1.5
    expect(value('Register', 'H15')).toBeCloseTo(gross, 6)
    const net = gross - 86.78 - Math.round((gross - 86.78 - 1000) * 20) / 100 - Math.round(gross * 6) / 100
    expect(value('Register', 'M15')).toBeCloseTo(net, 6)
    expect(value('Payslip', 'D20')).toBeCloseTo(net, 6)
    expect(value('Payslip', 'D12')).toBeCloseTo(gross, 6)
    expect(value('Payslip', 'E12')).toBeCloseTo(5 * 2600 + gross, 6)
    expect(Number(value('Payslip', 'D12')) - Number(value('Payslip', 'D18'))).toBeCloseTo(net, 6)
    expect(Number(value('Payslip', 'E12')) - Number(value('Payslip', 'E18'))).toBeCloseTo(Number(value('Payslip', 'E20')), 6)
    expect(value('Register', 'B6')).toBe(8)
    // A salaried hour of overtime: 3,900 ÷ 160 × 1.5.
    expect(value('Register', 'G11')).toBeCloseTo(Math.round(4 * 1.5 * 3900 / 160 * 100) / 100, 6)
  })

  it('sales tax: a quarter to pay, a quarter to reclaim, and net from gross', async () => {
    const { value } = await open(template('sales-tax').build())
    const collected = [2360, 4337, 3010, 0]
    const paid = [290 + 2900 + 62 + 24 + 236, 324 + 89 + 410 + 23 + 268, 316 + 48 + 380 + 20.5 + 252, 0]
    expect(column(value, 'Return', 'C', 30, 33)).toEqual(collected.map((n) => expect.closeTo(n, 6)))
    expect(column(value, 'Return', 'D', 30, 33)).toEqual(paid.map((n) => expect.closeTo(n, 6)))
    expect(value('Return', 'E30')).toBeCloseTo(-1152, 6)
    expect(value('Return', 'A13')).toBe('Tax to pay')
    expect(value('Return', 'C13')).toBeCloseTo(3223, 6)
    expect(value('Return', 'B6')).toBe('Apr to Jun 2026')
    expect(value('Return', 'D25')).toBeCloseTo(4337, 6)
    expect(value('Return', 'F25')).toBeCloseTo(1114, 6)
    expect(value('Return', 'B7')).toBe(0)
    expect([value('Sales', 'G7'), value('Sales', 'H7'), value('Sales', 'I7')]).toEqual([900, 180, 1080])
  })

  it('petty cash: the tin agrees with the book, and the top-up brings back the float', async () => {
    const { value } = await open(template('petty-cash').build())
    const spent = [18.5 + 7.5 + 31.6, 26.95 + 19.49, 14.6 + 16.2 + 8.35, 22.4 + 12.75, 11.25, 9.8]
    expect(column(value, 'Petty cash', 'K', 9, 14)).toEqual(spent.map((n) => expect.closeTo(n, 6)))
    const balance = 300 + 99.75 - spent.reduce((a, b) => a + b, 0)
    expect(balance).toBeCloseTo(200.36, 6)
    expect(value('Petty cash', 'G4')).toBeCloseTo(balance, 6)
    expect(value('Petty cash', 'G22')).toBeCloseTo(balance, 6)
    expect(value('Petty cash', 'G5')).toBeCloseTo(99.64, 6)
    expect(value('Petty cash', 'G6')).toBe('✓ Yes')
    expect(value('Cash count', 'G4')).toBeCloseTo(200.36, 6)
    expect(value('Cash count', 'G7')).toBe('✓ Agrees')
    expect(value('Cash count', 'G10')).toBeCloseTo(99.64, 6)
  })

  it('job costing: forecast against estimate, percent complete and work in progress', async () => {
    const { value } = await open(template('job-costing').build())
    expect(column(value, 'Summary', 'F', 11, 17)).toEqual([35490, 15130, 35530, 27020, 9496, 8104, 0])
    expect(column(value, 'Summary', 'E', 11, 17)).toEqual([35700, 15200, 49500, 28600, 20100, 10900, 38000])
    expect(column(value, 'Summary', 'C', 11, 17)).toEqual(['Finished', 'Finished', 'In progress', 'In progress', 'In progress', 'In progress', 'Not started'])
    expect(column(value, 'Summary', 'P', 11, 17)).toEqual(['✓ Within', '✓ Within', '✓ Within', 'Over budget', '✓ Within', '✓ Within', '✓ Within'])
    expect(value('Summary', 'H14')).toBe(31820)
    expect(value('Summary', 'J14')).toBe(39000 - 31820)
    expect(value('Summary', 'O13')).toBe(Math.round((64000 * 35530) / 48730) - 40000)
    expect(value('Summary', 'O14')).toBe(Math.round((39000 * 27020) / 31820) - 35000)
    expect(value('Summary', 'M4')).toBe(1)
    const forecast = 35490 + 15130 + 48730 + 31820 + 19896 + 10804 + 38000
    expect(value('Summary', 'H4')).toBe(48000 + 22500 + 64000 + 39000 + 27500 + 14800 + 52000 - forecast)
    expect(column(value, 'Summary', 'D', 31, 34)).toEqual([11020, 9150, 4650, 2200])
    expect(value('Summary', 'E33')).toBe(4200 - 4650)
  })
})
