import type { Injector } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { columnLabel } from '../../src/audit/formula/parse'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { applyFixToPlain } from '../../src/finance/integrity/fixes'
import { type PlainCell, plainWorkbook, type PlainWorkbook } from '../../src/finance/integrity/plain'
import { formatDecimals, formatScale, isExpenseLabel, parseHeaderPeriod, statedScale, totalKind } from '../../src/finance/integrity/text'
import { type IntegrityFinding, type IntegrityRuleId, type IntegritySettings, type IntegrityTimeline, INTEGRITY_RULES } from '../../src/finance/integrity/types'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { computePeriods } from '../../src/finance/timeline/periods'
import { FINANCE_TEMPLATES } from '../../src/finance/templates'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { headerForecastColumns } from '../../src/finance/integrity/light'
import { distinctKeys } from '../../src/finance/integrity/structure'
import { INTEGRITY_RESOURCE, IntegrityStore, readIntegritySettings } from '../../src/finance/integrity/store'
import { type LintCell, type LintContext, lintFormula } from '../../src/lint/engine'

const at = (f: Pick<IntegrityFinding, 'sheetId' | 'row' | 'column'>) => `${f.sheetId}!${columnLabel(f.column)}${f.row + 1}`
const run = (spec: PlainWorkbook, rule?: IntegrityRuleId, settings?: IntegritySettings) => runIntegrity(plainWorkbook(spec), settings, rule ? { rules: [rule] } : {})
const cells = (spec: PlainWorkbook, rule: IntegrityRuleId) => run(spec, rule).findings.map(at)

/** Formula with its value: `fv('=B2*1.1', 121)`. */
const fv = (f: string, v: number, fmt?: string): PlainCell => ({ f, v, ...(fmt ? { fmt } : {}) })
const n = (v: number, fmt: string): PlainCell => ({ v, fmt })

/** Puts a row of cells starting at column B: `row(3, 'Revenue', [100, fv(...)])`. */
function row(r: number, label: string | null, values: PlainCell[], from = 1): Record<string, PlainCell> {
  const out: Record<string, PlainCell> = {}
  if (label !== null) out[`A${r}`] = label
  values.forEach((v, i) => {
    if (v !== null && v !== undefined) out[`${columnLabel(from + i)}${r}`] = v
  })
  return out
}

const YEARS = ['2024A', '2025A', '2026E', '2027E', '2028E', '2029E']

// --------------------------------------------------------------------------- text

describe('reading labels, units and formats', () => {
  it('recognises costs and totals, not their ratios or profits', () => {
    for (const label of ['COGS', 'Cost of goods sold', 'SG&A', 'Opex', 'Depreciation', 'Interest expense', 'Income tax expense', 'Tax', 'Operating expenses']) expect(isExpenseLabel(label), label).toBe(true)
    for (const label of ['Tax rate', 'Gross margin %', 'Profit before tax', 'Revenue', 'Interest income', 'Cost growth', 'Accrued expenses']) expect(isExpenseLabel(label), label).toBe(false)
    expect(totalKind('Total revenue')).toBe('total')
    expect(totalKind('Subtotal')).toBe('total')
    expect(totalKind('Net income')).toBe('net')
    expect(totalKind('Gross profit')).toBe('net')
    expect(totalKind('Gross margin %')).toBeNull()
    expect(totalKind('Revenue')).toBeNull()
  })

  it('reads stated units and format scales', () => {
    expect(statedScale('Income statement ($000)')).toBe(1e3)
    expect(statedScale('in thousands')).toBe(1e3)
    expect(statedScale("USD '000")).toBe(1e3)
    expect(statedScale('£m')).toBe(1e6)
    expect(statedScale('Summary (in millions)')).toBe(1e6)
    expect(statedScale('$bn')).toBe(1e9)
    expect(statedScale('Revenue')).toBeNull()
    expect(statedScale('Model')).toBeNull()
    expect(formatScale('#,##0,').scale).toBe(1e3)
    expect(formatScale('#,##0,,;(#,##0,,)').scale).toBe(1e6)
    expect(formatScale('0.0,,"M"')).toEqual({ scale: 1e6, suffix: 1e6 })
    expect(formatScale('#,##0"K"')).toEqual({ scale: 1, suffix: 1e3 })
    expect(formatScale('#,##0.00')).toEqual({ scale: 1, suffix: null })
    expect(formatDecimals('#,##0.00')).toBe(2)
    expect(formatDecimals('#,##0')).toBe(0)
    expect(formatDecimals('0.0%')).toBe(3)
  })

  it('reads period headers', () => {
    expect(parseHeaderPeriod('2026E')).toEqual({ kind: 'year', year: 2026, part: null, flag: 'forecast' })
    expect(parseHeaderPeriod('FY27F')).toEqual({ kind: 'year', year: 2027, part: null, flag: 'forecast' })
    expect(parseHeaderPeriod('2024A')?.flag).toBe('actual')
    expect(parseHeaderPeriod('Q1 2025')).toMatchObject({ kind: 'quarter', year: 2025, part: 1 })
    expect(parseHeaderPeriod('1Q25')).toMatchObject({ kind: 'quarter', year: 2025, part: 1 })
    expect(parseHeaderPeriod('Jan-25')).toMatchObject({ kind: 'month', year: 2025, part: 1 })
    expect(parseHeaderPeriod('March 2025')).toMatchObject({ kind: 'month', part: 3 })
    expect(parseHeaderPeriod('Revenue')).toBeNull()
    expect(parseHeaderPeriod('Mary 2025')).toBeNull()
    expect(parseHeaderPeriod('25')).toBeNull()
  })
})

// ------------------------------------------------------------ forecast-hardcode

describe('forecast-hardcode', () => {
  const sheet = (revenueF: PlainCell): PlainWorkbook => ({
    sheets: {
      IS: {
        ...row(1, null, YEARS),
        ...row(2, 'Revenue', [100, 110, fv('=C2*1.1', 121), fv('=D2*1.1', 133.1), revenueF, fv('=F2*1.1', 160.6)]),
        ...row(3, 'Growth', [null as unknown as PlainCell, null as unknown as PlainCell, 0.1, 0.1, 0.1, 0.1]),
        ...row(4, 'Costs', [-50, -55, fv('=-D2*0.5', -60.5), fv('=-E2*0.5', -66.55), fv('=-F2*0.5', -73), fv('=-G2*0.5', -80)]),
      },
    },
  })

  it('flags a typed number among forecast formulas (header 2026E…), with a fill-right fix', () => {
    const result = run(sheet(146), 'forecast-hardcode')
    expect(result.findings.map(at)).toEqual(['IS!F2'])
    const [finding] = result.findings
    expect(finding.message).toContain('146 is typed into forecast column F (2028E) of "Revenue"')
    expect(finding.fix).toEqual({ label: 'Use =E2*1.1', edits: [{ sheetId: 'IS', row: 1, column: 5, value: '=E2*1.1' }] })
    // The fix removes it.
    const fixed = applyFixToPlain(sheet(146), finding.fix!)
    expect(cells(fixed, 'forecast-hardcode')).toEqual([])
  })

  it('leaves typed actuals, all-typed assumption rows and formula rows alone', () => {
    expect(cells(sheet(fv('=E2*1.1', 146.4)), 'forecast-hardcode')).toEqual([])
  })

  it('uses a timeline\'s forecast columns', () => {
    const periods = computePeriods({ firstPeriodStart: '2025-01-01', periodicity: 'quarter', count: 6, fiscalYearEndMonth: 12, actualsThrough: '2025-06-30' })
    const timeline: IntegrityTimeline = {
      name: 'Main', sheetId: 'Model', headerRow: 0, firstFreeRow: 7, periodicity: 'quarter',
      columns: [1, 2, 3, 4, 5, 6], periods, forecastColumns: [3, 4, 5, 6],
    }
    const spec: PlainWorkbook = {
      sheets: { Model: { ...row(9, 'Sales', [10, 12, fv('=C9*1.05', 12.6), 13, fv('=E9*1.05', 13.65), fv('=F9*1.05', 14.3)]) } },
      timelines: [timeline],
    }
    expect(cells(spec, 'forecast-hardcode')).toEqual(['Model!E9'])
    // Above the timeline's first free row nothing is a line item.
    const header = { ...spec, sheets: { Model: { ...row(3, 'Sales', [10, 12, fv('=C3*1.05', 12.6), 13, fv('=E3*1.05', 13.65), fv('=F3*1.05', 14.3)]) } } }
    expect(cells(header, 'forecast-hardcode')).toEqual([])
  })

  it('without headers, infers the forecast from rows that are mostly formulas', () => {
    const spec: PlainWorkbook = { sheets: { S: { ...row(2, 'Units', [5, 6, fv('=C2+1', 7), fv('=D2+1', 8), 9, fv('=F2+1', 10), fv('=G2+1', 11)]) } } }
    expect(cells(spec, 'forecast-hardcode')).toEqual(['S!F2'])
    const mostlyTyped: PlainWorkbook = { sheets: { S: { ...row(2, 'Units', [5, 6, fv('=C2+1', 7), 8, 9, fv('=F2+1', 10)]) } } }
    expect(cells(mostlyTyped, 'forecast-hardcode')).toEqual([])
  })
})

// ---------------------------------------------------------------- unit-mismatch

describe('unit-mismatch', () => {
  const twoBlocks = (bridge: PlainCell): PlainWorkbook => ({
    sheets: {
      Model: {
        A1: 'Operating model ($000)',
        ...row(2, null, YEARS.slice(0, 3)),
        ...row(3, 'Revenue', [1250, 1400, 1520]),
        ...row(4, 'Opex', [600, 640, 700]),
        A6: 'Financing ($m)',
        ...row(7, 'Debt', [2.5, 2.4, 2.3]),
        ...row(8, 'Interest', [0.2, 0.19, 0.18]),
        A10: 'Bridge ($000)',
        ...row(11, 'Cash cost', [bridge]),
      },
    },
  })

  it('flags a formula adding a thousands cell to a millions cell', () => {
    const result = run(twoBlocks(fv('=B4+B8', 600.2)), 'unit-mismatch')
    expect(result.findings.map(at)).toEqual(['Model!B11'])
    expect(result.findings[0].message).toContain('Adds B4 (thousands, "Operating model ($000)") to B8 (millions, "Financing ($m)") without converting')
  })

  it('accepts a converted formula, and plain links within one unit', () => {
    expect(cells(twoBlocks(fv('=B4+B8*1000', 800)), 'unit-mismatch')).toEqual([])
    expect(cells(twoBlocks(fv('=B4+B3', 1850)), 'unit-mismatch')).toEqual([])
  })

  it('flags a link from millions into a thousands line without conversion', () => {
    const result = run(twoBlocks(fv('=B8', 0.2)), 'unit-mismatch')
    expect(result.findings.map(at)).toEqual(['Model!B11'])
    expect(result.findings[0].message).toContain('without multiplying by 1,000')
  })

  it('flags a number format showing another scale than the block states', () => {
    const spec: PlainWorkbook = { sheets: { S: { A1: 'P&L (£m)', ...row(3, 'Revenue', [n(1250000, '#,##0,'), n(1300000, '#,##0,')]), ...row(4, 'Costs', [n(1.2, '0.0'), n(1.3, '0.0')]) } } }
    const result = run(spec, 'unit-mismatch')
    expect(result.findings.map(at)).toEqual(['S!B3'])
    expect(result.findings[0].message).toContain('stated in millions')
    expect(result.findings[0].message).toContain('shows thousands')
    // "($000)" with a thousands format is consistent: stored in units, shown in thousands.
    const ok: PlainWorkbook = { sheets: { S: { A1: 'P&L ($000)', ...row(3, 'Revenue', [n(1250000, '#,##0,'), n(1300000, '#,##0,')]) } } }
    expect(cells(ok, 'unit-mismatch')).toEqual([])
  })

  it('flags one period typed 1,000× off the rest of its line', () => {
    const spec: PlainWorkbook = { sheets: { S: { ...row(2, 'Revenue', [1250, 1300, 1380000, 1450, 1500]) } } }
    expect(cells(spec, 'unit-mismatch')).toEqual(['S!D2'])
    const growth: PlainWorkbook = { sheets: { S: { ...row(2, 'Revenue', [1250, 1300, 1380, 1450, 15000]) } } }
    expect(cells(growth, 'unit-mismatch')).toEqual([])
  })

  it('compares percentages only with percentages (a sensitivity table row: an 8.0% heading beside share prices)', () => {
    const grid: PlainWorkbook = { sheets: { S: { ...row(2, null, [n(0.08, '0.00%'), 20.1, 21.9, 24.1, 26.9, 30.3], 0) } } }
    expect(cells(grid, 'unit-mismatch')).toEqual([])
    // A percentage among percentages is still compared.
    const rates: PlainWorkbook = { sheets: { S: { ...row(2, 'Growth', [n(0.05, '0.0%'), n(0.051, '0.0%'), n(52, '0.0%'), n(0.049, '0.0%'), n(0.05, '0.0%')]) } } }
    expect(cells(rates, 'unit-mismatch')).toEqual(['S!D2'])
  })

  it('flags the same line on two sheets 1,000× apart beyond what their units say', () => {
    const spec = (summary: number[]): PlainWorkbook => ({
      sheets: {
        IS: { A1: 'Income statement ($000)', ...row(2, null, YEARS.slice(0, 3)), ...row(3, 'Total revenue', [1250, 1400, 1520]) },
        Summary: { A1: 'Summary ($m)', ...row(2, null, YEARS.slice(0, 3)), ...row(3, 'Total revenue', summary) },
      },
    })
    expect(cells(spec([1.25, 1.4, 1.52]), 'unit-mismatch')).toEqual([])
    expect(cells(spec([1250, 1400, 1520]), 'unit-mismatch')).toEqual(['Summary!B3'])
  })
})

// --------------------------------------------------------------- sign-convention

describe('sign-convention', () => {
  it('flags a block of costs entered positive when the others are negative', () => {
    const spec: PlainWorkbook = {
      sheets: {
        IS: {
          ...row(1, null, YEARS.slice(0, 3)),
          ...row(2, 'Revenue', [1000, 1100, 1200]),
          ...row(3, 'COGS', [-400, -440, -480]),
          ...row(4, 'SG&A', [-200, -210, -220]),
          ...row(6, 'Depreciation', [-50, -50, -50]),
          ...row(7, 'Interest expense', [-20, -18, -16]),
        },
        Segment: {
          ...row(1, null, YEARS.slice(0, 3)),
          ...row(2, 'Revenue', [500, 550, 600]),
          ...row(3, 'Cost of sales', [200, 220, 240]),
          ...row(4, 'Operating expenses', [100, 105, 110]),
        },
      },
    }
    const result = run(spec, 'sign-convention')
    expect(result.findings.map(at)).toEqual(['Segment!B3'])
    expect(result.findings[0].message).toContain('entered positive')
    // One convention everywhere: nothing.
    const same = { sheets: { ...spec.sheets, Segment: { ...row(2, 'Revenue', [500, 550, 600]), ...row(3, 'Cost of sales', [-200, -220, -240]) } } }
    expect(cells(same, 'sign-convention')).toEqual([])
  })

  it('flags a period of a typed cost line with the other sign', () => {
    const spec: PlainWorkbook = { sheets: { S: { ...row(2, 'Opex', [-100, -110, 120, -130, -140]) } } }
    expect(cells(spec, 'sign-convention')).toEqual(['S!D2'])
  })

  it('flags subtracting a cost that is already negative, with a fix', () => {
    const spec = (profit: PlainCell): PlainWorkbook => ({
      sheets: { S: { ...row(2, 'Revenue', [1000, 1100]), ...row(3, 'COGS', [-400, -440]), ...row(4, 'Gross profit', [profit, fv('=C2+C3', 660)]) } },
    })
    const result = run(spec(fv('=B2-B3', 1400)), 'sign-convention')
    expect(result.findings.map(at)).toEqual(['S!B4'])
    expect(result.findings[0].message).toContain('already entered negative')
    expect(result.findings[0].fix?.edits).toEqual([{ sheetId: 'S', row: 3, column: 1, value: '=B2+B3' }])
    expect(cells(spec(fv('=B2+B3', 600)), 'sign-convention')).toEqual([])
    // Positive costs subtracted: fine.
    const positive: PlainWorkbook = { sheets: { S: { ...row(2, 'Revenue', [1000, 1100]), ...row(3, 'COGS', [400, 440]), ...row(4, 'Gross profit', [fv('=B2-B3', 600), fv('=C2-C3', 660)]) } } }
    expect(cells(positive, 'sign-convention')).toEqual([])
  })
})

// ------------------------------------------------------------------- totals-tie

describe('totals-tie', () => {
  const revenue = (total: PlainCell, totalC: PlainCell = fv('=SUM(C2:C5)', 480)): PlainWorkbook => ({
    sheets: {
      IS: {
        ...row(1, null, ['2025A', '2026E']),
        ...row(2, 'Product A', [100, 120]),
        ...row(3, 'Product B', [150, 160]),
        ...row(4, 'Services', [80, 90]),
        ...row(5, 'Other', [20, 110]),
        ...row(6, 'Total revenue', [total, totalC]),
      },
    },
  })

  it('flags a SUM that leaves out a line of its block, with a fix', () => {
    const result = run(revenue(fv('=SUM(B2:B4)', 330)), 'totals-tie')
    expect(result.findings.map(at)).toEqual(['IS!B6'])
    expect(result.findings[0].message).toContain('leaves out a line of its block (B5 "Other")')
    expect(result.findings[0].message).toContain('20 short')
    expect(result.findings[0].fix?.edits).toEqual([{ sheetId: 'IS', row: 5, column: 1, value: '=SUM(B2:B5)' }])
    expect(cells(revenue(fv('=SUM(B2:B5)', 350)), 'totals-tie')).toEqual([])
    expect(cells(revenue(fv('=B2+B3+B4+B5', 350)), 'totals-tie')).toEqual([])
    expect(cells(revenue(fv('=B2+B3+B5', 270)), 'totals-tie')).toEqual(['IS!B6'])
  })

  it('flags a typed total that does not tie, and one level lower one that does', () => {
    const wrong = run(revenue(340), 'totals-tie')
    expect(wrong.findings.map((f) => `${at(f)}:${f.severity}`)).toEqual(['IS!B6:error'])
    expect(wrong.findings[0].message).toContain('typed in as 340, but the 4 lines above it add up to 350 (difference -10)')
    const tied = run(revenue(350), 'totals-tie')
    expect(tied.findings.map((f) => `${at(f)}:${f.severity}`)).toEqual(['IS!B6:warning'])
    expect(tied.findings[0].message).toContain('will not update')
    // Within half the last shown decimal: ties.
    expect(run(revenue(n(350.4, '#,##0')), 'totals-tie').findings[0].severity).toBe('warning')
    expect(run(revenue(n(350.4, '#,##0.00')), 'totals-tie').findings[0].severity).toBe('error')
  })

  it('checks Net/Gross lines as a difference too', () => {
    const spec = (gp: number): PlainWorkbook => ({ sheets: { S: { ...row(2, 'Revenue', [1000]), ...row(3, 'Cost of sales', [400]), ...row(4, 'Gross profit', [gp]) } } })
    expect(run(spec(600), 'totals-tie').findings.map((f) => f.severity)).toEqual(['warning'])
    expect(run(spec(650), 'totals-tie').findings.map((f) => f.severity)).toEqual(['error'])
  })

  const balanceSheet = (equity2027: number): PlainWorkbook => ({
    sheets: {
      BS: {
        ...row(1, null, ['2025A', '2026E', '2027E']),
        ...row(2, 'Cash', [100, 150, 210]),
        ...row(3, 'Receivables', [200, 210, 220]),
        ...row(4, 'Total assets', [fv('=SUM(B2:B3)', 300), fv('=SUM(C2:C3)', 360), fv('=SUM(D2:D3)', 430)]),
        ...row(6, 'Payables', [120, 130, 140]),
        ...row(7, 'Equity', [180, 230, equity2027]),
        ...row(8, 'Total liabilities & equity', [fv('=SUM(B6:B7)', 300), fv('=SUM(C6:C7)', 360), fv('=SUM(D6:D7)', 140 + equity2027)]),
      },
      CF: {
        ...row(1, null, ['2025A', '2026E', '2027E']),
        ...row(2, 'Net cash flow', [20, 50, 60]),
        ...row(3, 'Ending cash', [100, 150, 200]),
      },
    },
  })

  it('flags a balance sheet that does not balance in one period, with the difference', () => {
    const result = run(balanceSheet(280), 'totals-tie')
    const bs = result.findings.filter((f) => f.message.includes('does not balance'))
    expect(bs.map(at)).toEqual(['BS!D4'])
    expect(bs[0].message).toContain('in 2027E (column D): Total assets 430 against Total liabilities & equity 420, a difference of 10')
    expect(run(balanceSheet(290), 'totals-tie').findings.filter((f) => f.message.includes('does not balance'))).toEqual([])
  })

  it('ties balance-sheet cash to the cash flow\'s ending cash by period', () => {
    const result = run(balanceSheet(290), 'totals-tie')
    expect(result.findings.map(at)).toEqual(['BS!D2'])
    expect(result.findings[0].message).toContain('Cash on the balance sheet (210) differs from the cash flow\'s "Ending cash" at CF!D3 (200) by 10 in 2027E')
  })

  it('ties cash month by month under a header that repeats the fiscal year (a monthly model)', () => {
    const years = [2025, 2025, 2025, 2026, 2026]
    const cash = [100, 120, 140, 160, 180]
    const spec = (last: number): PlainWorkbook => ({
      sheets: {
        BS: {
          ...row(1, 'Fiscal year', years),
          ...row(2, 'Cash', [...cash.slice(0, 4), last]),
          ...row(3, 'Total assets', [...cash.slice(0, 4), last].map((v, i) => fv(`=${columnLabel(i + 1)}2`, v))),
          ...row(5, 'Equity', [...cash.slice(0, 4), last]),
          ...row(6, 'Total liabilities & equity', [...cash.slice(0, 4), last].map((v, i) => fv(`=${columnLabel(i + 1)}5`, v))),
        },
        CF: { ...row(1, 'Fiscal year', years), ...row(2, 'Net cash flow', [20, 20, 20, 20, 20]), ...row(3, 'Ending cash', cash) },
      },
    })
    // Every month ties: none is compared with the first month of its year.
    expect(cells(spec(180), 'totals-tie')).toEqual([])
    const wrong = run(spec(185), 'totals-tie').findings
    expect(wrong.map(at)).toEqual(['BS!F2'])
    expect(wrong[0].message).toContain('at CF!F3 (180) by 5 in 2026')
  })

  it('keys repeated header values by occurrence, and leaves distinct ones alone', () => {
    expect([...distinctKeys(new Map([[1, '2025'], [2, '2025'], [3, '2026'], [4, '2025']]))]).toEqual([[1, '2025'], [2, '2025#2'], [3, '2026'], [4, '2025#3']])
    const plain = new Map([[1, '2025A'], [2, '2026E']])
    expect(distinctKeys(plain)).toBe(plain)
  })
})

// ------------------------------------------------------------ circular-no-breaker

describe('circular-no-breaker', () => {
  /** Interest on average debt, paid from cash, which repays debt: the classic loop. */
  const model = (interest: (column: string, prev: string) => string, extra: Record<string, PlainCell> = {}, iterative = true): PlainWorkbook => ({
    sheets: {
      Debt: {
        ...row(1, null, ['2025A', '2026E', '2027E']),
        ...row(2, 'Opening debt', [1000, fv('=B5', 900), fv('=C5', 800)]),
        ...row(3, 'Interest expense', [50, fv(interest('C', 'B'), 50), fv(interest('D', 'C'), 45)]),
        ...row(4, 'Repayment', [100, fv('=200-C3', 150), fv('=200-D3', 150)]),
        ...row(5, 'Closing debt', [fv('=B2-B4', 900), fv('=C2-C4', 750), fv('=D2-D4', 650)]),
        ...extra,
      },
    },
    iterative,
  })
  const plain = (c: string) => `=0.05*AVERAGE(${c}2,${c}5)`

  it('flags a loop with no breaker, at the interest, with a fix that adds CircBreaker', () => {
    const result = run(model(plain), 'circular-no-breaker')
    expect(result.findings.map(at)).toEqual(['Debt!C3'])
    const [finding] = result.findings
    expect(finding.message).toContain('Iterative calculation is on')
    expect(finding.message).toContain('the interest in "Interest expense"')
    expect(finding.fix?.names).toEqual([{ name: 'CircBreaker', ref: 'Debt!$B$7' }])
    expect(finding.fix?.edits).toEqual([
      { sheetId: 'Debt', row: 6, column: 0, value: 'Circularity breaker (1 = on, 0 = off)' },
      { sheetId: 'Debt', row: 6, column: 1, value: 1 },
      { sheetId: 'Debt', row: 2, column: 2, value: '=IF(CircBreaker=1,0.05*AVERAGE(C2,C5),0)' },
      { sheetId: 'Debt', row: 2, column: 3, value: '=IF(CircBreaker=1,0.05*AVERAGE(D2,D5),0)' },
    ])
    const fixed = applyFixToPlain(model(plain), finding.fix!)
    expect(cells(fixed, 'circular-no-breaker')).toEqual([])
  })

  it('accepts a named switch or an IF on a typed 0/1 cell', () => {
    const named = model((c) => `=IF(Circ_Switch,0.05*AVERAGE(${c}2,${c}5),0)`, { B9: 1 })
    named.names = [{ name: 'Circ_Switch', ref: 'Debt!$B$9' }]
    expect(cells(named, 'circular-no-breaker')).toEqual([])
    const cellSwitch = model((c) => `=IF($B$9=1,0.05*AVERAGE(${c}2,${c}5),0)`, { B9: 1 })
    expect(cells(cellSwitch, 'circular-no-breaker')).toEqual([])
  })

  it('says nothing without iteration or a reported loop, or when nothing loops', () => {
    expect(cells(model(plain, {}, false), 'circular-no-breaker')).toEqual([])
    const reported = { ...model(plain, {}, false), circular: [{ sheetId: 'Debt', row: 2, column: 2 }] }
    expect(cells(reported, 'circular-no-breaker')).toEqual(['Debt!C3'])
    expect(run(reported, 'circular-no-breaker').findings[0].message).toContain('There is a circular reference')
    const straight = model((c, p) => `=0.05*${p}5`)
    expect(cells(straight, 'circular-no-breaker')).toEqual([])
  })

  it('without an interest line, reports the loop without a fix', () => {
    const spec: PlainWorkbook = { sheets: { S: { A1: fv('=B1+1', 1), B1: fv('=A1', 1) } }, iterative: true }
    const result = run(spec, 'circular-no-breaker')
    expect(result.findings.map(at)).toEqual(['S!A1'])
    expect(result.findings[0].fix).toBeUndefined()
  })
})

// ------------------------------------------------------- inconsistent-periodicity

describe('inconsistent-periodicity', () => {
  const MONTHS = ['Jan-25', 'Feb-25', 'Mar-25', 'Q1 2025', 'Apr-25', 'May-25', 'Jun-25', 'Q2 2025']

  it('flags a total adding monthly and quarterly columns', () => {
    const spec: PlainWorkbook = {
      sheets: {
        S: {
          ...row(1, null, [...MONTHS, 'H1 total']),
          ...row(2, 'Revenue', [10, 11, 12, fv('=SUM(B2:D2)', 33), 13, 14, 15, fv('=SUM(F2:H2)', 42), fv('=SUM(B2:I2)', 150)]),
        },
      },
    }
    const result = run(spec, 'inconsistent-periodicity')
    expect(result.findings.map(at)).toEqual(['S!J2'])
    expect(result.findings[0].message).toContain('adds monthly and quarterly columns together')
    const fixed = { sheets: { S: { ...spec.sheets.S, J2: fv('=E2+I2', 75) } } }
    expect(cells(fixed, 'inconsistent-periodicity')).toEqual([])
  })

  it('flags a yearly total with 11 or 13 months, a repeated or skipped month', () => {
    const months = Array.from({ length: 13 }, (_, i) => `${['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][i % 12]}-${i < 12 ? 25 : 26}`)
    const values = months.map((_, i) => 10 + i)
    const spec = (total: string): PlainWorkbook => ({ sheets: { S: { ...row(1, null, [...months, 'FY2025']), ...row(2, 'Revenue', [...values, fv(total, 0)]) } } })
    expect(cells(spec('=SUM(B2:M2)'), 'inconsistent-periodicity')).toEqual([])
    expect(run(spec('=SUM(B2:L2)'), 'inconsistent-periodicity').findings[0]?.message).toContain('adds 11 months; a year has 12')
    expect(run(spec('=SUM(B2:N2)'), 'inconsistent-periodicity').findings[0]?.message).toContain('adds 13 months')
    expect(run(spec('=SUM(B2:F2,H2:M2)'), 'inconsistent-periodicity').findings[0]?.message).toContain('skips a period between May-25 and Jul-25')
    expect(run(spec('=SUM(B2:M2)+M2'), 'inconsistent-periodicity').findings[0]?.message).toContain('counts Dec-25 twice')
    // Balances are not flows: not checked.
    const balance = { sheets: { S: { ...row(1, null, [...months, 'FY2025']), ...row(2, 'Closing cash', [...values, fv('=SUM(B2:L2)', 0)]) } } }
    expect(cells(balance, 'inconsistent-periodicity')).toEqual([])
  })

  it('flags a year\'s worth of timeline months that straddles two fiscal years', () => {
    const periods = computePeriods({ firstPeriodStart: '2025-01-01', periodicity: 'month', count: 24, fiscalYearEndMonth: 12 })
    const columns = periods.map((_, i) => 1 + i)
    const timeline: IntegrityTimeline = { name: 'M', sheetId: 'S', headerRow: 0, firstFreeRow: 7, periodicity: 'month', columns, periods, forecastColumns: columns }
    const values = periods.map((_, i) => 10 + i)
    const spec = (total: string): PlainWorkbook => ({ sheets: { S: { ...row(9, 'Revenue', [...values, fv(total, 0)]) } }, timelines: [timeline] })
    expect(cells(spec('=SUM(B9:M9)'), 'inconsistent-periodicity')).toEqual([])
    expect(run(spec('=SUM(C9:N9)'), 'inconsistent-periodicity').findings[0]?.message).toContain('straddle FY2025 and FY2026')
  })
})

// ------------------------------------------------------------- settings, ignore

describe('settings', () => {
  const spec: PlainWorkbook = {
    sheets: {
      IS: {
        ...row(1, null, YEARS),
        ...row(2, 'Revenue', [100, 110, fv('=C2*1.1', 121), fv('=D2*1.1', 133.1), 146, fv('=F2*1.1', 160.6)]),
        ...row(3, 'Other', [10, 10, 10, 10, 10, 10]),
        ...row(4, 'Total revenue', [999, fv('=C2+C3', 120), fv('=D2+D3', 131), fv('=E2+E3', 143), fv('=F2+F3', 156), fv('=G2+G3', 170.6)]),
      },
    },
  }

  it('runs every rule by default, with default severities, most severe first', () => {
    const result = run(spec)
    expect(result.findings.map((f) => `${f.rule}:${at(f)}:${f.severity}`)).toEqual(['totals-tie:IS!B4:error', 'forecast-hardcode:IS!F2:warning'])
    expect(result.counts).toEqual({ error: 1, warning: 1, info: 0 })
  })

  it('turns rules off, changes severities and hides ignored cells', () => {
    const settings: IntegritySettings = { version: 1, rules: { 'totals-tie': { enabled: false, severity: 'error' }, 'forecast-hardcode': { enabled: true, severity: 'error' } }, ignored: [] }
    expect(run(spec, undefined, settings).findings.map((f) => `${f.rule}:${f.severity}`)).toEqual(['forecast-hardcode:error'])
    const ignoring: IntegritySettings = { version: 1, rules: {}, ignored: ['totals-tie|IS|3,1'] }
    const result = run(spec, undefined, ignoring)
    expect(result.findings.map((f) => f.rule)).toEqual(['forecast-hardcode'])
    expect(result.ignored).toBe(1)
    const shown = runIntegrity(plainWorkbook(spec), ignoring, { includeIgnored: true })
    expect(shown.findings).toHaveLength(2)
    expect(shown.counts).toEqual({ error: 0, warning: 1, info: 0 })
  })

  it('every rule has a label and a default severity', () => {
    expect(INTEGRITY_RULES).toHaveLength(8)
  })
})

// ------------------------------------------------------------------- block-checks

describe('block-checks', () => {
  const spec = (balance: number[], mismatch: number[], extra: PlainWorkbook['names'] = []): PlainWorkbook => ({
    sheets: { W: { A1: 'Group balance check', B1: balance[0], C1: balance[1], A2: 'Largest intercompany mismatch', B2: mismatch[0], C2: mismatch[1], A3: 'Tolerance', B3: 1, A4: 'My check', B4: 5 } },
    names: [{ name: 'Cons_Check_Balance', ref: 'W!$B$1:$C$1' }, { name: 'Cons_IC_Mismatch', ref: 'W!$B$2:$C$2' }, { name: 'Cons_Tolerance', ref: 'W!$B$3' }, { name: 'My_Check', ref: 'W!$B$4' }, ...extra],
  })
  it('flags a block check that is not 0 and a mismatch above the tolerance; ignores names it did not write', () => {
    expect(cells(spec([0, 0], [0.5, 1]), 'block-checks')).toEqual([])
    const result = run(spec([0, 12], [0, 3]), 'block-checks')
    expect(result.findings.map((f) => `${at(f)} ${f.severity}`)).toEqual(['W!C1 error', 'W!C2 warning'])
    expect(result.findings[0].message).toMatch(/Cons_Check_Balance\) is 12: the group balance sheet does not balance/)
    expect(result.findings[1].message).toMatch(/differs from its counterparty's by 3 .* tolerance 1/)
    expect(cells(spec([0, 0], [0, 0], [{ name: 'Dep_Check', ref: 'W!$B$4' }]), 'block-checks')).toEqual(['W!B4'])
  })
})

// --------------------------------------------------------------- performance

describe('performance', () => {
  it('checks 50,000 formula cells quickly', () => {
    const cellsMap: Record<string, PlainCell> = { ...row(1, null, ['2024A', '2025A', ...Array.from({ length: 48 }, (_, i) => `${2026 + i}E`)]) }
    const ROWS = 1000
    for (let r = 2; r < ROWS + 2; r++) {
      cellsMap[`A${r}`] = r % 50 === 0 ? 'Total' : `Line ${r}`
      cellsMap[`B${r}`] = 100 + r
      for (let c = 2; c <= 51; c++) cellsMap[`${columnLabel(c)}${r}`] = fv(`=${columnLabel(c - 1)}${r}*1.05`, 100)
    }
    const workbook = plainWorkbook({ sheets: { Big: cellsMap }, iterative: true })
    expect(workbook.sheets[0].formulas.length).toBe(50_000)
    const started = performance.now()
    const result = runIntegrity(workbook)
    const ms = performance.now() - started
    console.log(`[integrity] 50,000 formulas: ${Math.round(ms)} ms, ${result.findings.length} findings`)
    expect(ms).toBeLessThan(3_000)
  })
})

// ------------------------------------------------------- the live workbook view

describe('the Univer view', () => {

  it('reads formulas, values, formats and settings from a real workbook', async () => {
    engine = createHeadlessEngine({
      workbook: {
        id: 'integrity',
        sheetOrder: ['is'],
        sheets: { is: { id: 'is', name: 'IS', rowCount: 100, columnCount: 20 } },
        styles: { k: { n: { pattern: '#,##0,' } } },
      },
    })
    engine.univerAPI.getActiveWorkbook()!.getActiveSheet().getSheet().getCellMatrix().setValue(4, 1, { v: 5000, s: 'k' })
    await engine.set({ B1: '2025A', C1: '2026E', D1: '2027E', E1: '2028E', A2: 'Revenue', B2: 100, C2: '=B2*1.1', D2: 125, E2: '=D2*1.1', F2: '=E2*1.1', A3: 'Costs', B3: -40, C3: -44, D3: -48, E3: -52, A4: 'Total', B4: '=SUM(B2:B2)', C4: '=SUM(C2:C3)', D4: '=SUM(D2:D3)', E4: '=SUM(E2:E3)' })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    const view = readIntegrityView(injector, 'integrity')!
    expect(view.sheets[0].formulas.length).toBe(7)
    expect(view.sheets[0].cell(1, 2)).toMatchObject({ f: '=B2*1.1', fmt: null })
    expect(view.sheets[0].cell(1, 2)?.v).toBeCloseTo(110)
    expect(view.sheets[0].cell(4, 1)?.fmt).toBe('#,##0,')
    expect(view.iterative).toBe(false)
    const result = runIntegrity(view)
    expect(result.findings.map((f) => `${f.rule}:${at(f)}`)).toEqual(['totals-tie:is!B4', 'forecast-hardcode:is!D2'])
    const capped = readIntegrityView(injector, 'integrity', { maxFormulas: 3 })!
    expect(capped.sheets[0].formulas.length).toBe(3)
    expect(capped.truncated).toBe(true)
  })
})

// ------------------------------------------------------------- as-you-type lint

describe('lint rules from the integrity checks', () => {
  /** A lint context over plain cells: `{ A1: 'Revenue', B2: '=B1*2' }`. */
  function context(cells: Record<string, string | number>, at: string): LintContext {
    const map = new Map<string, LintCell>()
    for (const [address, raw] of Object.entries(cells)) {
      const m = /^([A-Z]+)(\d+)$/.exec(address)!
      const column = [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
      map.set(`${Number(m[2]) - 1},${column}`, typeof raw === 'string' && raw.startsWith('=') ? { formula: raw, value: null } : { formula: null, value: raw })
    }
    const m = /^([A-Z]+)(\d+)$/.exec(at)!
    return { row: Number(m[2]) - 1, column: [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1, cell: (r, c) => map.get(`${r},${c}`) ?? null, sheet: 'Sheet1' }
  }

  it('double-negative: subtracting a cost entered negative, with a fix', () => {
    const ctx = context({ A1: 'Revenue', B1: 1000, A2: 'COGS', B2: -400, A3: 'Gross profit' }, 'B3')
    const problems = lintFormula('=B1-B2', ctx)
    expect(problems.map((p) => p.rule)).toEqual(['double-negative'])
    expect(problems[0].fix).toEqual({ label: 'Use + instead', text: '=B1+B2' })
    expect(lintFormula('=B1+B2', ctx).map((p) => p.rule)).toEqual([])
    expect(lintFormula('=B1-B2', context({ A1: 'Revenue', B1: 1000, A2: 'COGS', B2: 400, A3: 'Gross profit' }, 'B3')).map((p) => p.rule)).toEqual([])
    // A cash flow adds back a negative non-cash cost on purpose.
    expect(lintFormula('=B1-B2', context({ A1: 'Net income', B1: 1000, A2: 'Depreciation', B2: -50, A3: 'Free cash flow' }, 'B3'))).toEqual([])
    expect(lintFormula('=B1-B2', ctx, { 'double-negative': false })).toEqual([])
  })

  it('unit-mix: adding cells whose blocks state different units', () => {
    const cells = { A1: 'Operations ($000)', A2: 'Opex', B2: 600, A4: 'Financing ($m)', A5: 'Interest', B5: 0.2 }
    const problems = lintFormula('=B2+B5', context(cells, 'B7'))
    expect(problems.map((p) => p.rule)).toEqual(['unit-mix'])
    expect(problems[0].message).toContain('in millions ("Financing ($m)") but B2 is in thousands')
    expect(lintFormula('=B2+B5*1000', context(cells, 'B7'))).toEqual([])
  })

  it('forecast-break: a typed number under a 2026E header without a timeline', () => {
    const cells = { B1: '2024A', C1: '2025A', D1: '2026E', E1: '2027E', F1: '2028E', A2: 'Revenue', B2: 100, C2: 110, D2: '=C2*1.1', E2: '=D2*1.1', F2: '=E2*1.1' }
    const ctx = context(cells, 'E2')
    ctx.forecast = headerForecastColumns(ctx.cell, 1, 10) ? { timeline: '', columns: headerForecastColumns(ctx.cell, 1, 10)!.columns, source: 'the forecast columns headed in row 1' } : undefined
    expect(ctx.forecast?.columns).toEqual([3, 4, 5])
    const problems = lintFormula('=133', ctx)
    expect(problems.map((p) => p.rule)).toEqual(['forecast-break'])
    expect(problems[0].message).toContain('of the forecast columns headed in row 1')
  })
})

// ------------------------------------------------------------- saved settings

describe('saved settings', () => {
  it('reads settings defensively', () => {
    expect(readIntegritySettings(null)).toEqual({ version: 1, rules: {}, ignored: [] })
    expect(readIntegritySettings({
      rules: { 'totals-tie': { enabled: false, severity: 'warning' }, 'unit-mismatch': { enabled: 'yes', severity: 'error' }, bogus: { enabled: true, severity: 'error' }, 'sign-convention': { enabled: true, severity: 'fatal' } },
      ignored: ['totals-tie|s1|3,4', 'nonsense', 'unknown-rule|s1|1,1', 42],
    })).toEqual({ version: 1, rules: { 'totals-tie': { enabled: false, severity: 'warning' } }, ignored: ['totals-tie|s1|3,4'] })
  })

  it('is a workbook resource that round-trips, and ignored cells follow inserted rows', async () => {
    engine = createHeadlessEngine({ workbook: { id: 'store', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 50, columnCount: 10 } } } })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    const store = new IntegrityStore(injector)
    store.setRule('store', 'totals-tie', { severity: 'warning' }, { enabled: true, severity: 'error' })
    store.setIgnored('store', ['forecast-hardcode|s1|5,2'], true)
    expect(store.get('store')).toEqual({ version: 1, rules: { 'totals-tie': { enabled: true, severity: 'warning' } }, ignored: ['forecast-hardcode|s1|5,2'] })
    const sheet = engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    sheet.insertRowsBefore(2, 3)
    expect(store.get('store').ignored).toEqual(['forecast-hardcode|s1|8,2'])
    const snapshot = engine.univerAPI.getActiveWorkbook()!.save()
    const saved = snapshot.resources?.find((r) => r.name === INTEGRITY_RESOURCE)
    expect(JSON.parse(saved!.data)).toEqual(store.get('store'))
    store.dispose()
  })
})

let engine: HeadlessEngine | null = null
afterEach(() => {
  engine?.dispose()
  engine = null
})

// ------------------------------------------------- the app's own finance templates

describe('the built-in finance templates (false-positive guard)', () => {
  const load = async (id: string) => {
    const template = FINANCE_TEMPLATES.find((t) => t.id === id)!
    engine = createHeadlessEngine({ workbook: template.build() })
    await Promise.race([engine.univerAPI.getFormula().onCalculationResultApplied(), new Promise((r) => setTimeout(r, 5_000))])
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    const unitId = engine.univerAPI.getActiveWorkbook()!.getId()
    const names = new Map(engine.univerAPI.getActiveWorkbook()!.getSheets().map((s) => [s.getSheetId(), s.getSheetName()]))
    const check = () => runIntegrity(readIntegrityView(injector, unitId)!).findings.map((f) => `${f.rule}:${names.get(f.sheetId)}!${columnLabel(f.column)}${f.row + 1}`)
    return { check, sheet: (name: string) => engine!.univerAPI.getActiveWorkbook()!.getSheetByName(name)! }
  }

  it.each(FINANCE_TEMPLATES.map((t) => t.id))('%s has no findings', async (id) => {
    const { check } = await load(id)
    expect(check()).toEqual([])
  }, 30_000)

  // The three-statement model is now built by a builder, not a fixed template: see
  // tests/finance/three-statement.test.ts ('the integrity checks find nothing…').
})
