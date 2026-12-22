/**
 * Templates for the gallery's Finance group: corporate finance, valuation and planning worksheets (after the finance models of src/finance/templates), built in code with sheet-builder.ts. Pure.
 *
 * Project appraisal, cost of capital, budget against actual, 13-week cash forecast, ratio
 * analysis, subscription metrics, cap table, debt schedule and covenants, merger model, lease or
 * buy, working capital and revenue forecast. They use this app's own finance functions where
 * those do the job (CAPM, WACC, CAGR, PAYBACK, DISCOUNTED.PAYBACK: Excel has none of them) and
 * say so on the sheet. Every figure is made up; "random" sample data comes from a fixed seed.
 */
import type { IStyleData, IWorkbookData } from '@univerjs/presets'
import type { GeneralTemplate } from './general'
import {
  BAD, book, type Cell, col, colorScale, dateIn, DEC, formulaIs, GOOD, HEAD, header, INPUT, JAN1, KPI, LABEL, NOTE, NUM, numberIs, PCT, PCT1, pctIn, SECTION, sheet, SUB, textIs, TITLE, TOTAL, WARN,
} from './sheet-builder'
import { chart } from './template-charts'

const PCT2: IStyleData = { n: { pattern: '0.00%' } }
/** A multiple: 2.35x. */
const TIMES: IStyleData = { n: { pattern: '0.00"x"' } }
const ONE: IStyleData = { n: { pattern: '0.0' } }
/** A change, with its sign. */
const SIGNED: IStyleData = { n: { pattern: '+#,##0;-#,##0;0' } }
const SIGNED_PCT: IStyleData = { n: { pattern: '+0.0%;-0.0%;0.0%' } }
/** A whole amount that shows nothing for zero (a month with no figures yet, a holder with no shares). */
const QUIET: IStyleData = { n: { pattern: '#,##0;-#,##0;' } }
const QUIET_PCT: IStyleData = { n: { pattern: '0.0%;-0.0%;' } }
const MONTH = 'mmm yyyy'
const GAIN: IStyleData = { cl: { rgb: '#006100' } }
const LOSS: IStyleData = { cl: { rgb: '#9C0006' } }
/** A typed whole amount. */
const AMOUNT: IStyleData = { ...INPUT, ...NUM }
/** A result row that stands out: bold on the KPI green. */
const RESULT: IStyleData = { bl: 1, bg: { rgb: '#E2EFDA' } }
const APP_FUNCTIONS = 'of this app: Excel does not have'

/** A repeatable stream of numbers from 0 to 1 (mulberry32), so sample data never changes. */
function random(seed: number): () => number {
  let a = seed >>> 0
  return () => {
    a = (a + 0x6d2b79f5) >>> 0
    let t = Math.imul(a ^ (a >>> 15), 1 | a)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

/** `value` rounded to the nearest `step`. */
const round = (value: number, step: number): number => Math.round(value / step) * step

// ---------------------------------------------------------------- Project appraisal

function projectAppraisal(): Partial<IWorkbookData> {
  const ID = 'appraisal'
  const FIRST = 17
  const LAST = 27
  const flows = `F${FIRST}:F${LAST}`
  const cells: Record<string, Cell> = {
    A1: { v: 'Project Appraisal (NPV and IRR)', s: TITLE },
    A2: { v: 'Is a project worth its cost? Type the investment, revenue and costs year by year, pick a scenario, and read the verdict.', s: SUB },
    A4: { v: 'Discount rate', s: LABEL }, B4: { v: 0.1, s: pctIn('0.0%') },
    A5: { v: 'Reinvestment rate (for MIRR)', s: LABEL }, B5: { v: 0.08, s: pctIn('0.0%') },
    A6: { v: 'Scenario', s: LABEL }, B6: { v: 'Base', s: INPUT },
    A7: { v: 'Revenue factor in use', s: LABEL }, B7: { f: '=IFERROR(XLOOKUP(B6,A10:A12,B10:B12),1)', s: PCT },
    A9: { v: 'Scenario', s: HEAD }, B9: { v: 'Revenue factor', s: HEAD },
    A10: 'Base', B10: { v: 1, s: pctIn() },
    A11: 'Best', B11: { v: 1.15, s: pctIn() },
    A12: 'Worst', B12: { v: 0.85, s: pctIn() },

    D4: { v: 'Net present value (NPV)', s: KPI }, E4: { s: KPI }, F4: { f: `=NPV(B4,F${FIRST + 1}:F${LAST})+F${FIRST}`, s: { ...KPI, ...NUM } },
    D5: { v: 'Internal rate of return (IRR)', s: KPI }, E5: { s: KPI }, F5: { f: `=IFERROR(IRR(${flows}),"None")`, s: { ...KPI, ...PCT1 } },
    D6: { v: 'Modified IRR (MIRR)', s: LABEL }, F6: { f: `=IFERROR(MIRR(${flows},B4,B5),"")`, s: PCT1 },
    D7: { v: 'Payback (years)', s: LABEL }, F7: { f: `=IFERROR(PAYBACK(${flows}),"Never")`, s: ONE },
    D8: { v: 'Discounted payback (years)', s: LABEL }, F8: { f: `=IFERROR(DISCOUNTED.PAYBACK(${flows},B4),"Never")`, s: ONE },
    // The present value of everything the project brings in, per 1 of investment (also at its present value).
    D9: { v: 'Profitability index', s: LABEL }, F9: { f: `=LET(invested,SUMPRODUCT(B${FIRST}:B${LAST},G${FIRST}:G${LAST}),IF(invested=0,"",(F4+invested)/invested))`, s: DEC },
    D10: { v: 'Equivalent annual value', s: LABEL }, F10: { f: `=IFERROR(-PMT(B4,MAX(A${FIRST}:A${LAST}),F4),"")`, s: NUM },

    A14: { v: 'Verdict', s: KPI },
    B14: { f: '=IF(AND(ISNUMBER(F5),F4>0,F5>B4),"Worth doing: NPV is positive and the IRR beats the discount rate","Not worth doing at this rate")', s: LABEL },

    K16: { v: 'Discount rate', s: HEAD }, L16: { v: 'NPV', s: HEAD },
  }
  header(cells, FIRST - 1, ['Year', 'Investment', 'Revenue', 'Revenue used', 'Operating costs', 'Net cash flow', 'Discount factor', 'Present value', 'Cumulative PV'])
  // In thousands: a plant bought in year 0 and refitted in year 5.
  const investment = [650, 0, 0, 0, 0, 40, 0, 0, 0, 0, 0]
  const revenue = [0, 180, 240, 280, 300, 310, 310, 300, 290, 270, 250]
  const costs = [0, 110, 125, 135, 140, 145, 145, 142, 140, 135, 130]
  for (let year = 0; year <= 10; year++) {
    const r = FIRST + year
    cells[`A${r}`] = year
    cells[`B${r}`] = investment[year] ? { v: investment[year] * 1000, s: AMOUNT } : { s: AMOUNT }
    cells[`C${r}`] = revenue[year] ? { v: revenue[year] * 1000, s: AMOUNT } : { s: AMOUNT }
    cells[`D${r}`] = { f: `=C${r}*$B$7`, s: NUM }
    cells[`E${r}`] = costs[year] ? { v: costs[year] * 1000, s: AMOUNT } : { s: AMOUNT }
    cells[`F${r}`] = { f: `=D${r}-E${r}-B${r}`, s: NUM }
    cells[`G${r}`] = { f: `=1/(1+$B$4)^A${r}`, s: { n: { pattern: '0.000' } } }
    cells[`H${r}`] = { f: `=F${r}*G${r}`, s: NUM }
    cells[`I${r}`] = { f: year === 0 ? `=H${r}` : `=I${r - 1}+H${r}`, s: NUM }
    // The same flows at other discount rates: 0% to 20%.
    cells[`K${r}`] = { v: year * 0.02, s: PCT }
    cells[`L${r}`] = { f: `=NPV(K${r},$F$${FIRST + 1}:$F$${LAST})+$F$${FIRST}`, s: NUM }
  }
  // A blank row before the totals: the results above read the same columns.
  const total = LAST + 2
  cells[`A${total}`] = { v: 'Total', s: TOTAL }
  for (const c of 'BCDEFH') cells[`${c}${total}`] = { f: `=SUM(${c}${FIRST}:${c}${LAST})`, s: { ...TOTAL, ...NUM } }
  for (const c of 'GI') cells[`${c}${total}`] = { s: TOTAL }
  cells[`A${total + 2}`] = { v: `PAYBACK and DISCOUNTED.PAYBACK are functions ${APP_FUNCTIONS} them. The green row is the year the project has paid for itself in today's money.`, s: NOTE }
  cells[`A${total + 3}`] = { v: 'Cash flows fall at the end of each year; year 0 is today. The NPV table on the right crosses zero at the IRR.', s: NOTE }
  return book('Project Appraisal', [sheet(ID, 'Appraisal', cells, { 0: 230, 1: 120, 2: 120, 3: 130, 4: 135, 5: 130, 6: 125, 7: 130, 8: 130, 9: 24, 10: 110, 11: 130 }, undefined, {
    lists: [['B6', '=$A$10:$A$12']],
    formats: [
      formulaIs('A14:F14', '=LEFT($B$14,5)="Worth"', GOOD),
      formulaIs('A14:F14', '=LEFT($B$14,3)="Not"', BAD),
      // The year the cumulative present value first reaches zero.
      formulaIs(`A${FIRST}:I${LAST}`, `=AND(ISNUMBER($F$8),$A${FIRST}=ROUNDUP($F$8,0))`, GOOD),
      numberIs(`L${FIRST}:L${LAST}`, 'lessThan', 0, LOSS),
    ],
    drawings: [chart(ID, 'appraisal-npv', 'line', `K${FIRST - 1}:L${LAST}`, 'NPV by discount rate: it crosses zero at the IRR', { at: 'H3', width: 690, height: 290 },
      'Line chart of the project\'s net present value at discount rates from 0% to 20%; the line falls as the rate rises and crosses zero at the internal rate of return.', { headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- Cost of capital

function costOfCapital(): Partial<IWorkbookData> {
  const ID = 'wacc'
  const cells: Record<string, Cell> = {
    A1: { v: 'Cost of Capital (WACC)', s: TITLE },
    A2: { v: 'What the company\'s money costs: the return shareholders expect and the after-tax cost of debt, weighted by how much of each it uses.', s: SUB },
    A4: { v: 'Risk-free rate', s: LABEL }, B4: { v: 0.04, s: pctIn('0.00%') },
    A5: { v: 'Equity beta', s: LABEL }, B5: { v: 1.1, s: { ...INPUT, ...DEC } },
    A6: { v: 'Equity risk premium', s: LABEL }, B6: { v: 0.055, s: pctIn('0.00%') },
    A7: { v: 'Extra company premium (size, risk)', s: LABEL }, B7: { v: 0.01, s: pctIn('0.00%') },
    A8: { v: 'Cost of debt before tax', s: LABEL }, B8: { v: 0.06, s: pctIn('0.00%') },
    A9: { v: 'Tax rate', s: LABEL }, B9: { v: 0.25, s: pctIn('0.0%') },
    A10: { v: 'Market value of equity', s: LABEL }, B10: { v: 750000, s: AMOUNT },
    A11: { v: 'Market value of debt', s: LABEL }, B11: { v: 250000, s: AMOUNT },

    D4: { v: 'Cost of equity', s: LABEL }, F4: { f: '=CAPM(B4,B5,B6)+B7', s: PCT2 },
    D5: { v: 'Cost of debt after tax', s: LABEL }, F5: { f: '=B8*(1-B9)', s: PCT2 },
    D6: { v: 'Weight of equity', s: LABEL }, F6: { f: '=IF(B10+B11=0,"",B10/(B10+B11))', s: PCT1 },
    D7: { v: 'Weight of debt', s: LABEL }, F7: { f: '=IF(B10+B11=0,"",B11/(B10+B11))', s: PCT1 },
    D8: { v: 'WACC', s: KPI }, E8: { s: KPI }, F8: { f: '=IFERROR(WACC(B10,B11,F4,B8,B9),"")', s: { ...KPI, ...PCT2 } },
    D9: { v: 'The same, long-hand', s: LABEL }, F9: { f: '=IF(F6="","",F6*F4+F7*F5)', s: PCT2 },
    G9: { f: '=IF(OR(F8="",F9=""),"",IF(ABS(F8-F9)<0.0000001,"✓ they agree","The two differ"))', s: NOTE },
    D11: { v: `CAPM and WACC are functions ${APP_FUNCTIONS} them.`, s: NOTE },

    A13: { v: 'A beta from comparable companies', s: SECTION },
    A21: { v: 'Median unlevered beta', s: LABEL }, E21: { f: '=MEDIAN(E15:E19)', s: DEC },
    A22: { v: 'This company\'s debt / equity', s: LABEL }, E22: { f: '=IF(B10=0,"",B11/B10)', s: DEC },
    A23: { v: 'Beta relevered for this company', s: KPI }, B23: { s: KPI }, C23: { s: KPI }, D23: { s: KPI }, E23: { f: '=IF(E22="","",E21*(1+(1-B9)*E22))', s: { ...KPI, ...DEC } },
    A24: { v: 'Unlevered beta = levered beta ÷ (1 + (1 − tax) × debt/equity). Type the relevered beta into B5 to use it.', s: NOTE },

    H3: { v: 'WACC by debt share (across) and equity beta (down)', s: SECTION },
    H4: { v: 'Beta ↓   Debt share →', s: HEAD },
    Q3: { v: 'At this company\'s cost of equity', s: SECTION },
    Q4: { v: 'Debt share', s: HEAD }, R4: { v: 'WACC', s: HEAD },
    Q13: { v: 'The grid and the chart hold the cost of equity and of debt', s: NOTE },
    Q14: { v: 'fixed. In practice both rise as a company borrows more.', s: NOTE },
  }
  header(cells, 14, ['Peer', 'Levered beta', 'Debt / equity', 'Tax rate', 'Unlevered beta'])
  const peers: Array<[string, number, number, number]> = [['Peer A', 1.25, 0.45, 0.25], ['Peer B', 0.95, 0.2, 0.25], ['Peer C', 1.4, 0.8, 0.21], ['Peer D', 1.1, 0.3, 0.25], ['Peer E', 1.05, 0.1, 0.28]]
  peers.forEach(([name, beta, leverage, tax], i) => {
    const r = 15 + i
    cells[`A${r}`] = { v: name, s: INPUT }
    cells[`B${r}`] = { v: beta, s: { ...INPUT, ...DEC } }
    cells[`C${r}`] = { v: leverage, s: { ...INPUT, ...DEC } }
    cells[`D${r}`] = { v: tax, s: pctIn() }
    cells[`E${r}`] = { f: `=IF(OR(B${r}="",C${r}=""),"",B${r}/(1+(1-D${r})*C${r}))`, s: DEC }
  })
  const shares = [0, 0.1, 0.2, 0.3, 0.4, 0.5, 0.6]
  const betas = [0.8, 1, 1.2, 1.4, 1.6]
  shares.forEach((share, j) => {
    const c = col(8 + j)
    cells[`${c}4`] = { v: share, s: { ...HEAD, ...PCT } }
    // One formula for the whole grid: the debt share from its row 4, the beta from its column H.
    betas.forEach((_, i) => (cells[`${c}${5 + i}`] = { f: `=WACC(1-${c}$4,${c}$4,CAPM($B$4,$H${5 + i},$B$6)+$B$7,$B$8,$B$9)`, s: PCT2 }))
    cells[`Q${5 + j}`] = { v: share, s: PCT }
    cells[`R${5 + j}`] = { f: `=WACC(1-Q${5 + j},Q${5 + j},$F$4,$B$8,$B$9)`, s: PCT2 }
  })
  betas.forEach((beta, i) => (cells[`H${5 + i}`] = { v: beta, s: { ...LABEL, ...DEC } }))
  const widths: Record<number, number> = { 0: 260, 1: 110, 2: 110, 3: 110, 4: 120, 5: 110, 6: 150, 7: 170, 15: 24, 16: 110, 17: 110 }
  for (let c = 8; c <= 14; c++) widths[c] = 80
  return book('Cost of Capital', [sheet(ID, 'WACC', cells, widths, undefined, {
    // Cheap capital green, dear capital red.
    formats: [colorScale('I5:O9', ['#63BE7B', '#FFEB84', '#F8696B']), textIs('G9', 'The two differ', BAD)],
    drawings: [chart(ID, 'wacc-debt', 'line', 'Q4:R11', 'WACC as the share of debt grows', { at: 'H11', width: 730, height: 330 },
      'Line chart of the weighted average cost of capital for debt shares from 0% to 60%, at this company\'s cost of equity and cost of debt.', { headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- Budget against actual

/** One line of the budget: its name, whether more of it is good news, and how it is made up. */
type BudgetLine =
  | { kind: 'section'; label: string }
  | { kind: 'input'; label: string; better: 'Higher' | 'Lower'; budget: (month: number) => number; drift: [low: number, high: number] }
  | { kind: 'sum'; label: string; better: 'Higher' | 'Lower'; of: [first: number, last: number] }
  | { kind: 'less'; label: string; better: 'Higher' | 'Lower'; a: number; b: number }

/** Row numbers are those of the Budget and Actual sheets; the Variance sheet shows the same lines five rows lower. */
const BUDGET_LINES: Array<[row: number, line: BudgetLine]> = [
  [7, { kind: 'section', label: 'Revenue' }],
  [8, { kind: 'input', label: 'Product sales', better: 'Higher', budget: (m) => 120000 * 1.015 ** m, drift: [1.01, 1.08] }],
  [9, { kind: 'input', label: 'Services', better: 'Higher', budget: (m) => 45000 + 1500 * (m % 4), drift: [0.96, 1.04] }],
  [10, { kind: 'input', label: 'Other revenue', better: 'Higher', budget: () => 5000, drift: [0.8, 1.15] }],
  [11, { kind: 'sum', label: 'Total revenue', better: 'Higher', of: [8, 10] }],
  [12, { kind: 'section', label: 'Cost of sales' }],
  [13, { kind: 'input', label: 'Materials', better: 'Lower', budget: (m) => 0.38 * 120000 * 1.015 ** m, drift: [1.03, 1.1] }],
  [14, { kind: 'input', label: 'Direct labour', better: 'Lower', budget: (m) => 22000 + 200 * m, drift: [0.98, 1.03] }],
  [15, { kind: 'sum', label: 'Total cost of sales', better: 'Lower', of: [13, 14] }],
  [16, { kind: 'less', label: 'Gross profit', better: 'Higher', a: 11, b: 15 }],
  [17, { kind: 'section', label: 'Operating expenses' }],
  [18, { kind: 'input', label: 'Salaries', better: 'Lower', budget: (m) => (m < 6 ? 48000 : 50000), drift: [1, 1.012] }],
  [19, { kind: 'input', label: 'Rent and utilities', better: 'Lower', budget: () => 9500, drift: [0.99, 1.03] }],
  [20, { kind: 'input', label: 'Marketing', better: 'Lower', budget: (m) => (m % 6 === 2 ? 12000 : 8000), drift: [0.8, 0.96] }],
  [21, { kind: 'input', label: 'Software and IT', better: 'Lower', budget: () => 3200, drift: [1, 1.02] }],
  [22, { kind: 'input', label: 'Travel', better: 'Lower', budget: () => 2500, drift: [1.1, 1.5] }],
  [23, { kind: 'input', label: 'Other expenses', better: 'Lower', budget: () => 1800, drift: [0.85, 1.15] }],
  [24, { kind: 'sum', label: 'Total operating expenses', better: 'Lower', of: [18, 23] }],
  [25, { kind: 'less', label: 'Operating profit', better: 'Higher', a: 16, b: 24 }],
]
/** The sample has actual figures for the first eight months; the rest of the year is still to come. */
const MONTHS_OF_ACTUALS = 8

function budgetAgainstActual(): Partial<IWorkbookData> {
  // What happened: each budget figure moved by a draw from the line's range (the same draws every time).
  const next = random(11)
  const happened = new Map<number, number[]>()
  for (const [row, line] of BUDGET_LINES) {
    if (line.kind !== 'input') continue
    const [low, high] = line.drift
    happened.set(row, Array.from({ length: 12 }, (_, m) => round(round(line.budget(m), 100) * (low + (high - low) * next()), 10)))
  }
  const statement = (which: 'Budget' | 'Actual'): Record<string, Cell> => {
    const cells: Record<string, Cell> = which === 'Budget'
      ? {
          A1: { v: 'Budget', s: TITLE },
          A2: { v: 'The plan for the year. Type the first month and the yellow figures; the Actual and Variance sheets follow.', s: SUB },
          A4: { v: 'First month', s: LABEL }, B4: { v: JAN1, s: { ...INPUT, n: { pattern: MONTH } } },
        }
      : {
          A1: { v: 'Actual', s: TITLE },
          A2: { v: 'What really happened, on the same lines as the budget. Leave a month empty until its figures are in.', s: SUB },
          A4: { v: 'The months follow the first month on the Budget sheet.', s: NOTE },
        }
    cells.A6 = { v: 'Line', s: HEAD }
    cells.N6 = { v: 'Total', s: { ...HEAD, ht: 3 } }
    for (let m = 0; m < 12; m++) cells[`${col(1 + m)}6`] = { f: which === 'Budget' ? `=TEXT(EDATE($B$4,${m}),"${MONTH}")` : `=Budget!${col(1 + m)}6`, s: { ...HEAD, ht: 3 } }
    for (const [r, line] of BUDGET_LINES) {
      if (line.kind === 'section') {
        cells[`A${r}`] = { v: line.label, s: SECTION }
        continue
      }
      const look: IStyleData = line.kind === 'sum' ? TOTAL : line.kind === 'less' ? RESULT : {}
      // On the Actual sheet a month with no figures yet adds up to nothing, and shows nothing.
      const amount = which === 'Actual' ? QUIET : NUM
      cells[`A${r}`] = line.kind === 'input' ? line.label : { v: line.label, s: look }
      for (let m = 0; m < 12; m++) {
        const c = col(1 + m)
        if (line.kind === 'input') {
          const value = which === 'Budget' ? round(line.budget(m), 100) : m < MONTHS_OF_ACTUALS ? happened.get(r)![m] : undefined
          cells[`${c}${r}`] = value === undefined ? { s: AMOUNT } : { v: value, s: AMOUNT }
        } else {
          cells[`${c}${r}`] = { f: line.kind === 'sum' ? `=SUM(${c}${line.of[0]}:${c}${line.of[1]})` : `=${c}${line.a}-${c}${line.b}`, s: { ...look, ...amount } }
        }
      }
      cells[`N${r}`] = { f: `=SUM(B${r}:M${r})`, s: { ...look, ...amount, ...(line.kind === 'input' ? { bl: 1 } : {}) } }
    }
    cells.A26 = { v: 'Operating margin', s: NOTE }
    for (let m = 0; m <= 12; m++) cells[`${col(1 + m)}26`] = { f: `=IF(${col(1 + m)}11=0,"",${col(1 + m)}25/${col(1 + m)}11)`, s: { ...NOTE, ...PCT1 } }
    return cells
  }

  const V = 'variance'
  const FIRST = 12
  const LAST = 30
  const HELP = 20
  const months = `$O$${HELP}:$O$${HELP + 11}`
  /** How many figures were typed into a month of the Actual sheet (its column letter). */
  const typed = (c: string) => `COUNT(Actual!${c}8:${c}10,Actual!${c}13:${c}14,Actual!${c}18:${c}23)`
  const status = (variance: string, plan: string, better: string) =>
    `=IF(${variance}="","",IF(IF(${plan}=0,${variance}=0,ABS(${variance}/${plan})<=$B$7),"On budget",IF((${variance}>0)=(${better}="Higher"),"Favourable","Adverse")))`
  const cells: Record<string, Cell> = {
    A1: { v: 'Budget against Actual', s: TITLE },
    A2: { v: 'Pick a month: every line shows that month and the year to date against budget, and whether the difference is good news.', s: SUB },
    A4: { v: 'Month to report', s: LABEL }, B4: { f: `=IFERROR(INDEX(${months},MAX(1,B6)),"")`, s: { ...INPUT, ht: 3 } },
    A5: { v: 'Its number in the year', s: LABEL }, B5: { f: `=IFERROR(MATCH(B4,${months},0),0)` },
    A6: { v: 'Months with actual figures', s: LABEL }, B6: { f: `=COUNT(Q${HELP}:Q${HELP + 11})` },
    A7: { v: 'Counts as on budget within', s: LABEL }, B7: { v: 0.02, s: pctIn('0.0%') },
    A9: { f: `=IF(B5=0,"Pick a month from the list in B4.",IF(B5>B6,"There are no actual figures for "&B4&" yet: fill in the Actual sheet.","Showing "&B4&" and the "&B5&" months to date. B4 starts on the latest month that has actual figures; pick another from its list."))`, s: NOTE },

    D4: { v: 'Operating profit, year to date', s: KPI }, E4: { s: KPI }, F4: { s: KPI }, G4: { f: `=H${LAST}`, s: { ...KPI, ...NUM } },
    D5: { v: 'Budget for the same months', s: LABEL }, G5: { f: `=G${LAST}`, s: NUM },
    D6: { v: 'Ahead of budget (+) or behind (−)', s: LABEL }, G6: { f: `=I${LAST}`, s: { ...LABEL, ...SIGNED } }, H6: { f: `=K${LAST}`, s: LABEL },
    D7: { v: 'Biggest adverse line, year to date', s: LABEL }, G7: { f: `=IF(COUNT(M${FIRST + 1}:M${LAST - 2})=0,"",IF(MAX(M${FIRST + 1}:M${LAST - 2})<=0,"None",INDEX(A${FIRST + 1}:A${LAST - 2},MATCH(MAX(M${FIRST + 1}:M${LAST - 2}),M${FIRST + 1}:M${LAST - 2},0))))`, s: LABEL },
    D8: { v: 'It is adverse by', s: LABEL }, G8: { f: `=IF(OR(G7="",G7="None"),"",MAX(M${FIRST + 1}:M${LAST - 2}))`, s: NUM },

    B10: { f: '=IF(B5=0,"The month",B4)', s: SECTION }, G10: { v: 'Year to date', s: SECTION },
    [`O${HELP - 2}`]: { v: 'The chart reads this table.', s: NOTE },
  }
  for (const c of 'CDEFHIJK') cells[`${c}10`] = { s: SECTION }
  header(cells, FIRST - 1, ['Line', 'Budget', 'Actual', 'Variance', 'Variance %', 'Status', 'Budget', 'Actual', 'Variance', 'Variance %', 'Status', 'Better when', 'Adverse by, YTD'])
  header(cells, HELP - 1, ['Month', 'Budget', 'Actual'], 14)
  for (const [source, line] of BUDGET_LINES) {
    const r = source + 5
    if (line.kind === 'section') {
      cells[`A${r}`] = { v: line.label, s: SECTION }
      continue
    }
    const look: IStyleData = line.kind === 'sum' ? TOTAL : line.kind === 'less' ? RESULT : {}
    const to = (s: IStyleData): IStyleData => ({ ...look, ...s })
    cells[`A${r}`] = { f: `=Budget!A${source}`, s: look }
    cells[`B${r}`] = { f: `=IF($B$5=0,"",INDEX(Budget!$B${source}:$M${source},$B$5))`, s: to(NUM) }
    cells[`C${r}`] = { f: `=IF(OR($B$5=0,$B$5>$B$6),"",INDEX(Actual!$B${source}:$M${source},$B$5))`, s: to(NUM) }
    cells[`D${r}`] = { f: `=IF(C${r}="","",C${r}-B${r})`, s: to(SIGNED) }
    cells[`E${r}`] = { f: `=IF(OR(D${r}="",B${r}=0),"",D${r}/B${r})`, s: to(SIGNED_PCT) }
    cells[`F${r}`] = { f: status(`D${r}`, `B${r}`, `$L${r}`), s: look }
    // The year to date: the first months of the row, up to the month picked.
    cells[`G${r}`] = { f: `=IF($B$5=0,"",SUMPRODUCT(Budget!$B${source}:$M${source}*(SEQUENCE(1,12)<=$B$5)))`, s: to(NUM) }
    cells[`H${r}`] = { f: `=IF(OR($B$5=0,$B$5>$B$6),"",SUMPRODUCT(Actual!$B${source}:$M${source}*(SEQUENCE(1,12)<=$B$5)))`, s: to(NUM) }
    cells[`I${r}`] = { f: `=IF(H${r}="","",H${r}-G${r})`, s: to(SIGNED) }
    cells[`J${r}`] = { f: `=IF(OR(I${r}="",G${r}=0),"",I${r}/G${r})`, s: to(SIGNED_PCT) }
    cells[`K${r}`] = { f: status(`I${r}`, `G${r}`, `$L${r}`), s: look }
    cells[`L${r}`] = { v: line.better, s: INPUT }
    // Only the lines themselves: a total would always be the biggest.
    if (line.kind === 'input') cells[`M${r}`] = { f: `=IF(I${r}="","",MAX(0,IF($L${r}="Higher",-I${r},I${r})))`, s: QUIET }
  }
  for (let m = 0; m < 12; m++) {
    const r = HELP + m
    const c = col(1 + m)
    cells[`O${r}`] = { f: `=Budget!${c}6` }
    cells[`P${r}`] = { f: `=Budget!${c}25`, s: NUM }
    // A month with nothing typed in stays out of the chart.
    cells[`Q${r}`] = { f: `=IF(${typed(c)}=0,"",Actual!${c}25)`, s: NUM }
  }
  const wide: Record<number, number> = { 0: 220, 13: 100 }
  for (let c = 1; c <= 12; c++) wide[c] = 86
  return book('Budget against Actual', [
    sheet('budget', 'Budget', statement('Budget'), wide, { rows: 6, columns: 0 }),
    sheet('actual', 'Actual', statement('Actual'), wide, { rows: 6, columns: 0 }),
    sheet(V, 'Variance', cells, { 0: 230, 1: 100, 2: 100, 3: 100, 4: 100, 5: 110, 6: 100, 7: 100, 8: 100, 9: 100, 10: 110, 11: 110, 12: 130, 13: 24, 14: 100, 15: 110, 16: 110 }, undefined, {
      lists: [['B4', `=${months}`], ...BUDGET_LINES.filter(([, line]) => line.kind !== 'section').map(([row]): [string, string[]] => [`L${row + 5}`, ['Higher', 'Lower']])],
      formats: [
        textIs(`F${FIRST}:F${LAST}`, 'Favourable', GOOD), textIs(`F${FIRST}:F${LAST}`, 'Adverse', BAD),
        textIs(`K${FIRST}:K${LAST}`, 'Favourable', GOOD), textIs(`K${FIRST}:K${LAST}`, 'Adverse', BAD),
        textIs('H6', 'Favourable', GOOD), textIs('H6', 'Adverse', BAD),
      ],
      drawings: [chart(V, 'variance-profit', 'column', `O${HELP - 1}:Q${HELP + 11}`, 'Operating profit by month: budget and actual', { at: 'O3', width: 600, height: 350 },
        'Clustered column chart of the operating profit budgeted for each month of the year beside the actual operating profit of the months that have figures.', { headers: true, categories: true })],
    }),
  ])
}

// ---------------------------------------------------------------- 13-week cash forecast

function cashForecast(): Partial<IWorkbookData> {
  const ID = 'cash13'
  const WEEKS = 13
  const last = col(WEEKS)
  const total = col(WEEKS + 1)
  const across = (r: number) => `B${r}:${last}${r}`
  const cells: Record<string, Cell> = {
    A1: { v: '13-Week Cash Forecast', s: TITLE },
    A2: { v: 'The next quarter week by week: what comes in, what goes out, and whether cash stays above the minimum you want to hold.', s: SUB },
    A4: { v: 'Week starting (a Monday)', s: LABEL }, B4: { v: JAN1 + 4, s: dateIn },
    A5: { v: 'Opening cash', s: LABEL }, B5: { v: 55000, s: AMOUNT },
    A6: { v: 'Minimum cash to hold', s: LABEL }, B6: { v: 40000, s: AMOUNT },

    D4: { v: 'Lowest closing cash', s: KPI }, E4: { s: KPI }, F4: { s: KPI }, G4: { f: `=MIN(${across(24)})`, s: { ...KPI, ...NUM } },
    D5: { v: 'in the week starting', s: LABEL }, G5: { f: `=INDEX(${across(9)},MATCH(MIN(${across(24)}),${across(24)},0))`, s: { ...LABEL, ht: 3 } },
    D6: { v: 'Weeks under the minimum', s: LABEL }, G6: { f: `=COUNTIF(${across(26)},"<0")`, s: LABEL },
    I4: { v: 'Total receipts', s: LABEL }, L4: { f: `=${total}14`, s: NUM },
    I5: { v: 'Total payments', s: LABEL }, L5: { f: `=${total}22`, s: NUM },
    I6: { v: 'Change in cash over the 13 weeks', s: LABEL }, L6: { f: `=${total}23`, s: { ...LABEL, ...SIGNED } },

    A9: { v: 'Week starting', s: HEAD }, [`${total}9`]: { v: 'Total', s: { ...HEAD, ht: 3 } },
    A10: { v: 'Opening cash', s: LABEL },
    A11: { v: 'Receipts', s: SECTION },
    A14: { v: 'Total receipts', s: TOTAL },
    A15: { v: 'Payments', s: SECTION },
    A22: { v: 'Total payments', s: TOTAL },
    A23: { v: 'Net cash flow', s: LABEL },
    A24: { v: 'Closing cash', s: RESULT },
    A25: { v: 'Minimum cash to hold', s: NOTE },
    A26: { v: 'Headroom over the minimum', s: LABEL },
    A28: { v: 'A week whose closing cash is under the minimum turns red. Leave a cell empty where nothing is due.', s: NOTE },
  }
  // In thousands. Payroll every second week, rent and the loan monthly, tax once in the quarter.
  const lines: Array<[row: number, label: string, weeks: number[]]> = [
    [12, 'From customers', [62, 58, 71, 66, 59, 74, 68, 61, 77, 70, 64, 79, 73]],
    [13, 'Other receipts', [0, 0, 3.5, 0, 0, 0, 12, 0, 0, 3.5, 0, 0, 0]],
    [16, 'Suppliers', [31, 34, 29, 36, 30, 33, 35, 28, 34, 31, 36, 30, 33]],
    [17, 'Payroll', [0, 46, 0, 46, 0, 47, 0, 47, 0, 47, 0, 48, 0]],
    [18, 'Rent', [9, 0, 0, 0, 9, 0, 0, 0, 9, 0, 0, 0, 9]],
    [19, 'Tax', [0, 0, 0, 0, 0, 0, 52, 0, 0, 0, 0, 0, 0]],
    [20, 'Loan repayments', [0, 0, 0, 6.5, 0, 0, 0, 6.5, 0, 0, 0, 6.5, 0]],
    [21, 'Other payments', [2.5, 3, 2, 4, 2.5, 3, 2, 3.5, 2.5, 3, 2, 4, 2.5]],
  ]
  for (const [r, label, weeks] of lines) {
    cells[`A${r}`] = label
    weeks.forEach((amount, w) => (cells[`${col(1 + w)}${r}`] = amount ? { v: amount * 1000, s: AMOUNT } : { s: AMOUNT }))
  }
  for (let w = 0; w < WEEKS; w++) {
    const c = col(1 + w)
    cells[`${c}9`] = { f: `=TEXT($B$4+${7 * w},"d mmm")`, s: { ...HEAD, ht: 3 } }
    cells[`${c}10`] = { f: w === 0 ? '=$B$5' : `=${col(w)}24`, s: NUM }
    cells[`${c}14`] = { f: `=SUM(${c}12:${c}13)`, s: { ...TOTAL, ...NUM } }
    cells[`${c}22`] = { f: `=SUM(${c}16:${c}21)`, s: { ...TOTAL, ...NUM } }
    cells[`${c}23`] = { f: `=${c}14-${c}22`, s: { ...LABEL, ...NUM } }
    cells[`${c}24`] = { f: `=${c}10+${c}23`, s: { ...RESULT, ...NUM } }
    cells[`${c}25`] = { f: '=$B$6', s: { ...NOTE, ...NUM } }
    cells[`${c}26`] = { f: `=${c}24-${c}25`, s: { ...LABEL, ...NUM } }
  }
  // Totals of what flows; a balance has no total.
  for (const r of [12, 13, 14, 16, 17, 18, 19, 20, 21, 22, 23]) {
    cells[`${total}${r}`] = { f: `=SUM(${across(r)})`, s: { ...(r === 14 || r === 22 ? TOTAL : { bl: 1 }), ...NUM } }
  }
  const widths: Record<number, number> = { 0: 230, [WEEKS + 1]: 100, [WEEKS + 2]: 24 }
  for (let w = 1; w <= WEEKS; w++) widths[w] = 84
  return book('13-Week Cash Forecast', [sheet(ID, 'Cash forecast', cells, widths, undefined, {
    formats: [
      formulaIs(across(24), '=B24<$B$6', BAD), numberIs(across(26), 'lessThan', 0, BAD), numberIs(across(23), 'lessThan', 0, LOSS),
      formulaIs('G4', '=$G$4<$B$6', BAD), numberIs('G6', 'greaterThan', 0, BAD),
    ],
    // The week headers with the two rows under them: closing cash as columns, the minimum as a line across.
    drawings: [chart(ID, 'cash-closing', 'combo', `A9:${last}9`, 'Closing cash by week, against the minimum', { at: 'Q3', width: 680, height: 400 },
      'Chart of the closing cash balance at the end of each of the thirteen weeks as columns, with the minimum cash to hold drawn as a line across them.',
      { orientation: 'rows', headers: true, categories: true, also: [`A24:${last}25`] })],
  })])
}

// ---------------------------------------------------------------- Financial ratio analysis

function ratioAnalysis(): Partial<IWorkbookData> {
  const S = 'Statements'
  const years = ['FY2024', 'FY2025', 'FY2026']
  const statements: Record<string, Cell> = {
    A1: { v: 'Financial Statements', s: TITLE },
    A2: { v: 'Three years of accounts in the yellow cells (in thousands). The Ratios sheet reads them: there is nothing else to fill in.', s: SUB },
    A4: { v: 'Income statement', s: HEAD },
    A16: { v: 'Balance sheet', s: HEAD },
    A23: { v: 'Liabilities and equity', s: NOTE },
    A30: { v: 'Assets equal liabilities and equity?', s: NOTE },
  }
  // [row, label, three years] for what is typed; the rest are sums.
  const typed: Array<[number, string, number[]]> = [
    [5, 'Revenue', [4200, 4750, 5400]], [6, 'Cost of sales', [2520, 2800, 3130]], [8, 'Operating expenses', [1090, 1220, 1370]], [10, 'Depreciation', [140, 155, 170]],
    [12, 'Interest', [60, 55, 48]], [13, 'Tax', [98, 130, 171]],
    [17, 'Cash', [310, 420, 590]], [18, 'Receivables', [620, 680, 740]], [19, 'Inventory', [540, 580, 610]], [20, 'Other current assets', [90, 95, 100]], [21, 'Fixed assets', [1640, 1725, 1810]],
    [24, 'Payables', [430, 470, 520]], [25, 'Short-term debt', [180, 160, 140]], [26, 'Other current liabilities', [150, 165, 180]], [27, 'Long-term debt', [820, 730, 620]], [28, 'Equity', [1620, 1975, 2390]],
  ]
  const sums: Array<[number, string, (c: string) => string]> = [
    [7, 'Gross profit', (c) => `=${c}5-${c}6`], [9, 'EBITDA', (c) => `=${c}7-${c}8`], [11, 'Operating profit', (c) => `=${c}9-${c}10`], [14, 'Net income', (c) => `=${c}11-${c}12-${c}13`],
    [22, 'Total assets', (c) => `=SUM(${c}17:${c}21)`], [29, 'Total liabilities and equity', (c) => `=SUM(${c}24:${c}28)`],
  ]
  years.forEach((year, i) => {
    const c = 'BCD'[i]
    // Text, not a number: a year above a column of figures would read as one of them.
    statements[`${c}4`] = { v: year, s: { ...HEAD, ht: 3 } }
    statements[`${c}16`] = { f: `=${c}4`, s: { ...HEAD, ht: 3 } }
    for (const [r, , values] of typed) statements[`${c}${r}`] = { v: values[i], s: AMOUNT }
    for (const [r, , formula] of sums) statements[`${c}${r}`] = { f: formula(c), s: { ...(r === 14 ? RESULT : TOTAL), ...NUM } }
    statements[`${c}30`] = { f: `=IF(ROUND(${c}22-${c}29,2)=0,"✓","Out by "&TEXT(${c}22-${c}29,"#,##0"))`, s: { ...NOTE, ht: 3 } }
  })
  for (const [r, label] of typed) statements[`A${r}`] = label
  for (const [r, label] of sums) statements[`A${r}`] = { v: label, s: r === 14 ? RESULT : TOTAL }

  const R = 'ratios'
  const at = (c: string, r: number) => `${S}!${c}${r}`
  const currentLiabilities = (c: string) => `SUM(${S}!${c}24:${c}26)`
  const DAYS: IStyleData = { n: { pattern: '0' } }
  type Ratio = [label: string, formula: (c: string, r: number) => string, format: IStyleData, benchmark: number, better: 'Higher' | 'Lower']
  const sections: Array<[string, Ratio[]]> = [
    ['Liquidity', [
      ['Current ratio', (c) => `SUM(${S}!${c}17:${c}20)/${currentLiabilities(c)}`, TIMES, 1.5, 'Higher'],
      ['Quick ratio (cash and receivables)', (c) => `(${at(c, 17)}+${at(c, 18)})/${currentLiabilities(c)}`, TIMES, 1, 'Higher'],
      ['Cash ratio', (c) => `${at(c, 17)}/${currentLiabilities(c)}`, TIMES, 0.5, 'Higher'],
    ]],
    ['Leverage', [
      ['Debt to equity', (c) => `(${at(c, 25)}+${at(c, 27)})/${at(c, 28)}`, TIMES, 1, 'Lower'],
      ['Net debt to EBITDA', (c) => `(${at(c, 25)}+${at(c, 27)}-${at(c, 17)})/${at(c, 9)}`, TIMES, 2.5, 'Lower'],
      ['Interest cover (operating profit ÷ interest)', (c) => `${at(c, 11)}/${at(c, 12)}`, TIMES, 5, 'Higher'],
    ]],
    ['Profitability', [
      ['Gross margin', (c) => `${at(c, 7)}/${at(c, 5)}`, PCT1, 0.45, 'Higher'],
      ['Operating margin', (c) => `${at(c, 11)}/${at(c, 5)}`, PCT1, 0.12, 'Higher'],
      ['Net margin', (c) => `${at(c, 14)}/${at(c, 5)}`, PCT1, 0.08, 'Higher'],
      ['Return on assets', (c) => `${at(c, 14)}/${at(c, 22)}`, PCT1, 0.08, 'Higher'],
      ['Return on equity', (c) => `${at(c, 14)}/${at(c, 28)}`, PCT1, 0.15, 'Higher'],
      ['Return on capital employed', (c) => `${at(c, 11)}/(${at(c, 22)}-${currentLiabilities(c)})`, PCT1, 0.15, 'Higher'],
    ]],
    ['Efficiency', [
      ['Asset turnover', (c) => `${at(c, 5)}/${at(c, 22)}`, TIMES, 1.2, 'Higher'],
      ['Receivable days', (c) => `${at(c, 18)}/${at(c, 5)}*365`, DAYS, 47, 'Lower'],
      ['Inventory days', (c) => `${at(c, 19)}/${at(c, 6)}*365`, DAYS, 60, 'Lower'],
      ['Payable days', (c) => `${at(c, 24)}/${at(c, 6)}*365`, DAYS, 60, 'Higher'],
      // The three rows above it: days to collect, plus days in stock, less days to pay.
      ['Cash conversion cycle (days)', (c, r) => `${c}${r - 3}+${c}${r - 2}-${c}${r - 1}`, DAYS, 60, 'Lower'],
    ]],
    ['Growth', [
      ['Revenue growth', (c) => (c === 'B' ? '' : `${at(c, 5)}/${at(String.fromCharCode(c.charCodeAt(0) - 1), 5)}-1`), PCT1, 0.1, 'Higher'],
      ['Net income growth', (c) => (c === 'B' ? '' : `${at(c, 14)}/${at(String.fromCharCode(c.charCodeAt(0) - 1), 14)}-1`), PCT1, 0.15, 'Higher'],
    ]],
  ]
  const cells: Record<string, Cell> = {
    A1: { v: 'Financial Ratio Analysis', s: TITLE },
    A2: { v: 'Liquidity, leverage, profitability, efficiency and growth, worked out from the Statements sheet and held against benchmarks you set.', s: SUB },
    J4: { v: 'DuPont: what drives the return on equity', s: HEAD },
    J5: { v: 'Net margin', s: LABEL },
    J6: { v: '× Asset turnover', s: LABEL },
    J7: { v: '× Equity multiplier (assets ÷ equity)', s: LABEL },
    J8: { v: '= Return on equity', s: RESULT },
    J9: { v: 'Agrees with the return on equity on the left?', s: NOTE },
  }
  header(cells, 4, ['Ratio', '', '', '', 'Trend', 'Benchmark', 'Better when', 'Status'])
  cells.E4 = { v: 'Trend', s: { ...HEAD, ht: 2 } }
  let r = 5
  let returnOnEquity = 0
  const lists: Array<[string, string[]]> = []
  for (const [section, ratios] of sections) {
    cells[`A${r}`] = { v: section, s: SECTION }
    r++
    lists.push([`G${r}:G${r + ratios.length - 1}`, ['Higher', 'Lower']])
    for (const [label, formula, format, benchmark, better] of ratios) {
      if (label === 'Return on equity') returnOnEquity = r
      cells[`A${r}`] = label
      for (const c of 'BCD') {
        const body = formula(c, r)
        if (body) cells[`${c}${r}`] = { f: `=IFERROR(${body},"")`, s: format }
      }
      // The last two years: up, down, or within 1% of where it was.
      cells[`E${r}`] = { f: `=IF(OR(C${r}="",D${r}=""),"",IF(ABS(D${r}-C${r})<=0.01*ABS(C${r}),"►",IF(D${r}>C${r},"▲","▼")))`, s: { ht: 2 } }
      cells[`F${r}`] = { v: benchmark, s: { ...INPUT, ...format } }
      cells[`G${r}`] = { v: better, s: INPUT }
      cells[`H${r}`] = { f: `=IF(OR(D${r}="",F${r}=""),"",IF(IF(G${r}="Higher",D${r}>=F${r},D${r}<=F${r}),"On target",IF(ABS(D${r}-F${r})<=0.1*ABS(F${r}),"Close","Off target")))`, s: LABEL }
      r++
    }
  }
  const lastRatio = r - 1
  cells[`A${r + 1}`] = { v: 'Trend compares the last two years (► is within 1%); green is the way you want it to go. Status holds the last year against the benchmark:', s: NOTE }
  cells[`A${r + 2}`] = { v: 'on target, close (within a tenth of it) or off target. Balance-sheet figures are year-end ones, not averages; days use a 365-day year.', s: NOTE }
  years.forEach((_, i) => {
    const c = 'BCD'[i]
    const k = 'KLM'[i]
    cells[`${c}4`] = { f: `=${S}!${c}4`, s: { ...HEAD, ht: 3 } }
    cells[`${k}4`] = { f: `=${S}!${c}4`, s: { ...HEAD, ht: 3 } }
    cells[`${k}5`] = { f: `=IFERROR(${at(c, 14)}/${at(c, 5)},"")`, s: PCT1 }
    cells[`${k}6`] = { f: `=IFERROR(${at(c, 5)}/${at(c, 22)},"")`, s: TIMES }
    cells[`${k}7`] = { f: `=IFERROR(${at(c, 22)}/${at(c, 28)},"")`, s: TIMES }
    cells[`${k}8`] = { f: `=IF(OR(${k}5="",${k}6="",${k}7=""),"",${k}5*${k}6*${k}7)`, s: { ...RESULT, ...PCT1 } }
    cells[`${k}9`] = { f: `=IF(OR(${k}8="",${c}${returnOnEquity}=""),"",IF(ABS(${k}8-${c}${returnOnEquity})<0.0000001,"✓","Differs"))`, s: { ...NOTE, ht: 3 } }
  })
  const margins = sections.slice(0, 2).reduce((n, [, ratios]) => n + ratios.length + 1, 5) + 1
  return book('Financial Ratio Analysis', [
    sheet('statements', S, statements, { 0: 260, 1: 110, 2: 110, 3: 110, 4: 24 }, undefined, {
      formats: [formulaIs('B30:D30', '=LEFT(B30,3)="Out"', BAD)],
      // Rows that sit apart, read as one block: areas of one width are stacked (the first is two rows, so they are not joined side by side).
      drawings: [
        chart('statements', 'statements-profit', 'column', 'A4:D5', 'Revenue, operating profit and net income', { at: 'F4', width: 620, height: 288 },
          'Clustered column chart of revenue, operating profit and net income in each of the three years.', { orientation: 'rows', headers: true, categories: true, also: ['A11:D11', 'A14:D14'] }),
        chart('statements', 'statements-funding', 'column', 'A16:D16', 'How the assets are funded', { at: 'F17', width: 620, height: 336 },
          'Stacked column chart of payables, short-term debt, other current liabilities, long-term debt and equity at the end of each of the three years.', { subtype: 'stacked', orientation: 'rows', headers: true, categories: true, also: ['A24:D28'] }),
      ],
    }),
    sheet(R, 'Ratios', cells, { 0: 310, 1: 100, 2: 100, 3: 100, 4: 70, 5: 110, 6: 120, 7: 120, 8: 24, 9: 320, 10: 100, 11: 100, 12: 100 }, { rows: 4, columns: 0 }, {
      lists,
      formats: [
        textIs(`H6:H${lastRatio}`, 'On target', GOOD), textIs(`H6:H${lastRatio}`, 'Close', WARN), textIs(`H6:H${lastRatio}`, 'Off target', BAD),
        // An arrow is good news when it points the way "Better when" says.
        formulaIs(`E6:E${lastRatio}`, '=OR(AND($E6="▲",$G6="Higher"),AND($E6="▼",$G6="Lower"))', GAIN),
        formulaIs(`E6:E${lastRatio}`, '=OR(AND($E6="▲",$G6="Lower"),AND($E6="▼",$G6="Higher"))', LOSS),
        textIs('K9:M9', 'Differs', BAD),
      ],
      // The header row with the three margin rows, which sit further down: areas of one width are stacked.
      drawings: [chart(R, 'ratios-margins', 'column', 'A4:D4', 'Gross, operating and net margin by year', { at: 'J11', width: 620, height: 320 },
        'Clustered column chart of the gross margin, the operating margin and the net margin in each of the three years.',
        { orientation: 'rows', headers: true, categories: true, also: [`A${margins}:D${margins + 2}`] })],
    }),
  ])
}

// ---------------------------------------------------------------- Subscription business metrics

function subscriptionMetrics(): Partial<IWorkbookData> {
  const ID = 'saas'
  const FIRST = 11
  const MONTHS = 18
  const LAST = FIRST + MONTHS - 1
  const down = (c: string) => `${c}${FIRST}:${c}${LAST}`
  const X1: IStyleData = { n: { pattern: '0.0"x"' } }
  const cells: Record<string, Cell> = {
    A1: { v: 'Subscription Business Metrics', s: TITLE },
    A2: { v: 'Month by month: customers, recurring revenue, what a customer costs to win and is worth, and how long the cash lasts. Type the yellow columns.', s: SUB },
    // 2025-01-01
    A4: { v: 'First month', s: LABEL }, B4: { v: 45658, s: { ...INPUT, n: { pattern: MONTH } } },
    A5: { v: 'Gross margin', s: LABEL }, B5: { v: 0.8, s: pctIn() },
    A8: { v: 'The first row of the table takes the customers and the cash you start with.', s: NOTE },

    E4: { v: 'ARR now', s: KPI }, F4: { s: KPI }, G4: { s: KPI }, H4: { s: KPI }, I4: { f: `=G${LAST}*12`, s: { ...KPI, ...NUM } },
    E5: { v: 'MRR growth a year', s: LABEL }, I5: { f: `=IFERROR(CAGR(G${FIRST},G${LAST},(ROWS(${down('G')})-1)/12),"")`, s: PCT },
    E6: { v: 'Average monthly churn', s: LABEL }, I6: { f: `=IFERROR(AVERAGE(${down('N')}),"")`, s: PCT1 },
    // What a customer is worth at the average churn, over what one cost to win across the whole period.
    E7: { v: 'LTV to CAC, whole period', s: LABEL }, I7: { f: `=IFERROR(F${LAST}*B5/I6/(SUM(${down('L')})/SUM(${down('C')})),"")`, s: { ...LABEL, ...X1 } },
    K4: { v: 'Runway at the end (months)', s: KPI }, L4: { s: KPI }, M4: { s: KPI }, N4: { s: KPI }, O4: { f: `=U${LAST}`, s: { ...KPI, ...ONE } },
    K5: { v: 'Cash at the end', s: LABEL }, O5: { f: `=T${LAST}`, s: NUM },
    K6: { v: 'Customers at the end', s: LABEL }, O6: { f: `=E${LAST}`, s: NUM },
    K7: { v: `CAGR is a function ${APP_FUNCTIONS} it.`, s: NOTE },

    B9: { v: 'Customers', s: SECTION }, F9: { v: 'Monthly recurring revenue (MRR)', s: SECTION }, L9: { v: 'What a customer costs and is worth', s: SECTION }, R9: { v: 'Cash', s: SECTION },
  }
  for (const c of 'CDEGHIJKMNOPQSTU') cells[`${c}9`] = { s: SECTION }
  header(cells, FIRST - 1, ['Month', 'At start', 'New', 'Churned', 'At end', 'ARPA', 'MRR', 'New', 'Expansion', 'Churned', 'Net new', 'Sales spend', 'CAC', 'Churn rate', 'LTV', 'LTV : CAC', 'CAC payback', 'At start', 'Net burn', 'At end', 'Runway'])
  const next = random(7)
  let customers = 400
  let mrr = customers * 150
  for (let m = 0; m < MONTHS; m++) {
    const r = FIRST + m
    const p = r - 1
    const arpa = m < 6 ? 150 : m < 12 ? 156 : 162
    const won = Math.round(40 + 2.8 * m + (next() - 0.5) * 8)
    const lost = Math.round(customers * (0.026 + next() * 0.008))
    const expansion = round(mrr * (0.005 + next() * 0.005), 50)
    const spend = round(won * (1020 + next() * 180), 500)
    const burn = round(96000 - 3200 * m + (next() - 0.5) * 6000, 500)
    cells[`A${r}`] = { f: `=TEXT(EDATE($B$4,${m}),"${MONTH}")` }
    cells[`B${r}`] = m === 0 ? { v: customers, s: AMOUNT } : { f: `=E${p}`, s: NUM }
    cells[`C${r}`] = { v: won, s: AMOUNT }
    cells[`D${r}`] = { v: lost, s: AMOUNT }
    cells[`E${r}`] = { f: `=B${r}+C${r}-D${r}`, s: NUM }
    cells[`F${r}`] = { v: arpa, s: AMOUNT }
    // New and lost accounts at this month's average revenue per account; the first month starts from the opening customers.
    cells[`G${r}`] = { f: m === 0 ? `=B${r}*F${r}+K${r}` : `=G${p}+K${r}`, s: NUM }
    cells[`H${r}`] = { f: `=C${r}*F${r}`, s: NUM }
    cells[`I${r}`] = { v: expansion, s: AMOUNT }
    cells[`J${r}`] = { f: `=D${r}*F${r}`, s: NUM }
    cells[`K${r}`] = { f: `=H${r}+I${r}-J${r}`, s: NUM }
    cells[`L${r}`] = { v: spend, s: AMOUNT }
    cells[`M${r}`] = { f: `=IF(C${r}=0,"",L${r}/C${r})`, s: NUM }
    cells[`N${r}`] = { f: `=IF(B${r}=0,"",D${r}/B${r})`, s: PCT1 }
    cells[`O${r}`] = { f: `=IF(OR(N${r}="",N${r}=0),"",F${r}*$B$5/N${r})`, s: NUM }
    cells[`P${r}`] = { f: `=IF(OR(O${r}="",M${r}="",M${r}=0),"",O${r}/M${r})`, s: X1 }
    cells[`Q${r}`] = { f: `=IF(OR(M${r}="",F${r}*$B$5=0),"",M${r}/(F${r}*$B$5))`, s: ONE }
    cells[`R${r}`] = m === 0 ? { v: 2000000, s: AMOUNT } : { f: `=T${p}`, s: NUM }
    cells[`S${r}`] = { v: burn, s: AMOUNT }
    cells[`T${r}`] = { f: `=R${r}-S${r}`, s: NUM }
    cells[`U${r}`] = { f: `=IF(S${r}<=0,"No burn",T${r}/S${r})`, s: { ...ONE, ht: 3 } }
    mrr += won * arpa + expansion - lost * arpa
    customers += won - lost
  }
  cells[`A${LAST + 2}`] = { v: 'ARPA is the average revenue per account a month. CAC is the sales and marketing spend per new customer. LTV is ARPA × gross margin ÷ churn rate. CAC payback and runway are in months.', s: NOTE }
  const widths: Record<number, number> = { 0: 104, 1: 72, 5: 56, 6: 74, 7: 64, 8: 100, 9: 68, 10: 70, 11: 90, 12: 60, 13: 82, 14: 60, 15: 78, 16: 102, 17: 84, 18: 74, 19: 84, 20: 64, 21: 16 }
  for (let c = 2; c <= 4; c++) widths[c] = 64
  // Room for the charts beside the table.
  for (let c = 22; c <= 25; c++) widths[c] = 130
  return book('Subscription Business Metrics', [sheet(ID, 'Metrics', cells, widths, { rows: FIRST - 1, columns: 0 }, {
    formats: [
      // A customer should be worth at least three times what it cost to win.
      formulaIs(`P${FIRST}:P${LAST}`, `=AND(ISNUMBER(P${FIRST}),P${FIRST}>=3)`, GOOD), formulaIs(`P${FIRST}:P${LAST}`, `=AND(ISNUMBER(P${FIRST}),P${FIRST}<1)`, BAD), formulaIs(`P${FIRST}:P${LAST}`, `=AND(ISNUMBER(P${FIRST}),P${FIRST}<3)`, WARN),
      formulaIs('I7', '=AND(ISNUMBER($I$7),$I$7>=3)', GOOD), formulaIs('I7', '=AND(ISNUMBER($I$7),$I$7<1)', BAD), formulaIs('I7', '=AND(ISNUMBER($I$7),$I$7<3)', WARN),
      formulaIs(`U${FIRST}:U${LAST}`, `=AND(ISNUMBER(U${FIRST}),U${FIRST}<6)`, BAD), formulaIs(`U${FIRST}:U${LAST}`, `=AND(ISNUMBER(U${FIRST}),U${FIRST}<12)`, WARN),
      formulaIs('O4', '=AND(ISNUMBER($O$4),$O$4<6)', BAD), formulaIs('O4', '=AND(ISNUMBER($O$4),$O$4<12)', WARN),
    ],
    drawings: [
      chart(ID, 'saas-mrr', 'column', `A${FIRST - 1}:A${LAST}`, 'Monthly recurring revenue', { at: 'W3', width: 510, height: 300 },
        'Column chart of the monthly recurring revenue at the end of each of the eighteen months.', { headers: true, categories: true, also: [`G${FIRST - 1}:G${LAST}`] }),
      chart(ID, 'saas-customers', 'column', `A${FIRST - 1}:A${LAST}`, 'Customers won and lost each month', { at: 'W16', width: 510, height: 300 },
        'Clustered column chart of the new customers and the churned customers in each of the eighteen months.', { headers: true, categories: true, also: [`C${FIRST - 1}:D${LAST}`] }),
    ],
  })])
}

// ---------------------------------------------------------------- Cap table and funding rounds

function capTable(): Partial<IWorkbookData> {
  const ID = 'cap'
  const FIRST = 19
  const LAST = 28
  const TOTAL_ROW = LAST + 2
  const GROUPS = FIRST - 2
  const down = (c: string) => `${c}${FIRST}:${c}${LAST}`
  const types = `$B$${FIRST}:$B$${LAST}`
  const PRICE: IStyleData = { n: { pattern: '0.0000' } }
  const X1: IStyleData = { n: { pattern: '0.0"x"' } }
  /** Shares after a round: the holders who are neither the pool nor new make up what is left once the investors and the pool have their shares. */
  const sharesAfter = (round: string, before: string) =>
    `=IFERROR(ROUND(MAX((${before}${TOTAL_ROW}-SUMIFS(${down(before)},${types},"Option pool"))/(1-${round}9-${round}7),${before}${TOTAL_ROW}/(1-${round}9)),0),0)`
  const cells: Record<string, Cell> = {
    A1: { v: 'Cap Table and Funding Rounds', s: TITLE },
    A2: { v: 'Who owns what after each round. Type each round\'s valuation, its option pool and what each investor puts in; shares, prices and dilution follow.', s: SUB },
    A4: { v: 'Round', s: HEAD }, B4: { s: HEAD }, C4: { v: 'Seed', s: { ...HEAD, ht: 3 } }, D4: { v: 'Series A', s: { ...HEAD, ht: 3 } },
    A5: { v: 'Pre-money valuation', s: LABEL }, C5: { v: 4000000, s: AMOUNT }, D5: { v: 16000000, s: AMOUNT },
    A6: { v: 'Amount invested (from the table)', s: LABEL }, C6: { f: `=E${TOTAL_ROW}`, s: NUM }, D6: { f: `=J${TOTAL_ROW}`, s: NUM },
    A7: { v: 'Option pool after the round', s: LABEL }, C7: { v: 0.1, s: pctIn('0.0%') }, D7: { v: 0.12, s: pctIn('0.0%') },
    A8: { v: 'Post-money valuation', s: LABEL }, C8: { f: '=C5+C6', s: NUM }, D8: { f: '=D5+D6', s: NUM },
    A9: { v: 'Investors\' share of the company', s: LABEL }, C9: { f: '=IF(C8=0,0,C6/C8)', s: PCT1 }, D9: { f: '=IF(D8=0,0,D6/D8)', s: PCT1 },
    A10: { v: 'Shares after the round', s: LABEL }, C10: { f: sharesAfter('C', 'C'), s: NUM }, D10: { f: sharesAfter('D', 'G'), s: NUM },
    A11: { v: 'Price per share', s: LABEL }, C11: { f: '=IF(C10=0,"",C8/C10)', s: { ...LABEL, ...PRICE } }, D11: { f: '=IF(D10=0,"",D8/D10)', s: { ...LABEL, ...PRICE } },
    A12: { v: 'New shares issued', s: LABEL }, C12: { f: `=F${TOTAL_ROW}`, s: NUM }, D12: { f: `=K${TOTAL_ROW}`, s: NUM },

    F4: { v: 'If the company sells for', s: LABEL }, H4: { v: 60000000, s: AMOUNT },
    F5: { v: 'Founders would receive', s: KPI }, G5: { s: KPI }, H5: { f: `=SUMIFS(${down('P')},${types},"Founder")`, s: { ...KPI, ...NUM } },
    F6: { v: 'Founders own', s: LABEL }, H6: { f: `=SUMIFS(${down('M')},${types},"Founder")`, s: PCT1 },
    F7: { v: 'Investors own', s: LABEL }, H7: { f: `=SUMIFS(${down('M')},${types},"Investor")`, s: PCT1 },
    F8: { v: 'Option pool', s: LABEL }, H8: { f: `=SUMIFS(${down('M')},${types},"Option pool")`, s: PCT1 },
    F9: { v: 'Company value after series A', s: LABEL }, H9: { f: '=D8', s: NUM },
    F10: { v: 'Price per share went up', s: LABEL }, H10: { f: '=IF(OR(C11="",D11="",C11=0),"",D11/C11)', s: X1 },

    [`C${GROUPS}`]: { v: 'At founding', s: SECTION }, [`D${GROUPS}`]: { s: SECTION },
    [`E${GROUPS}`]: { v: 'Seed round', s: SECTION }, [`J${GROUPS}`]: { v: 'Series A round', s: SECTION },
    [`O${GROUPS}`]: { v: 'Now', s: SECTION }, [`P${GROUPS}`]: { v: 'At the exit', s: SECTION }, [`Q${GROUPS}`]: { s: SECTION },
    [`A${TOTAL_ROW}`]: { v: 'Total', s: TOTAL }, [`B${TOTAL_ROW}`]: { s: TOTAL },
    [`A${TOTAL_ROW + 1}`]: { v: 'Ownership adds up to 100%?', s: NOTE },
    A14: { v: 'Every share is a common share here: no liquidation preferences and no participation, and the option pool shares in an exit as if all of it were granted.', s: NOTE },
    A15: { v: 'A round\'s option pool is topped up before the new money comes in, so it dilutes the existing holders, not the new investors. Keep one "Option pool" row.', s: NOTE },
  }
  for (const c of 'FGHIKLMN') cells[`${c}${GROUPS}`] = { s: SECTION }
  header(cells, FIRST - 1, ['Holder', 'Type', 'Shares', 'Ownership', 'Invested', 'New shares', 'Shares after', 'Ownership', 'Dilution', 'Invested', 'New shares', 'Shares after', 'Ownership', 'Dilution', 'Value of stake', 'Proceeds', 'Money back'])
  // name, type, founding shares, invested at seed, invested at series A
  const holders: Array<[string, string, number, number, number]> = [
    ['Founder A', 'Founder', 4000000, 0, 0], ['Founder B', 'Founder', 3000000, 0, 0], ['Founder C', 'Founder', 2000000, 0, 0], ['Option pool', 'Option pool', 1000000, 0, 0],
    ['Seed fund', 'Investor', 0, 750000, 500000], ['Angel investors', 'Investor', 0, 250000, 0], ['Series A lead', 'Investor', 0, 0, 3000000], ['Co-investor', 'Investor', 0, 0, 500000],
  ]
  for (let i = 0; i <= LAST - FIRST; i++) {
    const r = FIRST + i
    const [name, type, shares, seed, seriesA] = holders[i] ?? ['', '', 0, 0, 0]
    const typed = (value: number | string): Cell => (value ? { v: value, s: typeof value === 'number' ? AMOUNT : INPUT } : { s: typeof value === 'number' ? AMOUNT : INPUT })
    const owns = (c: string) => `=IF($A${r}="","",IF(${c}$${TOTAL_ROW}=0,0,${c}${r}/${c}$${TOTAL_ROW}))`
    const newShares = (round: string, invested: string, held: string) => `=IF($B${r}="Option pool",MAX(0,ROUND($${round}$7*$${round}$10,0)-${held}${r}),IFERROR(ROUND(${invested}${r}/$${round}$11,0),0))`
    const dilution = (before: string, after: string) => `=IF(OR($B${r}="Option pool",${before}${r}="",${before}${r}=0,${after}${r}=""),"",1-${after}${r}/${before}${r})`
    cells[`A${r}`] = typed(name)
    cells[`B${r}`] = typed(type)
    cells[`C${r}`] = typed(shares)
    cells[`D${r}`] = { f: owns('C'), s: QUIET_PCT }
    cells[`E${r}`] = typed(seed)
    cells[`F${r}`] = { f: newShares('C', 'E', 'C'), s: QUIET }
    cells[`G${r}`] = { f: `=C${r}+F${r}`, s: QUIET }
    cells[`H${r}`] = { f: owns('G'), s: QUIET_PCT }
    cells[`I${r}`] = { f: dilution('D', 'H'), s: PCT1 }
    cells[`J${r}`] = typed(seriesA)
    cells[`K${r}`] = { f: newShares('D', 'J', 'G'), s: QUIET }
    cells[`L${r}`] = { f: `=G${r}+K${r}`, s: QUIET }
    cells[`M${r}`] = { f: owns('L'), s: QUIET_PCT }
    cells[`N${r}`] = { f: dilution('H', 'M'), s: PCT1 }
    cells[`O${r}`] = { f: `=IF($D$11="",0,L${r}*$D$11)`, s: QUIET }
    cells[`P${r}`] = { f: `=IF(M${r}="","",M${r}*$H$4)`, s: QUIET }
    cells[`Q${r}`] = { f: `=IF(OR(P${r}="",E${r}+J${r}=0),"",P${r}/(E${r}+J${r}))`, s: X1 }
  }
  // After a blank row: the round figures above read the same columns.
  for (const c of 'CEFGJKLOP') cells[`${c}${TOTAL_ROW}`] = { f: `=SUM(${down(c)})`, s: { ...TOTAL, ...NUM } }
  for (const c of 'DHM') {
    cells[`${c}${TOTAL_ROW}`] = { f: `=SUM(${down(c)})`, s: { ...TOTAL, ...PCT1 } }
    cells[`${c}${TOTAL_ROW + 1}`] = { f: `=IF(ROUND(${c}${TOTAL_ROW},6)=1,"✓","Not 100%")`, s: { ...NOTE, ht: 3 } }
  }
  for (const c of 'INQ') cells[`${c}${TOTAL_ROW}`] = { s: TOTAL }
  return book('Cap Table and Funding Rounds', [sheet(ID, 'Cap table', cells, { 0: 200, 1: 120, 2: 110, 3: 100, 4: 110, 5: 110, 6: 110, 7: 100, 8: 90, 9: 110, 10: 110, 11: 110, 12: 100, 13: 90, 14: 120, 15: 120, 16: 100 }, undefined, {
    lists: [[`B${FIRST}:B${LAST}`, ['Founder', 'Option pool', 'Investor']]],
    formats: [textIs(`D${TOTAL_ROW + 1}:M${TOTAL_ROW + 1}`, 'Not 100%', BAD)],
    drawings: [chart(ID, 'cap-ownership', 'pie', `A${FIRST - 1}:A${LAST}`, 'Ownership after the series A', { at: 'J3', width: 620, height: 326 },
      'Doughnut chart of each holder\'s share of the company after the series A round: the three founders, the option pool and the investors.',
      { subtype: 'doughnut', headers: true, categories: true, also: [`M${FIRST - 1}:M${LAST}`], legend: { show: true, position: 'right' } })],
  })])
}

// ---------------------------------------------------------------- Debt schedule and covenants

function debtSchedule(): Partial<IWorkbookData> {
  const ID = 'debt'
  const YEARS = 7
  const last = col(YEARS)
  const across = (r: number) => `B${r}:${last}${r}`
  // Each facility's block: a name row, then opening, repayment, closing, interest.
  const blocks = [37, 43, 49]
  const cells: Record<string, Cell> = {
    A1: { v: 'Debt Schedule and Covenants', s: TITLE },
    A2: { v: 'Three loans over seven years: what is owed, what it costs, and whether earnings keep the company inside its covenants.', s: SUB },
    A8: { v: 'Total', s: TOTAL }, B8: { f: '=SUM(B5:B7)', s: { ...TOTAL, ...NUM } }, C8: { s: TOTAL }, D8: { s: TOTAL }, E8: { s: TOTAL },
    F4: { v: 'Covenant', s: HEAD }, G4: { s: HEAD }, H4: { v: 'Limit', s: { ...HEAD, ht: 3 } },
    F5: { v: 'Leverage, at most', s: LABEL }, H5: { v: 2.5, s: { ...INPUT, ...TIMES } },
    F6: { v: 'Interest cover, at least', s: LABEL }, H6: { v: 4, s: { ...INPUT, ...TIMES } },
    F7: { v: 'DSCR, at least', s: LABEL }, H7: { v: 1.2, s: { ...INPUT, ...TIMES } },

    K4: { v: 'Peak debt', s: KPI }, L4: { s: KPI }, M4: { s: KPI }, N4: { f: `=MAX(B8,${across(14)})`, s: { ...KPI, ...NUM } },
    K5: { v: 'All of it is repaid in', s: LABEL }, N5: { f: `=IFERROR(INDEX(${across(10)},MATCH(0,${across(14)},0)),"Not in these years")`, s: { ...LABEL, ht: 3 } },
    K6: { v: 'Tightest covenant headroom', s: LABEL }, N6: { f: '=MIN(I33:I35)', s: { ...LABEL, ...PCT1 } },
    K7: { v: 'which is on', s: LABEL }, N7: { f: `=IFERROR(INDEX(A33:A35,MATCH(N6,I33:I35,0))&", "&INDEX(${across(10)},MATCH(N6,INDEX(B33:${last}35,MATCH(N6,I33:I35,0),0),0)),"")`, s: { ...LABEL, ht: 3 } },

    A10: { v: 'Debt at each year end', s: HEAD },
    A14: { v: 'Total debt', s: TOTAL },
    A16: { v: 'Repayments', s: LABEL }, A17: { v: 'Interest', s: LABEL }, A18: { v: 'Debt service', s: TOTAL },
    A20: { v: 'EBITDA', s: LABEL }, A21: { v: 'Tax paid', s: LABEL }, A22: { v: 'Capital expenditure', s: LABEL }, A23: { v: 'Cash available for debt service', s: TOTAL },
    A25: { v: 'Leverage (debt ÷ EBITDA)', s: LABEL }, A26: { f: '="    no more than "&TEXT($H$5,"0.00")&"x"', s: NOTE },
    A27: { v: 'Interest cover (EBITDA ÷ interest)', s: LABEL }, A28: { f: '="    at least "&TEXT($H$6,"0.00")&"x"', s: NOTE },
    A29: { v: 'DSCR (cash available ÷ debt service)', s: LABEL }, A30: { f: '="    at least "&TEXT($H$7,"0.00")&"x"', s: NOTE },
    A32: { v: 'Headroom before a breach', s: SECTION }, I32: { v: 'Lowest', s: { ...LABEL, ht: 3 } },
    A33: { v: 'Leverage', s: LABEL }, A34: { v: 'Interest cover', s: LABEL }, A35: { v: 'DSCR', s: LABEL },
    A55: { v: 'Amortising: equal repayments every year of the term. Bullet: all of it at the end of the term. Interest only: nothing repaid in these years.', s: NOTE },
    A56: { v: 'Interest is charged on the balance at the start of each year. A covenant with nothing to test (no debt, no interest) is left blank.', s: NOTE },
  }
  header(cells, 4, ['Facility', 'Amount', 'Interest rate', 'Term (years)', 'Repayment'])
  const facilities: Array<[string, number, number, number, string]> = [['Term loan A', 600000, 0.055, 5, 'Amortising'], ['Term loan B', 400000, 0.07, 7, 'Bullet'], ['Revolver', 150000, 0.06, 3, 'Bullet']]
  facilities.forEach(([name, amount, rate, term, type], i) => {
    const r = 5 + i
    cells[`A${r}`] = { v: name, s: INPUT }
    cells[`B${r}`] = { v: amount, s: AMOUNT }
    cells[`C${r}`] = { v: rate, s: pctIn('0.00%') }
    cells[`D${r}`] = { v: term, s: INPUT }
    cells[`E${r}`] = { v: type, s: INPUT }
    const base = blocks[i]
    cells[`A${11 + i}`] = { f: `=A${r}` }
    cells[`A${base}`] = { f: `=A${r}`, s: SECTION }
    cells[`A${base + 1}`] = 'Opening balance'
    cells[`A${base + 2}`] = 'Repayment'
    cells[`A${base + 3}`] = { v: 'Closing balance', s: LABEL }
    cells[`A${base + 4}`] = 'Interest'
  })
  // In thousands: earnings that grow, with the tax and investment they must also cover.
  const earnings = [620, 660, 700, 750, 800, 850, 900]
  const tax = [105, 115, 126, 138, 150, 162, 175]
  const capex = [120, 120, 125, 130, 130, 135, 140]
  for (let y = 0; y < YEARS; y++) {
    const c = col(1 + y)
    const p = col(y)
    // Text, so the rows of figures under it have no number above them.
    cells[`${c}10`] = { v: `Year ${y + 1}`, s: { ...HEAD, ht: 3 } }
    blocks.forEach((base, i) => {
      const f = 5 + i
      const [open, repay, close, interest] = [base + 1, base + 2, base + 3, base + 4]
      cells[`${c}${open}`] = { f: y === 0 ? `=$B$${f}` : `=${p}${close}`, s: NUM }
      // The year's number is the column's place in the table.
      cells[`${c}${repay}`] = { f: `=IFERROR(IF($E$${f}="Amortising",MIN(${c}${open},$B$${f}/$D$${f}),IF(AND($E$${f}="Bullet",COLUMN()-1=$D$${f}),${c}${open},0)),0)`, s: NUM }
      cells[`${c}${close}`] = { f: `=MAX(0,ROUND(${c}${open}-${c}${repay},2))`, s: { ...LABEL, ...NUM } }
      cells[`${c}${interest}`] = { f: `=${c}${open}*$C$${f}`, s: NUM }
      cells[`${c}${11 + i}`] = { f: `=${c}${close}`, s: NUM }
    })
    cells[`${c}14`] = { f: `=SUM(${c}11:${c}13)`, s: { ...TOTAL, ...NUM } }
    cells[`${c}16`] = { f: `=${blocks.map((base) => `${c}${base + 2}`).join('+')}`, s: NUM }
    cells[`${c}17`] = { f: `=${blocks.map((base) => `${c}${base + 4}`).join('+')}`, s: NUM }
    cells[`${c}18`] = { f: `=${c}16+${c}17`, s: { ...TOTAL, ...NUM } }
    cells[`${c}20`] = { v: earnings[y] * 1000, s: AMOUNT }
    cells[`${c}21`] = { v: tax[y] * 1000, s: AMOUNT }
    cells[`${c}22`] = { v: capex[y] * 1000, s: AMOUNT }
    cells[`${c}23`] = { f: `=${c}20-${c}21-${c}22`, s: { ...TOTAL, ...NUM } }
    cells[`${c}25`] = { f: `=IF(${c}20<=0,"",${c}14/${c}20)`, s: TIMES }
    cells[`${c}26`] = { f: `=IF(${c}25="","",IF(${c}25<=$H$5,"Pass","Breach"))`, s: { ht: 3 } }
    cells[`${c}27`] = { f: `=IF(${c}17=0,"",${c}20/${c}17)`, s: TIMES }
    cells[`${c}28`] = { f: `=IF(${c}27="","",IF(${c}27>=$H$6,"Pass","Breach"))`, s: { ht: 3 } }
    cells[`${c}29`] = { f: `=IF(${c}18=0,"",${c}23/${c}18)`, s: TIMES }
    cells[`${c}30`] = { f: `=IF(${c}29="","",IF(${c}29>=$H$7,"Pass","Breach"))`, s: { ht: 3 } }
    cells[`${c}33`] = { f: `=IF(${c}25="","",($H$5-${c}25)/$H$5)`, s: PCT }
    cells[`${c}34`] = { f: `=IF(${c}27="","",(${c}27-$H$6)/$H$6)`, s: PCT }
    cells[`${c}35`] = { f: `=IF(${c}29="","",(${c}29-$H$7)/$H$7)`, s: PCT }
  }
  for (const r of [33, 34, 35]) cells[`I${r}`] = { f: `=MIN(${across(r)})`, s: { ...LABEL, ...PCT } }
  const widths: Record<number, number> = { 0: 270, 8: 90, 9: 24, 10: 100, 11: 100, 12: 100, 13: 150 }
  for (let y = 1; y <= YEARS; y++) widths[y] = 116
  return book('Debt Schedule and Covenants', [sheet(ID, 'Debt', cells, widths, undefined, {
    lists: [['E5:E7', ['Amortising', 'Bullet', 'Interest only']]],
    formats: [
      ...[26, 28, 30].flatMap((r) => [textIs(across(r), 'Pass', GOOD), textIs(across(r), 'Breach', BAD)]),
      numberIs(`B33:I35`, 'lessThan', 0, BAD), numberIs('N6', 'lessThan', 0, BAD),
    ],
    drawings: [chart(ID, 'debt-by-facility', 'column', `A10:${last}13`, 'Debt at each year end, by facility', { at: 'K9', width: 640, height: 360 },
      'Stacked column chart of the debt outstanding at the end of each of the seven years, split into term loan A, term loan B and the revolver.',
      { subtype: 'stacked', orientation: 'rows', headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- Merger model

function mergerModel(): Partial<IWorkbookData> {
  const ID = 'merger'
  const M: IStyleData = { n: { pattern: '#,##0.0' } }
  const PER_SHARE: IStyleData = { n: { pattern: '0.00' } }
  const cells: Record<string, Cell> = {
    A1: { v: 'Merger Model (Accretion and Dilution)', s: TITLE },
    A2: { v: 'Does buying the target lift the buyer\'s earnings per share? Type both companies and the terms of the deal. Amounts are in millions.', s: SUB },
    A4: { v: 'The two companies', s: HEAD }, B4: { v: 'Acquirer', s: { ...HEAD, ht: 3 } }, C4: { v: 'Target', s: { ...HEAD, ht: 3 } },
    A5: { v: 'Share price', s: LABEL }, B5: { v: 50, s: { ...INPUT, ...PER_SHARE } }, C5: { v: 20, s: { ...INPUT, ...PER_SHARE } },
    A6: { v: 'Shares outstanding (millions)', s: LABEL }, B6: { v: 200, s: { ...INPUT, ...M } }, C6: { v: 80, s: { ...INPUT, ...M } },
    A7: { v: 'Net income (millions)', s: LABEL }, B7: { v: 600, s: { ...INPUT, ...M } }, C7: { v: 96, s: { ...INPUT, ...M } },
    A8: { v: 'Earnings per share', s: LABEL }, B8: { f: '=IF(B6=0,"",B7/B6)', s: PER_SHARE }, C8: { f: '=IF(C6=0,"",C7/C6)', s: PER_SHARE },
    A9: { v: 'Market value (millions)', s: LABEL }, B9: { f: '=B5*B6', s: M }, C9: { f: '=C5*C6', s: M },
    A10: { v: 'Price to earnings', s: LABEL }, B10: { f: '=IFERROR(B5/B8,"")', s: TIMES }, C10: { f: '=IFERROR(C5/C8,"")', s: TIMES },

    A12: { v: 'The deal', s: HEAD }, B12: { s: HEAD },
    A13: { v: 'Offer premium over the target\'s price', s: LABEL }, B13: { v: 0.3, s: pctIn() },
    A14: { v: 'Share of the price paid in stock', s: LABEL }, B14: { v: 0.5, s: pctIn() },
    A15: { v: 'Interest rate on the new debt', s: LABEL }, B15: { v: 0.06, s: pctIn('0.0%') },
    A16: { v: 'Tax rate', s: LABEL }, B16: { v: 0.25, s: pctIn('0.0%') },
    A17: { v: 'Synergies a year, before tax (millions)', s: LABEL }, B17: { v: 80, s: { ...INPUT, ...M } },
    A18: { v: 'One-off fees (millions)', s: LABEL }, B18: { v: 35, s: { ...INPUT, ...M } },
    A20: { v: 'The rest of the price is cash, borrowed. Fees are borrowed too but left out of earnings: they do not recur.', s: NOTE },

    E4: { v: 'Earnings per share after the deal', s: KPI }, F4: { f: '=IF(F16=0,"",F15/F16)', s: { ...KPI, ...PER_SHARE } },
    E5: { v: 'Accretion (+) or dilution (−)', s: KPI }, F5: { f: '=IF(OR(F4="",B8="",B8=0),"",F4/B8-1)', s: { ...KPI, ...SIGNED_PCT } },
    E6: { v: 'which is, per share', s: LABEL }, F6: { f: '=IF(OR(F4="",B8=""),"",F4-B8)', s: { n: { pattern: '+0.00;-0.00;0.00' } } },
    E7: { f: '=IF(F5="","",IF(F5>0,"Accretive: the buyer\'s earnings per share go up",IF(F5<0,"Dilutive: the buyer\'s earnings per share go down","Neutral: earnings per share do not change")))', s: LABEL }, F7: {},
    E9: { v: 'Offer price per share', s: LABEL }, F9: { f: '=C5*(1+B13)', s: PER_SHARE },
    E10: { v: 'Price paid for the target', s: LABEL }, F10: { f: '=F9*C6', s: M },
    E11: { v: 'New shares issued (millions)', s: LABEL }, F11: { f: '=IF(B5=0,0,F10*B14/B5)', s: M },
    E12: { v: 'New debt: the cash paid, plus fees', s: LABEL }, F12: { f: '=F10*(1-B14)+B18', s: M },
    E13: { v: 'Cost of that debt a year, after tax', s: LABEL }, F13: { f: '=F12*B15*(1-B16)', s: M },
    E14: { v: 'Synergies a year, after tax', s: LABEL }, F14: { f: '=B17*(1-B16)', s: M },
    E15: { v: 'Net income after the deal', s: LABEL }, F15: { f: '=B7+C7+F14-F13', s: M },
    E16: { v: 'Shares after the deal (millions)', s: LABEL }, F16: { f: '=B6+F11', s: M },
    E17: { v: 'Synergies needed to break even, before tax', s: LABEL }, F17: { f: '=IF(OR(B8="",B16=1),"",MAX(0,(B8*F16-B7-C7+F13)/(1-B16)))', s: M },
    E18: { v: 'Target\'s price to earnings at the offer', s: LABEL }, F18: { f: '=IFERROR(F9/C8,"")', s: TIMES },

    H4: { v: 'Accretion or dilution by premium (down) and share paid in stock (across)', s: SECTION },
    H5: { v: 'Premium ↓   In stock →', s: HEAD },
    H12: { v: 'Each cell works the whole deal out again with that premium and that share of stock.', s: NOTE },
  }
  const stock = [0, 0.25, 0.5, 0.75, 1]
  const premiums = [0.1, 0.2, 0.3, 0.4, 0.5]
  stock.forEach((share, j) => {
    const c = col(8 + j)
    cells[`${c}5`] = { v: share, s: { ...HEAD, ...PCT } }
    // One formula for the whole grid: the premium from column H, the share of stock from row 5.
    premiums.forEach((_, i) => {
      const r = 6 + i
      cells[`${c}${r}`] = { f: `=IFERROR(LET(price,$C$5*(1+$H${r})*$C$6,shares,$B$6+price*${c}$5/$B$5,income,$B$7+$C$7+$B$17*(1-$B$16)-(price*(1-${c}$5)+$B$18)*$B$15*(1-$B$16),income/shares/$B$8-1),"")`, s: SIGNED_PCT }
    })
  })
  premiums.forEach((premium, i) => (cells[`H${6 + i}`] = { v: premium, s: { ...LABEL, ...PCT } }))
  const widths: Record<number, number> = { 0: 300, 1: 120, 2: 120, 3: 24, 4: 330, 5: 120, 6: 24, 7: 180 }
  for (let c = 8; c <= 12; c++) widths[c] = 90
  return book('Merger Model', [sheet(ID, 'Merger', cells, widths, undefined, {
    formats: [
      formulaIs('F5', '=AND(ISNUMBER($F$5),$F$5>0)', GOOD), formulaIs('F5', '=AND(ISNUMBER($F$5),$F$5<0)', BAD),
      formulaIs('E7:F7', '=LEFT($E$7,3)="Acc"', GOOD), formulaIs('E7:F7', '=LEFT($E$7,3)="Dil"', BAD),
      formulaIs('I6:M10', '=AND(ISNUMBER(I6),I6>0)', GOOD), formulaIs('I6:M10', '=AND(ISNUMBER(I6),I6<0)', BAD),
    ],
  })])
}

// ---------------------------------------------------------------- Lease or buy

function leaseOrBuy(): Partial<IWorkbookData> {
  const ID = 'lease'
  const FIRST = 17
  const LAST = 26
  const cells: Record<string, Cell> = {
    A1: { v: 'Lease or Buy', s: TITLE },
    A2: { v: 'The same asset bought with a loan or leased: what each costs after tax, year by year and in today\'s money.', s: SUB },
    A4: { v: 'Asset price', s: LABEL }, B4: { v: 120000, s: AMOUNT },
    A5: { v: 'Useful life (years, up to 10)', s: LABEL }, B5: { v: 8, s: INPUT },
    A6: { v: 'Residual value at the end', s: LABEL }, B6: { v: 15000, s: AMOUNT },
    A7: { v: 'Loan rate', s: LABEL }, B7: { v: 0.065, s: pctIn('0.0%') },
    A8: { v: 'Loan term (years)', s: LABEL }, B8: { v: 5, s: INPUT },
    A9: { v: 'Maintenance a year if you own it', s: LABEL }, B9: { v: 2500, s: AMOUNT },
    A10: { v: 'Lease payment a year', s: LABEL }, B10: { v: 23000, s: AMOUNT },
    A11: { v: 'Lease term (years)', s: LABEL }, B11: { v: 8, s: INPUT },
    A12: { v: 'Tax rate', s: LABEL }, B12: { v: 0.25, s: pctIn('0.0%') },
    A13: { v: 'Discount rate', s: LABEL }, B13: { v: 0.07, s: pctIn('0.0%') },

    D4: { v: 'Cost of buying, in today\'s money', s: KPI }, E4: { s: KPI }, F4: { s: KPI }, G4: { f: `=SUM(I${FIRST}:I${LAST})`, s: { ...KPI, ...NUM } },
    D5: { v: 'Cost of leasing, in today\'s money', s: KPI }, E5: { s: KPI }, F5: { s: KPI }, G5: { f: `=SUM(N${FIRST}:N${LAST})`, s: { ...KPI, ...NUM } },
    D7: { f: '=IF(G4=G5,"Buying and leasing cost the same",IF(G4<G5,"Buying is cheaper than leasing by ","Leasing is cheaper than buying by ")&TEXT(ABS(G4-G5),"#,##0")&" in today\'s money")', s: LABEL },
    D9: { v: 'Depreciation is not cash: it only cuts the tax bill.', s: NOTE },
    D10: { v: 'Interest, maintenance, depreciation and lease', s: NOTE },
    D11: { v: 'payments all count against tax here.', s: NOTE },
    D12: { v: 'Payments fall at the end of each year.', s: NOTE },

    B15: { v: 'Buying with a loan', s: SECTION }, K15: { v: 'Leasing', s: SECTION },
  }
  for (const c of 'CDEFGHIJLMNO') cells[`${c}15`] = { s: SECTION }
  header(cells, FIRST - 1, ['Year', 'Loan interest', 'Loan principal', 'Maintenance', 'Depreciation', 'Tax saved', 'Residual value', 'After-tax cost', 'Present value', 'Buying to date', 'Lease payment', 'Tax saved', 'After-tax cost', 'Present value', 'Leasing to date'])
  for (let r = FIRST; r <= LAST; r++) {
    const first = r === FIRST
    const live = (body: string) => `=IF($A${r}="","",${body})`
    cells[`A${r}`] = { f: first ? '=IF($B$5>=1,1,"")' : `=IF(OR(A${r - 1}="",A${r - 1}>=$B$5),"",A${r - 1}+1)` }
    cells[`B${r}`] = { f: live(`IF($A${r}>$B$8,0,IFERROR(-IPMT($B$7,$A${r},$B$8,$B$4),0))`), s: NUM }
    cells[`C${r}`] = { f: live(`IF($A${r}>$B$8,0,IFERROR(-PPMT($B$7,$A${r},$B$8,$B$4),0))`), s: NUM }
    cells[`D${r}`] = { f: live('$B$9'), s: NUM }
    cells[`E${r}`] = { f: live('IFERROR(SLN($B$4,$B$6,$B$5),0)'), s: NUM }
    cells[`F${r}`] = { f: live(`(B${r}+D${r}+E${r})*$B$12`), s: NUM }
    cells[`G${r}`] = { f: live(`IF($A${r}=$B$5,$B$6,0)`), s: NUM }
    cells[`H${r}`] = { f: live(`B${r}+C${r}+D${r}-F${r}-G${r}`), s: { ...LABEL, ...NUM } }
    cells[`I${r}`] = { f: live(`H${r}/(1+$B$13)^$A${r}`), s: NUM }
    cells[`J${r}`] = { f: live(first ? `H${r}` : `J${r - 1}+H${r}`), s: NUM }
    cells[`K${r}`] = { f: live(`IF($A${r}>$B$11,0,$B$10)`), s: NUM }
    cells[`L${r}`] = { f: live(`K${r}*$B$12`), s: NUM }
    cells[`M${r}`] = { f: live(`K${r}-L${r}`), s: { ...LABEL, ...NUM } }
    cells[`N${r}`] = { f: live(`M${r}/(1+$B$13)^$A${r}`), s: NUM }
    cells[`O${r}`] = { f: live(first ? `M${r}` : `O${r - 1}+M${r}`), s: NUM }
  }
  return book('Lease or Buy', [sheet(ID, 'Lease or buy', cells, { 0: 270, 1: 115, 2: 120, 3: 115, 4: 115, 5: 105, 6: 120, 7: 120, 8: 115, 9: 120, 10: 120, 11: 105, 12: 120, 13: 115, 14: 125 }, undefined, {
    numbers: [['B5', 1, 10]],
    formats: [
      formulaIs('D7:H7', '=$G$4<>$G$5', GOOD),
      // The cheaper of the two.
      formulaIs('G4', '=$G$4<$G$5', GOOD), formulaIs('G5', '=$G$5<$G$4', GOOD),
    ],
    drawings: [chart(ID, 'lease-cumulative', 'line', `A${FIRST - 1}:A${LAST}`, 'What each has cost so far, after tax', { at: 'J3', width: 660, height: 280 },
      'Line chart of the cumulative after-tax cost of buying the asset with a loan and of leasing it, year by year over its useful life.',
      { headers: true, categories: true, also: [`J${FIRST - 1}:J${LAST}`, `O${FIRST - 1}:O${LAST}`] })],
  })])
}

// ---------------------------------------------------------------- Working capital

function workingCapital(): Partial<IWorkbookData> {
  const ID = 'wc'
  const FIRST = 22
  const LAST = 33
  const DAY: IStyleData = { n: { pattern: '0.0' } }
  const DAY_CHANGE: IStyleData = { n: { pattern: '+0.0;-0.0;0.0' } }
  // Twelve months, made up: sales with a season, customers paying a little faster and stock turning a little quicker as the year goes on.
  const next = random(5)
  const months = Array.from({ length: 12 }, (_, m) => {
    const sales = round(450000 * (1 + 0.08 * Math.sin((m + 1) * Math.PI / 6)) * (0.98 + 0.04 * next()), 1000)
    const cost = round(sales * (0.575 + 0.01 * next()), 1000)
    const monthDays = 365 / 12
    return {
      sales, cost,
      receivables: round(sales * (53.5 - 0.3 * m + 2 * (next() - 0.5)) / monthDays, 1000),
      inventory: round(cost * (76 - 0.45 * m + 3 * (next() - 0.5)) / monthDays, 1000),
      payables: round(cost * (61 + 2 * (next() - 0.5)) / monthDays, 1000),
    }
  })
  const year = months[11]
  const sum = (key: 'sales' | 'cost') => months.reduce((total, month) => total + month[key], 0)
  const cells: Record<string, Cell> = {
    A1: { v: 'Working Capital and Cash Cycle', s: TITLE },
    A2: { v: 'How long cash is tied up between paying suppliers and being paid by customers, and what a few days faster would release.', s: SUB },
    A4: { v: 'From the accounts', s: HEAD }, B4: { v: 'This year', s: { ...HEAD, ht: 3 } }, C4: { v: 'Last year', s: { ...HEAD, ht: 3 } },
    A5: { v: 'Revenue', s: LABEL }, B5: { v: sum('sales'), s: AMOUNT }, C5: { v: 4750000, s: AMOUNT },
    A6: { v: 'Cost of sales', s: LABEL }, B6: { v: sum('cost'), s: AMOUNT }, C6: { v: 2800000, s: AMOUNT },
    A7: { v: 'Receivables', s: LABEL }, B7: { v: year.receivables, s: AMOUNT }, C7: { v: 680000, s: AMOUNT },
    A8: { v: 'Inventory', s: LABEL }, B8: { v: year.inventory, s: AMOUNT }, C8: { v: 580000, s: AMOUNT },
    A9: { v: 'Payables', s: LABEL }, B9: { v: year.payables, s: AMOUNT }, C9: { v: 470000, s: AMOUNT },

    A11: { v: 'The cash cycle', s: HEAD }, B11: { v: 'This year', s: { ...HEAD, ht: 3 } }, C11: { v: 'Last year', s: { ...HEAD, ht: 3 } }, D11: { v: 'Change', s: { ...HEAD, ht: 3 } },
    A12: { v: 'Receivable days', s: LABEL }, A13: { v: 'Inventory days', s: LABEL }, A14: { v: 'Payable days', s: LABEL },
    A15: { v: 'Cash conversion cycle (days)', s: RESULT },
    A16: { v: 'Working capital', s: LABEL }, A17: { v: 'Working capital as a share of revenue', s: LABEL },
    A19: { v: 'First month of the table', s: LABEL }, B19: { v: JAN1, s: { ...INPUT, n: { pattern: MONTH } } },

    F4: { v: 'What if', s: HEAD }, G4: { v: 'Days now', s: { ...HEAD, ht: 3 } }, H4: { v: 'Target days', s: { ...HEAD, ht: 3 } }, I4: { v: 'Cash released', s: { ...HEAD, ht: 3 } },
    F5: { v: 'Receivable days', s: LABEL }, G5: { f: '=B12', s: DAY }, H5: { v: 45, s: INPUT }, I5: { f: '=IF(G5="","",(G5-H5)*$B$5/365)', s: NUM },
    F6: { v: 'Inventory days', s: LABEL }, G6: { f: '=B13', s: DAY }, H6: { v: 65, s: INPUT }, I6: { f: '=IF(G6="","",(G6-H6)*$B$6/365)', s: NUM },
    F7: { v: 'Payable days', s: LABEL }, G7: { f: '=B14', s: DAY }, H7: { v: 65, s: INPUT }, I7: { f: '=IF(G7="","",(H7-G7)*$B$6/365)', s: NUM },
    F8: { v: 'Cash released in all', s: KPI }, G8: { s: KPI }, H8: { s: KPI }, I8: { f: '=SUM(I5:I7)', s: { ...KPI, ...NUM } },
    F9: { v: 'A minus is cash absorbed: the target ties up more than now.', s: NOTE },
  }
  for (const c of 'BC') {
    cells[`${c}12`] = { f: `=IF(${c}5=0,"",${c}7/${c}5*365)`, s: DAY }
    cells[`${c}13`] = { f: `=IF(${c}6=0,"",${c}8/${c}6*365)`, s: DAY }
    cells[`${c}14`] = { f: `=IF(${c}6=0,"",${c}9/${c}6*365)`, s: DAY }
    cells[`${c}15`] = { f: `=IF(OR(${c}12="",${c}13=""),"",${c}12+${c}13-${c}14)`, s: { ...RESULT, ...DAY } }
    cells[`${c}16`] = { f: `=${c}7+${c}8-${c}9`, s: NUM }
    cells[`${c}17`] = { f: `=IF(${c}5=0,"",${c}16/${c}5)`, s: PCT1 }
  }
  for (let r = 12; r <= 17; r++) cells[`D${r}`] = { f: `=IF(OR(B${r}="",C${r}=""),"",B${r}-C${r})`, s: r === 15 ? { ...RESULT, ...DAY_CHANGE } : r === 16 ? SIGNED : r === 17 ? { n: { pattern: '+0.0%;-0.0%;0.0%' } } : DAY_CHANGE }
  header(cells, FIRST - 1, ['Month', 'Sales', 'Cost of sales', 'Receivables', 'Inventory', 'Payables', 'Receivable days', 'Inventory days', 'Payable days', 'Cash cycle'])
  months.forEach((month, m) => {
    const r = FIRST + m
    cells[`A${r}`] = { f: `=TEXT(EDATE($B$19,${m}),"${MONTH}")` }
    cells[`B${r}`] = { v: month.sales, s: AMOUNT }
    cells[`C${r}`] = { v: month.cost, s: AMOUNT }
    cells[`D${r}`] = { v: month.receivables, s: AMOUNT }
    cells[`E${r}`] = { v: month.inventory, s: AMOUNT }
    cells[`F${r}`] = { v: month.payables, s: AMOUNT }
    // A month's sales stand for a twelfth of a year.
    cells[`G${r}`] = { f: `=IF(OR(B${r}="",B${r}=0),"",D${r}/B${r}*365/12)`, s: DAY }
    cells[`H${r}`] = { f: `=IF(OR(C${r}="",C${r}=0),"",E${r}/C${r}*365/12)`, s: DAY }
    cells[`I${r}`] = { f: `=IF(OR(C${r}="",C${r}=0),"",F${r}/C${r}*365/12)`, s: DAY }
    cells[`J${r}`] = { f: `=IF(OR(G${r}="",H${r}=""),"",G${r}+H${r}-I${r})`, s: { ...LABEL, ...DAY } }
  })
  return book('Working Capital and Cash Cycle', [sheet(ID, 'Working capital', cells, { 0: 280, 1: 115, 2: 115, 3: 115, 4: 115, 5: 140, 6: 125, 7: 120, 8: 125, 9: 110, 10: 24 }, undefined, {
    formats: [
      // Fewer days to collect and in stock, and a shorter cycle, are good news; so are more days to pay.
      numberIs('D12:D13', 'lessThan', 0, GAIN), numberIs('D12:D13', 'greaterThan', 0, LOSS),
      numberIs('D14', 'greaterThan', 0, GAIN), numberIs('D14', 'lessThan', 0, LOSS),
      numberIs('D15', 'lessThan', 0, GAIN), numberIs('D15', 'greaterThan', 0, LOSS),
      formulaIs('I5:I8', '=AND(ISNUMBER(I5),I5>0)', GAIN), numberIs('I5:I8', 'lessThan', 0, LOSS),
    ],
    drawings: [chart(ID, 'wc-cycle', 'line', `A${FIRST - 1}:A${LAST}`, 'The cash cycle and its parts, month by month (days)', { at: 'L3', width: 700, height: 400 },
      'Line chart of receivable days, inventory days, payable days and the cash conversion cycle in each of the twelve months.',
      { headers: true, categories: true, also: [`G${FIRST - 1}:J${LAST}`] })],
  })])
}

// ---------------------------------------------------------------- Revenue forecast

function revenueForecast(): Partial<IWorkbookData> {
  const ID = 'forecast'
  const FIRST = 11
  const HISTORY = 24
  const END = FIRST + HISTORY - 1
  const AHEAD = END + 2
  const LAST = AHEAD + 11
  const past = (c: string) => `$${c}$${FIRST}:$${c}$${END}`
  const lastTwelve = `SUMIFS(${past('B')},${past('E')},">"&(COUNT(${past('B')})-12))`
  const index = `$N$${FIRST}:$N$${FIRST + 11}`
  const cells: Record<string, Cell> = {
    A1: { v: 'Revenue Forecast', s: TITLE },
    A2: { v: 'Two years of monthly revenue in, the next twelve months out: the trend of the history, shaped by its seasons.', s: SUB },
    // 2024-01-01
    A4: { v: 'First month of the history', s: LABEL }, C4: { v: 45292, s: { ...INPUT, n: { pattern: MONTH } } },
    A5: { v: 'Extra growth on the trend', s: LABEL }, C5: { v: 0.02, s: pctIn('0.0%') },
    A7: { v: `CAGR is a function ${APP_FUNCTIONS} it.`, s: NOTE },

    E4: { v: 'The next twelve months', s: KPI }, F4: { s: KPI }, G4: { s: KPI }, H4: { f: `=SUM(C${AHEAD}:C${LAST})`, s: { ...KPI, ...NUM } },
    E5: { v: 'Growth against the last twelve', s: LABEL }, H5: { f: `=IFERROR(H4/${lastTwelve}-1,"")`, s: { ...LABEL, ...SIGNED_PCT } },
    E6: { v: 'Growth a year over the history', s: LABEL }, H6: { f: `=IFERROR(CAGR(SUMIFS(${past('B')},${past('E')},"<=12"),${lastTwelve},(COUNT(${past('B')})-12)/12),"")`, s: PCT1 },
    E7: { v: 'How well the trend fits (R²)', s: LABEL }, H7: { f: `=IFERROR(RSQ(${past('H')},${past('E')}),"")`, s: DEC },
    E8: { v: 'Trend: level before the first month', s: LABEL }, H8: { f: `=IFERROR(INTERCEPT(${past('H')},${past('E')}),0)`, s: NUM },
    E9: { v: 'Trend: growth a month', s: LABEL }, H9: { f: `=IFERROR(SLOPE(${past('H')},${past('E')}),0)`, s: NUM },

    K9: { v: 'The seasons', s: SECTION }, L9: { s: SECTION }, M9: { s: SECTION }, N9: { s: SECTION },
    [`A${END + 1}`]: { v: 'Forecast', s: SECTION },
    [`K${FIRST + 13}`]: { v: 'An index of 1.10 is a month that usually', s: NOTE },
    [`K${FIRST + 14}`]: { v: 'runs 10% above a straight line through the history.', s: NOTE },
  }
  header(cells, FIRST - 1, ['Month', 'Revenue', 'Forecast', 'Month no.', 'Period', 'Ratio to a line', 'Seasonal index', 'Without season', 'Trend'])
  header(cells, FIRST - 1, ['No.', 'Month', 'Average ratio', 'Seasonal index'], 10)
  const seasons = [0.84, 0.87, 0.95, 0.98, 1.02, 1.05, 0.97, 0.92, 1.03, 1.08, 1.17, 1.3]
  const next = random(29)
  for (let i = 0; i < HISTORY + 12; i++) {
    const ahead = i >= HISTORY
    const r = ahead ? AHEAD + i - HISTORY : FIRST + i
    cells[`A${r}`] = { f: i === 0 ? '=C4' : `=EDATE(A${ahead && i === HISTORY ? END : r - 1},1)`, s: { n: { pattern: MONTH }, ht: 1 } }
    if (!ahead) {
      cells[`B${r}`] = { v: round(400000 * 1.012 ** i * seasons[i % 12] * (0.975 + 0.05 * next()), 100), s: AMOUNT }
      // Against a straight line through the raw history, so growth within the year is not mistaken for a season.
      cells[`F${r}`] = { f: `=IFERROR(B${r}/(INTERCEPT(${past('B')},${past('E')})+SLOPE(${past('B')},${past('E')})*E${r}),"")`, s: DEC }
      cells[`H${r}`] = { f: `=IF(OR(B${r}="",G${r}="",G${r}=0),"",B${r}/G${r})`, s: NUM }
    } else {
      cells[`C${r}`] = { f: `=IF(G${r}="","",I${r}*G${r}*(1+$C$5))`, s: { ...LABEL, ...NUM } }
    }
    cells[`D${r}`] = { f: `=MONTH(A${r})`, s: { ht: 2 } }
    cells[`E${r}`] = { f: `=(YEAR(A${r})-YEAR($A$${FIRST}))*12+MONTH(A${r})-MONTH($A$${FIRST})+1`, s: { ht: 2 } }
    cells[`G${r}`] = { f: `=IFERROR(INDEX(${index},D${r}),"")`, s: DEC }
    cells[`I${r}`] = { f: `=$H$8+$H$9*E${r}`, s: NUM }
  }
  for (let m = 0; m < 12; m++) {
    const r = FIRST + m
    cells[`K${r}`] = m + 1
    cells[`L${r}`] = { f: `=TEXT(DATE(2001,K${r},1),"mmmm")` }
    cells[`M${r}`] = { f: `=IFERROR(AVERAGEIFS(${past('F')},${past('D')},K${r}),"")`, s: DEC }
    cells[`N${r}`] = { f: `=IF(M${r}="","",M${r}/AVERAGE($M$${FIRST}:$M$${FIRST + 11}))`, s: DEC }
  }
  return book('Revenue Forecast', [sheet(ID, 'Forecast', cells, { 0: 110, 1: 110, 2: 110, 3: 100, 4: 80, 5: 125, 6: 125, 7: 130, 8: 110, 9: 24, 10: 50, 11: 110, 12: 115, 13: 125, 14: 24 }, undefined, {
    // History, then the forecast rows under their own heading: two areas of one width, read as one table.
    drawings: [chart(ID, 'forecast-line', 'line', `A${FIRST - 1}:C${END}`, 'Revenue: two years of history and the next twelve months', { at: 'P3', width: 660, height: 400 },
      'Line chart of monthly revenue over the two years of history, followed by the forecast for the next twelve months, with the same seasonal pattern.',
      { headers: true, categories: true, also: [`A${AHEAD}:C${LAST}`] })],
  })])
}

export const CORPORATE_FINANCE_TEMPLATES: GeneralTemplate[] = [
  { id: 'project-appraisal', title: 'Project appraisal (NPV and IRR)', description: 'NPV, IRR, MIRR, payback and profitability index of a ten-year project, with scenarios and a verdict.', build: projectAppraisal },
  { id: 'wacc', title: 'Cost of capital (WACC)', description: 'Cost of equity by CAPM, after-tax cost of debt and WACC, a beta from peers, and a sensitivity grid.', build: costOfCapital },
  { id: 'budget-vs-actual', title: 'Budget against actual', description: 'A year\'s budget and actuals by month, with the variance of any month and the year to date, line by line.', build: budgetAgainstActual },
  { id: 'cash-13-week', title: '13-week cash forecast', description: 'Receipts and payments week by week for a quarter, the lowest cash balance and any week under your minimum.', build: cashForecast },
  { id: 'ratios', title: 'Financial ratio analysis', description: 'Liquidity, leverage, profitability, efficiency and growth ratios over three years, against your benchmarks.', build: ratioAnalysis },
  { id: 'saas-metrics', title: 'Subscription business metrics', description: 'MRR, churn, CAC, lifetime value, LTV to CAC and cash runway over eighteen months, with charts.', build: subscriptionMetrics },
  { id: 'cap-table', title: 'Cap table and funding rounds', description: 'Founders, option pool and investors through a seed and a series A: shares, price, dilution and exit proceeds.', build: capTable },
  { id: 'debt-schedule', title: 'Debt schedule and covenants', description: 'Three loans over seven years: balances, interest and debt service, tested against leverage, cover and DSCR.', build: debtSchedule },
  { id: 'merger', title: 'Merger model (accretion and dilution)', description: 'What a deal does to the buyer\'s earnings per share, by premium and by how much is paid in stock.', build: mergerModel },
  { id: 'lease-vs-buy', title: 'Lease or buy', description: 'The after-tax cost of buying an asset with a loan against leasing it, year by year and in today\'s money.', build: leaseOrBuy },
  { id: 'working-capital', title: 'Working capital and cash cycle', description: 'Receivable, inventory and payable days, the cash conversion cycle, and the cash that target days would release.', build: workingCapital },
  { id: 'revenue-forecast', title: 'Revenue forecast', description: 'Twelve months ahead from two years of history: a trend line shaped by a seasonal index, with a chart.', build: revenueForecast },
]

