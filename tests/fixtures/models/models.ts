/**
 * Three hand-written financial models, laid out the way analysts build them in Excel, for
 * Finance › Model › Recognise Model Structure (src/finance/recognise). Not built by the app's own
 * model builders: own headers, own colours, deliberate slips.
 *
 * - `threeStatement()`: Assumptions, IS, BS, CF, annual 2019A–2028E ("A/E" suffixes), blue inputs,
 *   green links, black formulas, balanced; slips: a black input (tax rate), a blue formula (IS F8)
 *   and a typed number in a forecast column (CF K12, capex 2028E).
 * - `monthlyBudget()`: one sheet, "Jan-25" … "Dec-25" headers plus an FY total column, an A/F
 *   flag row (Jan–Mar actual), no colour convention.
 * - `dcf()`: one sheet, FY2025–FY2029 headers, year end June stated in the subtitle, scalar
 *   inputs (WACC, growth, …) and the outputs EV, equity value and value per share.
 *
 * `node tests/fixtures/make-model-fixtures.mjs` writes them as .xlsx with the app's own xlsx writer
 * (tests/fixtures/models/*.xlsx), with the macro workbook used by the VBA conversion tests.
 */
import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'

const BLUE = '#0000FF'
const GREEN = '#008000'

type Spec = number | string | { f: string; c?: 'blue' | 'green' | 'black'; fmt?: string } | { v: number; c?: 'blue' | 'green' | 'black'; fmt?: string }

const letter = (column: number): string => {
  let n = column + 1
  let out = ''
  while (n > 0) {
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

function parse(address: string): [number, number] {
  const m = /^([A-Z]+)(\d+)$/.exec(address)!
  const column = [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
  return [Number(m[2]) - 1, column]
}

function cell(spec: Spec): ICellData {
  if (typeof spec === 'number') return { v: spec, t: 2, s: { cl: { rgb: BLUE } } }
  if (typeof spec === 'string') return { v: spec, t: 1 }
  const style: IStyleData = {}
  const colour = spec.c ?? ('f' in spec ? (/!/.test(spec.f) ? 'green' : 'black') : 'blue')
  if (colour === 'blue') style.cl = { rgb: BLUE }
  else if (colour === 'green') style.cl = { rgb: GREEN }
  if (spec.fmt) style.n = { pattern: spec.fmt }
  if ('f' in spec) return { f: spec.f.startsWith('=') ? spec.f : `=${spec.f}`, s: style }
  return { v: spec.v, t: 2, s: style }
}

function sheet(id: string, name: string, cells: Record<string, Spec>, widths: Record<number, number> = { 0: 230 }): IWorksheetData {
  const cellData: Record<number, Record<number, ICellData>> = {}
  let rows = 0
  let columns = 0
  for (const [address, spec] of Object.entries(cells)) {
    const [r, c] = parse(address)
    ;(cellData[r] ??= {})[c] = cell(spec)
    rows = Math.max(rows, r + 1)
    columns = Math.max(columns, c + 1)
  }
  return {
    id, name, cellData, rowCount: Math.max(100, rows + 20), columnCount: Math.max(26, columns + 4),
    columnData: Object.fromEntries(Object.entries(widths).map(([c, w]) => [c, { w }])),
  } as unknown as IWorksheetData
}

function workbook(id: string, name: string, sheets: IWorksheetData[]): IWorkbookData {
  return {
    id, name, appVersion: '1', locale: 'enUS' as never, styles: {},
    sheetOrder: sheets.map((s) => s.id),
    sheets: Object.fromEntries(sheets.map((s) => [s.id, s])),
    resources: [],
  } as IWorkbookData
}

// ------------------------------------------------------------------ three-statement, 2019A–2028E

const YEARS = 10
const FIRST = 1 // column B
const ACTUALS = 5
const yearHeader = (row: number): Record<string, Spec> => Object.fromEntries(Array.from({ length: YEARS }, (_, k) => [`${letter(FIRST + k)}${row}`, `${2019 + k}${k < ACTUALS ? 'A' : 'E'}`]))
const across = (row: number, make: (col: string, prev: string, k: number) => Spec | null, from = 0): Record<string, Spec> => {
  const out: Record<string, Spec> = {}
  for (let k = from; k < YEARS; k++) {
    const spec = make(letter(FIRST + k), letter(FIRST + k - 1), k)
    if (spec !== null) out[`${letter(FIRST + k)}${row}`] = spec
  }
  return out
}
const firstThen = (row: number, first: number, then: (col: string, prev: string) => string): Record<string, Spec> =>
  across(row, (col, prev, k) => (k === 0 ? first : { f: then(col, prev) }))
const actualThen = (row: number, actuals: number[], forecast: (col: string, prev: string) => string): Record<string, Spec> =>
  across(row, (col, prev, k) => (k < ACTUALS ? actuals[k] : { f: forecast(col, prev) }))

export function threeStatement(): IWorkbookData {
  const pct = '0.0%'
  const assumptions = sheet('assumptions', 'Assumptions', {
    A1: 'Assumptions', A2: 'USD millions',
    ...yearHeader(4),
    A6: 'Revenue growth %',
    ...across(6, (_c, _p, k) => (k < ACTUALS ? null : { v: [0.08, 0.07, 0.06, 0.05, 0.05][k - ACTUALS], fmt: pct })),
    A8: 'Operating assumptions',
    A9: 'COGS % of revenue', B9: { v: 0.4, fmt: pct },
    A10: 'Opex % of revenue', B10: { v: 0.25, fmt: pct },
    A11: 'D&A % of revenue', B11: { v: 0.05, fmt: pct },
    A12: 'Interest rate on debt', B12: { v: 0.06, fmt: pct },
    // Slip: an input in black.
    A13: 'Tax rate', B13: { v: 0.25, fmt: pct, c: 'black' },
    A14: 'Receivables % of revenue', B14: { v: 0.15, fmt: pct },
    A15: 'Payables % of COGS', B15: { v: 0.2, fmt: pct },
    A16: 'Capex % of revenue', B16: { v: 0.07, fmt: pct },
  })
  const is = sheet('is', 'IS', {
    A1: 'Income Statement', A2: 'USD millions',
    ...yearHeader(4),
    A6: 'Revenue', ...actualThen(6, [100, 108, 117, 125, 134], (c, p) => `${p}6*(1+Assumptions!${c}$6)`),
    A7: 'Cost of goods sold', ...actualThen(7, [40, 43, 47, 50, 54], (c) => `${c}6*Assumptions!$B$9`),
    A8: 'Gross profit', ...across(8, (c) => ({ f: `${c}6-${c}7` })),
    A10: 'Operating expenses', ...actualThen(10, [25, 27, 29, 31, 33], (c) => `${c}6*Assumptions!$B$10`),
    A11: 'EBITDA', ...across(11, (c) => ({ f: `${c}8-${c}10` })),
    A13: 'Depreciation and amortisation', ...actualThen(13, [5, 5, 6, 6, 7], (c) => `${c}6*Assumptions!$B$11`),
    A14: 'EBIT', ...across(14, (c) => ({ f: `${c}11-${c}13` })),
    A16: 'Interest expense', ...across(16, (c) => ({ f: `BS!${c}12*Assumptions!$B$12` })),
    A17: 'Profit before tax', ...across(17, (c) => ({ f: `${c}14-${c}16` })),
    A19: 'Income tax', ...across(19, (c) => ({ f: `${c}17*Assumptions!$B$13` })),
    A20: 'Net income', ...across(20, (c) => ({ f: `${c}17-${c}19` })),
  })
  // Slip: a formula in blue.
  ;(is.cellData as Record<number, Record<number, ICellData>>)[7][5].s = { cl: { rgb: BLUE } }
  const bs = sheet('bs', 'BS', {
    A1: 'Balance Sheet', A2: 'USD millions',
    ...yearHeader(4),
    A6: 'Cash', ...firstThen(6, 20, (c) => `CF!${c}20`),
    A7: 'Accounts receivable', ...firstThen(7, 15, (c) => `IS!${c}6*Assumptions!$B$14`),
    A8: 'PP&E', ...firstThen(8, 80, (c, p) => `${p}8-CF!${c}12-IS!${c}13`),
    A9: 'Total assets', ...across(9, (c) => ({ f: `SUM(${c}6:${c}8)` })),
    A11: 'Accounts payable', ...firstThen(11, 8, (c) => `IS!${c}7*Assumptions!$B$15`),
    A12: 'Debt', ...firstThen(12, 50, (_c, p) => `${p}12`),
    A13: 'Total liabilities', ...across(13, (c) => ({ f: `SUM(${c}11:${c}12)` })),
    A15: 'Share capital', ...firstThen(15, 30, (_c, p) => `${p}15`),
    A16: 'Retained earnings', ...firstThen(16, 27, (c, p) => `${p}16+IS!${c}20`),
    A17: 'Total equity', ...across(17, (c) => ({ f: `SUM(${c}15:${c}16)` })),
    A19: 'Total liabilities and equity', ...across(19, (c) => ({ f: `${c}13+${c}17` })),
  })
  const capex = [-8, -9, -9, -10]
  const cf = sheet('cf', 'CF', {
    A1: 'Cash Flow Statement', A2: 'USD millions',
    ...yearHeader(4),
    A6: 'Net income', ...across(6, (c) => ({ f: `IS!${c}20` }), 1),
    A7: 'Depreciation and amortisation', ...across(7, (c) => ({ f: `IS!${c}13` }), 1),
    A8: 'Change in receivables', ...across(8, (c, p) => ({ f: `BS!${p}7-BS!${c}7` }), 1),
    A9: 'Change in payables', ...across(9, (c, p) => ({ f: `BS!${c}11-BS!${p}11` }), 1),
    A10: 'Cash from operating activities', ...across(10, (c) => ({ f: `SUM(${c}6:${c}9)` }), 1),
    A12: 'Capital expenditure', ...across(12, (c, _p, k) => (k < ACTUALS ? capex[k - 1] : k === YEARS - 1 ? -15 : { f: `-IS!${c}6*Assumptions!$B$16` }), 1),
    A13: 'Cash from investing activities', ...across(13, (c) => ({ f: `${c}12` }), 1),
    A15: 'Change in debt', ...across(15, (c, p) => ({ f: `BS!${c}12-BS!${p}12` }), 1),
    A16: 'Cash from financing activities', ...across(16, (c) => ({ f: `${c}15` }), 1),
    A18: 'Net change in cash', ...across(18, (c) => ({ f: `${c}10+${c}13+${c}16` }), 1),
    A19: 'Cash at beginning of period', ...across(19, (_c, p) => ({ f: `${p}20` }), 1),
    A20: 'Cash at end of period', B20: 20, ...across(20, (c) => ({ f: `${c}19+${c}18` }), 1),
  })
  return workbook('model-3s', 'Three-statement model', [assumptions, is, bs, cf])
}

// ------------------------------------------------------------------ monthly budget

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

export function monthlyBudget(): IWorkbookData {
  const cells: Record<string, Spec> = { A1: 'Operating Budget 2025', A2: 'USD', A4: 'Line item', A5: 'A/F', N4: 'FY2025 Total' }
  MONTHS.forEach((m, i) => {
    cells[`${letter(1 + i)}4`] = `${m}-25`
    cells[`${letter(1 + i)}5`] = i < 3 ? 'A' : 'F'
  })
  const lines: Array<[number, string, number]> = [[8, 'Product A', 12_000], [9, 'Product B', 8_000], [10, 'Services', 3_500], [14, 'Salaries', 9_000], [15, 'Rent', 2_000], [16, 'Marketing', 1_500], [17, 'Software', 800]]
  cells.A7 = 'Revenue'
  cells.A13 = 'Expenses'
  for (const [row, label, base] of lines) {
    cells[`A${row}`] = label
    MONTHS.forEach((_m, i) => {
      cells[`${letter(1 + i)}${row}`] = { v: Math.round(base * (1 + 0.01 * i) + (row % 3) * 10 * i), c: 'black' }
    })
    cells[`N${row}`] = { f: `SUM(B${row}:M${row})`, c: 'black' }
  }
  cells.A11 = 'Total revenue'
  cells.A18 = 'Total expenses'
  cells.A20 = 'Net income'
  for (let i = 0; i <= 12; i++) {
    const c = letter(1 + i)
    cells[`${c}11`] = { f: `SUM(${c}8:${c}10)`, c: 'black' }
    cells[`${c}18`] = { f: `SUM(${c}14:${c}17)`, c: 'black' }
    cells[`${c}20`] = { f: `${c}11-${c}18`, c: 'black' }
  }
  return workbook('model-budget', 'Budget 2025', [sheet('budget', 'Budget 2025', cells)])
}

// ------------------------------------------------------------------ DCF

export function dcf(): IWorkbookData {
  const cols = ['B', 'C', 'D', 'E', 'F']
  const pct = '0.0%'
  const cells: Record<string, Spec> = {
    A1: 'Discounted Cash Flow Valuation', A2: 'USD millions; fiscal year ends 30 June',
    A6: 'Revenue', A7: 'EBIT margin %', A8: 'EBIT', A9: 'Tax on EBIT',
    A11: 'NOPAT', A12: 'D&A', A13: 'Capital expenditure', A14: 'Change in working capital', A15: 'Unlevered free cash flow',
    A17: 'Discount period', A18: 'Discount factor', A19: 'PV of free cash flow',
    A21: 'Assumptions', A22: 'WACC', B22: { v: 0.09, fmt: pct }, A23: 'Tax rate', B23: { v: 0.25, fmt: pct }, A24: 'Terminal growth rate', B24: { v: 0.025, fmt: pct },
    A25: 'D&A % of revenue', B25: { v: 0.04, fmt: pct }, A26: 'Capex % of revenue', B26: { v: 0.05, fmt: pct },
    A28: 'Valuation', A29: 'Sum of PV of free cash flows', B29: { f: 'SUM(B19:F19)' }, A30: 'Terminal value', B30: { f: 'F15*(1+B24)/(B22-B24)' },
    A31: 'PV of terminal value', B31: { f: 'B30*F18' }, A32: 'Enterprise value', B32: { f: 'B29+B31' }, A33: 'Net debt', B33: 300,
    A34: 'Equity value', B34: { f: 'B32-B33' }, A35: 'Shares outstanding', B35: 100, A36: 'Value per share', B36: { f: 'B34/B35', fmt: '0.00' },
  }
  cols.forEach((c, i) => {
    cells[`${c}4`] = `FY${2025 + i}`
    cells[`${c}6`] = [500, 540, 580, 620, 660][i]
    cells[`${c}7`] = { v: 0.2, fmt: pct }
    cells[`${c}8`] = { f: `${c}6*${c}7` }
    cells[`${c}9`] = { f: `-${c}8*$B$23` }
    cells[`${c}11`] = { f: `${c}8+${c}9` }
    cells[`${c}12`] = { f: `${c}6*$B$25` }
    cells[`${c}13`] = { f: `-${c}6*$B$26` }
    cells[`${c}14`] = [-5, -6, -6, -7, -7][i]
    cells[`${c}15`] = { f: `SUM(${c}11:${c}14)` }
    cells[`${c}17`] = { v: i + 0.5 }
    cells[`${c}18`] = { f: `1/(1+$B$22)^${c}17`, fmt: '0.000' }
    cells[`${c}19`] = { f: `${c}15*${c}18` }
  })
  return workbook('model-dcf', 'DCF', [sheet('dcf', 'DCF', cells)])
}

// ------------------------------------------------------------------ the macro workbook (VBA conversion)

/** Module1 of tests/fixtures/models/macros.xlsm: what the e2e converts and runs. */
export const MACRO_MODULE = `' Fills a small table of squares and labels the total.
Sub FillSquares()
    Dim i As Long
    For i = 1 To 5
        Cells(i, 1).Value = i
        Cells(i, 2).Formula = "=A" & i & "^2"
    Next i
    Range("C1").Value = "Total"
    Range("D1").Formula = "=SUM(B1:B5)"
    Range("C1:D1").Font.Bold = True
    If Range("A5").Value = 5 Then
        Range("C2").Value = UCase(Left("done here", 4))
    End If
    MsgBox "Filled " & 5 & " rows"
End Sub

' Never converted: it would delete files in Excel.
Sub Cleanup()
    Shell "cmd /c del *.*"
    Kill "C:\\Temp\\*.*"
End Sub
`

export function macroWorkbook(vbaProjectBase64: string): IWorkbookData {
  const wb = workbook('macro-wb', 'Macros', [sheet('s1', 'Sheet1', { A8: 'Run FillSquares to fill A1:D5.' })])
  wb.resources = [{ name: 'SHEET_XLSX_EXTRAS_PLUGIN', data: JSON.stringify({ version: 1, sheets: { s1: { codeName: 'Sheet1' } }, workbook: { vbaProject: vbaProjectBase64, workbookPr: { codeName: 'ThisWorkbook' } } }) }]
  return wb
}
