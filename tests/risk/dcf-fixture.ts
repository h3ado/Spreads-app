/**
 * Test fixture (the app's former fixed DCF template, kept for the risk tests): discounted cash flow: a five-year unlevered free-cash-flow build, WACC from CAPM,
 * terminal value by the Gordon growth formula and by an exit multiple, equity value
 * per share, and a sensitivity of the share price to WACC and terminal growth kept
 * calculated by a what-if Data Table.
 */
import { FMT, type TemplateInfo, WorkbookBuilder } from '../../src/finance/templates/builder'

const YEARS = ['D', 'E', 'F', 'G', 'H']

export const dcfInfo: TemplateInfo = {
  id: 'dcf',
  title: 'DCF valuation',
  description: 'Five-year free cash flow, WACC build-up, terminal value by Gordon growth and exit multiple, and a WACC × growth sensitivity table.',
  checks: ['DCF!C70', 'DCF!C71', 'DCF!C72'],
}

export function buildDcf() {
  const book = new WorkbookBuilder('DCF valuation')
  const s = book.sheet('dcf', 'DCF')
  s.width('A', 30).width('B', 250).width('C', 100)
  for (const c of [...YEARS, 'I']) s.width(c, 95)
  s.title('A1', 'Discounted cash flow valuation')
  s.note('A2', 'Blue cells are inputs; named inputs appear in the formulas. Currency in millions.')

  // ---- operating assumptions
  s.label('A4', 'Operating assumptions', true)
  s.label('B5', 'Revenue, last year').input('C5', 1_000, FMT.money)
  s.label('B6', 'Revenue growth').input('C6', 0.08, FMT.percent)
  s.label('B7', 'EBITDA margin').input('C7', 0.25, FMT.percent)
  s.label('B8', 'D&A, % of revenue').input('C8', 0.04, FMT.percent)
  s.label('B9', 'Capex, % of revenue').input('C9', 0.05, FMT.percent)
  s.label('B10', 'Net working capital, % of revenue change').input('C10', 0.1, FMT.percent)
  s.label('B11', 'Tax rate').input('C11', 0.25, FMT.percent)
  book.name('BaseRevenue', s, 'C5').name('RevenueGrowth', s, 'C6').name('EbitdaMargin', s, 'C7').name('DAPercent', s, 'C8')
    .name('CapexPercent', s, 'C9').name('NWCPercent', s, 'C10').name('TaxRate', s, 'C11')

  // ---- WACC
  s.label('A13', 'Cost of capital', true)
  s.label('B14', 'Risk-free rate').input('C14', 0.04, FMT.percent)
  s.label('B15', 'Equity risk premium').input('C15', 0.055, FMT.percent)
  s.label('B16', 'Beta').input('C16', 1.1, FMT.factor)
  s.label('B17', 'Pre-tax cost of debt').input('C17', 0.06, FMT.percent)
  s.label('B18', 'Equity weight, E / (D + E)').input('C18', 0.7, FMT.percent)
  s.label('B19', 'Cost of equity (CAPM)').formula('C19', 'C14+C16*C15', FMT.percent)
  s.label('B20', 'After-tax cost of debt').formula('C20', 'C17*(1-TaxRate)', FMT.percent)
  s.label('B21', 'WACC').formula('C21', 'C18*C19+(1-C18)*C20', FMT.percent, true)
  s.label('B22', 'WACC adjustment (sensitivity input)').input('C22', 0, FMT.percent)
  s.label('B23', 'Discount rate used').formula('C23', 'C21+C22', FMT.percent, true)
  book.name('WACC', s, 'C21').name('WACCAdjustment', s, 'C22').name('DiscountRate', s, 'C23')

  // ---- free cash flow
  s.label('A25', 'Free cash flow', true)
  s.header('B26', 'Year')
  s.header('C26', 0, FMT.integer)
  s.across('D', 'H', 26, (_c, p) => `${p}26+1`, FMT.integer)
  const lines: Array<[number, string, (c: string, p: string) => string, boolean?]> = [
    [27, 'Revenue', (c, p) => `${p}27*(1+RevenueGrowth)`],
    [28, 'EBITDA', (c) => `${c}27*EbitdaMargin`],
    [29, 'Depreciation and amortisation', (c) => `-${c}27*DAPercent`],
    [30, 'EBIT', (c) => `${c}28+${c}29`],
    [31, 'Taxes on EBIT', (c) => `-MAX(0,${c}30)*TaxRate`],
    [32, 'NOPAT', (c) => `${c}30+${c}31`, true],
    [33, 'Add back D&A', (c) => `-${c}29`],
    [34, 'Capital expenditure', (c) => `-${c}27*CapexPercent`],
    [35, 'Increase in net working capital', (c, p) => `-(${c}27-${p}27)*NWCPercent`],
    [36, 'Unlevered free cash flow', (c) => `${c}32+${c}33+${c}34+${c}35`, true],
    [37, 'Discount factor', (c) => `1/(1+DiscountRate)^${c}26`],
    [38, 'Present value of free cash flow', (c) => `${c}36*${c}37`],
  ]
  s.formula('C27', 'BaseRevenue', FMT.money)
  for (const [row, label, make, bold] of lines) {
    s.label(`B${row}`, label, bold)
    s.across('D', 'H', row, make, row === 37 ? FMT.factor : FMT.money, bold)
  }

  // ---- terminal value
  s.label('A40', 'Terminal value', true)
  s.label('B41', 'Terminal growth rate').input('C41', 0.025, FMT.percent)
  s.label('B42', 'Exit multiple, EV / EBITDA').input('C42', 10, FMT.multiple)
  book.name('TerminalGrowth', s, 'C41').name('ExitMultiple', s, 'C42')
  s.label('B43', 'Terminal value: Gordon growth').formula('C43', 'H36*(1+TerminalGrowth)/(DiscountRate-TerminalGrowth)', FMT.money)
  s.label('B44', 'Terminal value: exit multiple').formula('C44', 'H28*ExitMultiple', FMT.money)
  s.label('B45', 'Implied exit multiple (Gordon)').formula('C45', 'C43/H28', FMT.multiple)
  s.label('B46', 'Implied perpetual growth (exit multiple)').formula('C46', '(C44*DiscountRate-H36)/(C44+H36)', FMT.percent)

  // ---- valuation
  s.label('A48', 'Valuation', true)
  s.header('C49', 'Gordon')
  s.header('D49', 'Exit multiple')
  s.label('B50', 'Sum of PV of free cash flow').formula('C50', 'SUM(D38:H38)', FMT.money).formula('D50', 'C50', FMT.money)
  s.label('B51', 'PV of terminal value').formula('C51', 'C43*H37', FMT.money).formula('D51', 'C44*H37', FMT.money)
  s.label('B52', 'Enterprise value').formula('C52', 'C50+C51', FMT.money, true).formula('D52', 'D50+D51', FMT.money, true)
  s.label('B53', 'Net debt').input('C53', 500, FMT.money)
  s.label('B54', 'Equity value').formula('C54', 'C52-$C$53', FMT.money).formula('D54', 'D52-$C$53', FMT.money)
  s.label('B55', 'Diluted shares (millions)').input('C55', 100, FMT.money)
  s.label('B56', 'Value per share').formula('C56', 'C54/$C$55', FMT.currency, true).formula('D56', 'D54/$C$55', FMT.currency, true)
  s.label('B57', 'Terminal value share of EV').formula('C57', 'C51/C52', FMT.percent).formula('D57', 'D51/D52', FMT.percent)
  book.name('SharePrice', s, 'C56')

  // ---- sensitivity (what-if Data Table): rows vary the WACC adjustment, columns the terminal growth.
  s.label('A59', 'Sensitivity: value per share (Gordon)', true)
  s.note('B60', 'Rows: WACC (adjustment in column C); columns: terminal growth. A live Data Table.')
  s.label('B61', 'WACC →')
  // The table occupies C62:H67: corner formula, growth values across, WACC adjustments down.
  s.formula('C62', 'SharePrice', FMT.currency, true)
  ;[0.015, 0.02, 0.025, 0.03, 0.035].forEach((g, i) => s.input(`${YEARS[i]}62`, g, FMT.percent))
  ;[-0.01, -0.005, 0, 0.005, 0.01].forEach((adjustment, i) => {
    s.input(`C${63 + i}`, adjustment, FMT.percent)
    s.formula(`B${63 + i}`, `WACC+C${63 + i}`, FMT.percent)
  })
  book.dataTable(s, 'C62:H67', { row: 'C41', column: 'C22' })

  s.label('A69', 'Checks', true)
  s.label('B70', 'Discount rate above terminal growth').check('C70', 'DiscountRate>TerminalGrowth')
  s.label('B71', 'Free cash flow adds up').check('C71', 'ABS(SUM(D36:H36)-SUM(D32:H35))<Tolerance')
  s.label('B72', 'Exit multiple implies growth below the discount rate').check('C72', 'C46<DiscountRate')
  s.label('B73', 'Tolerance').input('C73', 0.001, FMT.factor)
  book.name('Tolerance', s, 'C73')
  return book.build()
}
