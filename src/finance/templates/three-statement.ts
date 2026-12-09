/**
 * Three-statement model: income statement, balance sheet and cash flow statement on
 * their own sheets, linked, driven by an assumptions sheet, with a balance check on
 * every year. Interest is on opening debt, so there is no circular reference.
 */
import { FMT, type TemplateInfo, WorkbookBuilder } from './builder'

const COLS = ['D', 'E', 'F', 'G', 'H'] as const

export const threeStatementInfo: TemplateInfo = {
  id: 'three-statement',
  title: 'Three-statement model',
  description: 'Linked income statement, balance sheet and cash flow, driven by an assumptions sheet, with a balance check row.',
  checks: ['BS!C22', 'BS!D21', 'BS!E21', 'BS!F21', 'BS!G21', 'BS!H21', 'CF!C25'],
}

export function buildThreeStatement() {
  const book = new WorkbookBuilder('Three-statement model')
  const a = book.sheet('assumptions', 'Assumptions')
  const is = book.sheet('is', 'IS')
  const bs = book.sheet('bs', 'BS')
  const cf = book.sheet('cf', 'CF')

  // ---- assumptions
  a.width('A', 30).width('B', 280).width('C', 100)
  a.title('A1', 'Assumptions')
  a.note('A2', 'Blue cells are inputs. Currency in millions. The opening balance sheet is on the BS sheet, column C.')
  const inputs: Array<[number, string, string, number, typeof FMT[keyof typeof FMT]]> = [
    [4, 'Revenue, last year', 'Revenue0', 1_000, FMT.money],
    [5, 'Revenue growth', 'Growth', 0.07, FMT.percent],
    [6, 'Cost of goods sold, % of revenue', 'COGSPercent', 0.6, FMT.percent],
    [7, 'SG&A, % of revenue', 'SGAPercent', 0.15, FMT.percent],
    [8, 'Depreciation, % of opening PP&E', 'DepreciationRate', 0.1, FMT.percent],
    [9, 'Capex, % of revenue', 'CapexRate', 0.06, FMT.percent],
    [10, 'Interest rate on debt', 'DebtRate', 0.06, FMT.percent],
    [11, 'Tax rate', 'Tax', 0.25, FMT.percent],
    [12, 'Receivable days', 'ReceivableDays', 45, FMT.integer],
    [13, 'Inventory days (of COGS)', 'InventoryDays', 60, FMT.integer],
    [14, 'Payable days (of COGS)', 'PayableDays', 40, FMT.integer],
    [15, 'Debt repayment per year', 'Repayment', 50, FMT.money],
    [16, 'Dividend payout ratio', 'Payout', 0.3, FMT.percent],
    [17, 'Days in year', 'DaysInYear', 365, FMT.integer],
    [18, 'Check tolerance', 'Tolerance', 0.001, FMT.factor],
  ]
  for (const [row, label, name, value, format] of inputs) {
    a.label(`B${row}`, label).input(`C${row}`, value, format)
    book.name(name, a, `C${row}`)
  }

  const years = (sheet: typeof is, row: number) => {
    sheet.header(`B${row}`, 'Year')
    sheet.header(`C${row}`, 0, FMT.integer)
    sheet.across('D', 'H', row, (_c, p) => `${p}${row}+1`, FMT.integer)
  }
  const line = (sheet: typeof is, row: number, label: string, make: (c: string, p: string) => string, bold = false, from: 'D' | 'C' = 'D') => {
    sheet.label(`B${row}`, label, bold)
    sheet.across(from, 'H', row, make, FMT.money, bold)
  }

  // ---- income statement
  is.width('A', 30).width('B', 240)
  for (const c of ['C', ...COLS]) is.width(c, 95)
  is.title('A1', 'Income statement')
  years(is, 3)
  is.label('B4', 'Revenue', true).formula('C4', 'Revenue0', FMT.money, true)
  is.across('D', 'H', 4, (_c, p) => `${p}4*(1+Growth)`, FMT.money, true)
  line(is, 5, 'Cost of goods sold', (c) => `-${c}4*COGSPercent`)
  line(is, 6, 'Gross profit', (c) => `${c}4+${c}5`, true)
  line(is, 7, 'SG&A', (c) => `-${c}4*SGAPercent`)
  line(is, 8, 'EBITDA', (c) => `${c}6+${c}7`, true)
  line(is, 9, 'Depreciation', (_c, p) => `-BS!${p}8*DepreciationRate`)
  line(is, 10, 'EBIT', (c) => `${c}8+${c}9`)
  line(is, 11, 'Interest expense', (_c, p) => `-BS!${p}13*DebtRate`)
  line(is, 12, 'Pre-tax income', (c) => `${c}10+${c}11`)
  line(is, 13, 'Income tax', (c) => `-MAX(0,${c}12)*Tax`)
  line(is, 14, 'Net income', (c) => `${c}12+${c}13`, true)

  // ---- balance sheet: column C is the opening balance (inputs)
  bs.width('A', 30).width('B', 240)
  for (const c of ['C', ...COLS]) bs.width(c, 95)
  bs.title('A1', 'Balance sheet')
  years(bs, 3)
  bs.label('A4', 'Assets', true)
  bs.label('B5', 'Cash').input('C5', 100, FMT.money)
  bs.across('D', 'H', 5, (c) => `CF!${c}23`, FMT.money)
  bs.label('B6', 'Accounts receivable').input('C6', 120, FMT.money)
  bs.across('D', 'H', 6, (c) => `IS!${c}4*ReceivableDays/DaysInYear`, FMT.money)
  bs.label('B7', 'Inventory').input('C7', 90, FMT.money)
  bs.across('D', 'H', 7, (c) => `-IS!${c}5*InventoryDays/DaysInYear`, FMT.money)
  bs.label('B8', 'Property, plant and equipment').input('C8', 500, FMT.money)
  bs.across('D', 'H', 8, (c, p) => `${p}8-CF!${c}13+IS!${c}9`, FMT.money)
  line(bs, 9, 'Total assets', (c) => `SUM(${c}5:${c}8)`, true, 'C')
  bs.label('A11', 'Liabilities and equity', true)
  bs.label('B12', 'Accounts payable').input('C12', 70, FMT.money)
  bs.across('D', 'H', 12, (c) => `-IS!${c}5*PayableDays/DaysInYear`, FMT.money)
  bs.label('B13', 'Debt').input('C13', 400, FMT.money)
  bs.across('D', 'H', 13, (_c, p) => `MAX(0,${p}13-Repayment)`, FMT.money)
  bs.label('B14', 'Shareholders\' equity').input('C14', 340, FMT.money)
  bs.across('D', 'H', 14, (c, p) => `${p}14+IS!${c}14+CF!${c}18`, FMT.money)
  line(bs, 15, 'Total liabilities and equity', (c) => `SUM(${c}12:${c}14)`, true, 'C')
  bs.label('B17', 'Difference (assets - liabilities and equity)')
  bs.across('C', 'H', 17, (c) => `${c}9-${c}15`, FMT.money)
  bs.label('B21', 'Balance check')
  for (const c of ['C', ...COLS]) bs.check(`${c}21`, `ABS(${c}17)<Tolerance`)
  bs.label('B22', 'All years balance').check('C22', 'AND(C21:H21)')

  // ---- cash flow statement
  cf.width('A', 30).width('B', 260)
  for (const c of ['C', ...COLS]) cf.width(c, 95)
  cf.title('A1', 'Cash flow statement')
  years(cf, 3)
  cf.label('A4', 'Operating activities', true)
  line(cf, 5, 'Net income', (c) => `IS!${c}14`)
  line(cf, 6, 'Depreciation', (c) => `-IS!${c}9`)
  line(cf, 7, 'Change in receivables', (c, p) => `BS!${p}6-BS!${c}6`)
  line(cf, 8, 'Change in inventory', (c, p) => `BS!${p}7-BS!${c}7`)
  line(cf, 9, 'Change in payables', (c, p) => `BS!${c}12-BS!${p}12`)
  line(cf, 10, 'Cash from operations', (c) => `SUM(${c}5:${c}9)`, true)
  cf.label('A12', 'Investing activities', true)
  line(cf, 13, 'Capital expenditure', (c) => `-IS!${c}4*CapexRate`)
  line(cf, 14, 'Cash from investing', (c) => `${c}13`, true)
  cf.label('A16', 'Financing activities', true)
  line(cf, 17, 'Debt repaid', (c, p) => `BS!${c}13-BS!${p}13`)
  line(cf, 18, 'Dividends', (c) => `-MAX(0,IS!${c}14)*Payout`)
  line(cf, 19, 'Cash from financing', (c) => `${c}17+${c}18`, true)
  line(cf, 21, 'Net change in cash', (c) => `${c}10+${c}14+${c}19`, true)
  line(cf, 22, 'Opening cash', (_c, p) => `BS!${p}5`)
  line(cf, 23, 'Closing cash', (c) => `${c}22+${c}21`, true)
  cf.label('B25', 'Check: closing cash is the balance sheet cash').check('C25', 'SUMPRODUCT(ABS(D23:H23-BS!D5:H5))<Tolerance')
  return book.build()
}
