/**
 * Leveraged buyout: sources and uses, five years of EBITDA-driven cash flow, a
 * debt schedule with mandatory amortisation and a cash sweep of the senior loan,
 * subordinated notes repaid at exit, and returns (IRR and MOIC).
 *
 * Interest is charged on opening balances so the model has no circular reference.
 */
import { FMT, type TemplateInfo, WorkbookBuilder } from './builder'

const YEARS = ['D', 'E', 'F', 'G', 'H']

export const lboInfo: TemplateInfo = {
  id: 'lbo',
  title: 'LBO model',
  description: 'Sources and uses, debt schedule with cash sweep, and sponsor returns (IRR, MOIC).',
  checks: ['LBO!C62', 'LBO!C63', 'LBO!C64', 'LBO!C65'],
}

export function buildLbo() {
  const book = new WorkbookBuilder('LBO model')
  const s = book.sheet('lbo', 'LBO')
  s.width('A', 30).width('B', 260).width('C', 100)
  for (const c of YEARS) s.width(c, 95)
  s.title('A1', 'Leveraged buyout')
  s.note('A2', 'Blue cells are inputs. Currency in millions. Interest is on opening balances (no circularity).')

  s.label('A4', 'Transaction', true)
  s.label('B5', 'Entry EBITDA').input('C5', 100, FMT.money)
  s.label('B6', 'Entry multiple, EV / EBITDA').input('C6', 8, FMT.multiple)
  s.label('B7', 'Transaction fees, % of EV').input('C7', 0.02, FMT.percent)
  s.label('B8', 'Senior loan, × EBITDA').input('C8', 3, FMT.multiple)
  s.label('B9', 'Senior loan interest rate').input('C9', 0.07, FMT.percent)
  s.label('B10', 'Senior mandatory amortisation, % of original per year').input('C10', 0.05, FMT.percent)
  s.label('B11', 'Subordinated notes, × EBITDA').input('C11', 1.5, FMT.multiple)
  s.label('B12', 'Subordinated notes interest rate').input('C12', 0.1, FMT.percent)
  s.label('B13', 'Cash sweep, % of excess cash').input('C13', 1, FMT.percent)
  book.name('EntryEBITDA', s, 'C5').name('EntryMultiple', s, 'C6').name('FeesPercent', s, 'C7').name('SeniorLeverage', s, 'C8')
    .name('SeniorRate', s, 'C9').name('SeniorAmortisation', s, 'C10').name('SubLeverage', s, 'C11').name('SubRate', s, 'C12').name('SweepPercent', s, 'C13')

  s.label('A15', 'Operations and exit', true)
  s.label('B16', 'EBITDA growth').input('C16', 0.06, FMT.percent)
  s.label('B17', 'D&A, % of EBITDA').input('C17', 0.15, FMT.percent)
  s.label('B18', 'Capex, % of EBITDA').input('C18', 0.2, FMT.percent)
  s.label('B19', 'Net working capital, % of EBITDA change').input('C19', 0.1, FMT.percent)
  s.label('B20', 'Tax rate').input('C20', 0.25, FMT.percent)
  s.label('B21', 'Exit multiple, EV / EBITDA').input('C21', 8, FMT.multiple)
  book.name('EBITDAGrowth', s, 'C16').name('DAShare', s, 'C17').name('CapexShare', s, 'C18').name('NWCShare', s, 'C19').name('LBOTaxRate', s, 'C20').name('ExitMultipleLBO', s, 'C21')

  // ---- sources and uses
  s.label('A23', 'Sources and uses', true)
  s.header('B24', 'Uses')
  s.label('B25', 'Purchase enterprise value').formula('C25', 'EntryEBITDA*EntryMultiple', FMT.money)
  s.label('B26', 'Transaction fees').formula('C26', 'C25*FeesPercent', FMT.money)
  s.label('B27', 'Total uses').formula('C27', 'C25+C26', FMT.money, true)
  s.header('B28', 'Sources')
  s.label('B29', 'Senior loan').formula('C29', 'EntryEBITDA*SeniorLeverage', FMT.money)
  s.label('B30', 'Subordinated notes').formula('C30', 'EntryEBITDA*SubLeverage', FMT.money)
  s.label('B31', 'Sponsor equity').formula('C31', 'C27-C29-C30', FMT.money)
  s.label('B32', 'Total sources').formula('C32', 'SUM(C29:C31)', FMT.money, true)
  book.name('SponsorEquity', s, 'C31')

  // ---- operations
  s.label('A34', 'Cash flow', true)
  s.header('B35', 'Year')
  s.header('C35', 0, FMT.integer)
  s.across('D', 'H', 35, (_c, p) => `${p}35+1`, FMT.integer)
  s.label('B36', 'EBITDA').formula('C36', 'EntryEBITDA', FMT.money)
  s.across('D', 'H', 36, (_c, p) => `${p}36*(1+EBITDAGrowth)`, FMT.money)
  const rows: Array<[number, string, (c: string, p: string) => string, boolean?]> = [
    [37, 'Depreciation and amortisation', (c) => `-${c}36*DAShare`],
    [38, 'EBIT', (c) => `${c}36+${c}37`],
    [39, 'Interest: senior loan', (c, p) => `-${p}48*SeniorRate`],
    [40, 'Interest: subordinated notes', (c, p) => `-${p}52*SubRate`],
    [41, 'Pre-tax income', (c) => `${c}38+${c}39+${c}40`],
    [42, 'Taxes', (c) => `-MAX(0,${c}41)*LBOTaxRate`],
    [43, 'Net income', (c) => `${c}41+${c}42`, true],
    [44, 'Free cash flow (NI + D&A - capex - NWC)', (c, p) => `${c}43-${c}37-${c}36*CapexShare-(${c}36-${p}36)*NWCShare`, true],
  ]
  for (const [row, label, make, bold] of rows) {
    s.label(`B${row}`, label, bold)
    s.across('D', 'H', row, make, FMT.money, bold)
  }

  // ---- debt schedule
  s.label('A46', 'Debt schedule', true)
  s.label('B47', 'Senior loan: opening')
  s.across('D', 'H', 47, (_c, p) => `${p}48`, FMT.money)
  s.label('B48', 'Senior loan: closing').formula('C48', 'C29', FMT.money)
  s.across('D', 'H', 48, (c) => `${c}47-${c}49-${c}50`, FMT.money, true)
  s.label('B49', 'Mandatory amortisation')
  s.across('D', 'H', 49, (c) => `MIN(${c}47,$C$29*SeniorAmortisation)`, FMT.money)
  s.label('B50', 'Cash sweep')
  s.across('D', 'H', 50, (c) => `MAX(0,MIN(${c}47-${c}49,(${c}44-${c}49)*SweepPercent))`, FMT.money)
  s.label('B51', 'Subordinated notes: opening')
  s.across('D', 'H', 51, (_c, p) => `${p}52`, FMT.money)
  s.label('B52', 'Subordinated notes: closing').formula('C52', 'C30', FMT.money)
  s.across('D', 'H', 52, (c) => `${c}51`, FMT.money, true)
  s.label('B53', 'Cash: closing').input('C53', 0, FMT.money)
  s.across('D', 'H', 53, (c, p) => `${p}53+${c}44-${c}49-${c}50`, FMT.money)
  s.label('B54', 'Net debt').formula('C54', 'C48+C52-C53', FMT.money)
  s.across('D', 'H', 54, (c) => `${c}48+${c}52-${c}53`, FMT.money)
  s.label('B55', 'Net debt / EBITDA').formula('C55', 'C54/C36', FMT.multiple)
  s.across('D', 'H', 55, (c) => `${c}54/${c}36`, FMT.multiple)

  // ---- returns
  s.label('A57', 'Returns', true)
  s.label('B58', 'Exit enterprise value').formula('C58', 'H36*ExitMultipleLBO', FMT.money)
  s.label('B59', 'Exit equity value').formula('C59', 'C58-H54', FMT.money, true)
  s.label('B60', 'Sponsor cash flows')
  s.formula('C60', '-C31', FMT.money)
  s.across('D', 'G', 60, () => '0', FMT.money)
  s.formula('H60', 'C59', FMT.money)
  s.label('B61', 'MOIC').formula('C61', 'C59/SponsorEquity', FMT.multiple, true)
  s.label('D61', 'IRR').formula('E61', 'IRR(C60:H60)', FMT.percent, true)

  s.label('B62', 'Check: sources equal uses').check('C62', 'ABS(C32-C27)<Tolerance')
  s.label('B63', 'Check: no negative debt or cash').check('C63', 'AND(MIN(C48:H48)>=0,MIN(C52:H52)>=0,MIN(C53:H53)>=0)')
  s.label('B64', 'Check: IRR agrees with MOIC').check('C64', 'ABS(E61-(C61^(1/H35)-1))<Tolerance')
  s.label('B65', 'Check: debt paid down').check('C65', 'H48<C48')
  s.label('B66', 'Tolerance').input('C66', 0.000001, FMT.factor)
  book.name('Tolerance', s, 'C66')
  return book.build()
}
