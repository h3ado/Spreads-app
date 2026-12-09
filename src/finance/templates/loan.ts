/**
 * Loan amortisation: a level-payment loan with PMT, and its schedule with IPMT and
 * PPMT. The schedule has room for 30 years of monthly payments; periods past the
 * end of the loan show zero.
 */
import { FMT, type TemplateInfo, WorkbookBuilder } from './builder'

const MAX_PERIODS = 360
const FIRST = 15

export const loanInfo: TemplateInfo = {
  id: 'loan',
  title: 'Loan amortisation',
  description: 'Level-payment loan: payment from PMT, a schedule of interest (IPMT) and principal (PPMT), totals and checks.',
  checks: ['Loan!C12', 'Loan!C13'],
}

export function buildLoan() {
  const book = new WorkbookBuilder('Loan amortisation')
  const s = book.sheet('loan', 'Loan')
  s.width('A', 70).width('B', 110).width('C', 120).width('D', 110).width('E', 110).width('F', 110).width('G', 120)
  s.title('A1', 'Loan amortisation')
  s.note('A2', 'Blue cells are inputs. The schedule runs to 30 years of monthly payments; rows past the last payment are zero.')

  s.label('A4', 'Inputs', true)
  s.label('B4', 'Loan amount').input('C4', 250_000, FMT.money0)
  s.label('B5', 'Annual interest rate').input('C5', 0.065, FMT.percent)
  s.label('B6', 'Term (years)').input('C6', 10, FMT.integer)
  s.label('B7', 'Payments per year').input('C7', 12, FMT.integer)
  s.label('B8', 'First payment date').input('C8', 46_054, FMT.date)
  s.label('B9', 'Check tolerance').input('C9', 0.005, FMT.factor)
  book.name('LoanAmount', s, 'C4').name('AnnualRate', s, 'C5').name('TermYears', s, 'C6').name('PaymentsPerYear', s, 'C7').name('FirstPayment', s, 'C8').name('Tolerance', s, 'C9')

  s.label('E4', 'Results', true)
  s.label('E5', 'Rate per period').formula('G5', 'AnnualRate/PaymentsPerYear', FMT.factor)
  s.label('E6', 'Number of payments').formula('G6', 'TermYears*PaymentsPerYear', FMT.integer)
  s.label('E7', 'Payment per period').formula('G7', '-PMT(PeriodRate,PaymentCount,LoanAmount)', FMT.currency, true)
  s.label('E8', 'Total interest').formula('G8', `SUM(D${FIRST}:D${FIRST + MAX_PERIODS - 1})`, FMT.currency)
  s.label('E9', 'Total paid').formula('G9', 'LoanAmount+G8', FMT.currency)
  book.name('PeriodRate', s, 'G5').name('PaymentCount', s, 'G6').name('Payment', s, 'G7')

  s.label('B11', 'Checks', true)
  s.label('B12', 'Principal repaid').check('C12', `ABS(SUM(E${FIRST}:E${FIRST + MAX_PERIODS - 1})-LoanAmount)<Tolerance`)
  s.label('B13', 'Ends at zero').check('C13', `ABS(INDEX(F${FIRST}:F${FIRST + MAX_PERIODS - 1},PaymentCount))<Tolerance`)

  const headers = ['Period', 'Date', 'Opening', 'Interest', 'Principal', 'Closing', 'Payment']
  headers.forEach((text, i) => s.header(`${String.fromCharCode(65 + i)}${FIRST - 1}`, text))
  for (let r = FIRST; r < FIRST + MAX_PERIODS; r++) {
    const live = `A${r}<=PaymentCount`
    s.formula(`A${r}`, r === FIRST ? '1' : `A${r - 1}+1`, FMT.integer)
    s.formula(`B${r}`, `IF(${live},EDATE(FirstPayment,(A${r}-1)*12/PaymentsPerYear),"")`, FMT.date)
    s.formula(`C${r}`, r === FIRST ? `IF(${live},LoanAmount,0)` : `F${r - 1}`, FMT.money)
    s.formula(`D${r}`, `IF(${live},-IPMT(PeriodRate,A${r},PaymentCount,LoanAmount),0)`, FMT.money)
    s.formula(`E${r}`, `IF(${live},-PPMT(PeriodRate,A${r},PaymentCount,LoanAmount),0)`, FMT.money)
    s.formula(`F${r}`, `C${r}-E${r}`, FMT.money)
    s.formula(`G${r}`, `D${r}+E${r}`, FMT.money)
  }
  s.freeze(FIRST - 1, 0)
  return book.build()
}
