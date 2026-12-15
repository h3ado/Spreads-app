/**
 * The LBO's debt block, behind a seam: `buildLbo(api, options, { debtBlock })` takes any function
 * of this shape, so the LBO can switch to the shared debt schedules (src/finance/blocks/debt.ts,
 * `buildDebtSchedule`) by passing an adapter instead of `simpleDebtBlock`, without touching the
 * rest of the LBO.
 *
 * The block is pure: it returns row definitions (./valuation-kit.ts `RowDef`) whose formulas read
 * the LBO through `refs` (sources amounts, cash flow available, minimum cash, periods a year) and
 * each other by row key; the LBO places the rows and reads the block's totals by the keys in
 * `DebtBlock.keys`.
 *
 * `simpleDebtBlock`: per tranche, opening balance, mandatory amortisation (% of the original
 * amount a year, capped at the balance), an optional cash sweep (a share of the cash left after
 * mandatory repayments and the minimum cash, applied to the tranches in order), closing balance and
 * interest on the opening balance (no circular reference). Then repayments, closing cash, debt
 * outstanding and interest, all tranches.
 */
import { F, I, MONEY, PCT, PCT2, MULT, type RowDef, type Spec } from './valuation-kit'

export interface TrancheOptions {
  name: string
  /** Amount at close as a multiple of entry (LTM) EBITDA. */
  multiple: number
  /** Interest rate a year (on the opening balance). */
  rate: number
  /** Mandatory amortisation a year, % of the original amount. */
  amortisation: number
  /** Cash sweep: share of the cash left after mandatory repayments and minimum cash (0 = none). */
  sweep: number
}

/**
 * What the block reads from the LBO. A1 references are written into its formulas as given; they are
 * functions because the rows are placed after the block is made (call them inside `cell`/`value`).
 */
export interface DebtBlockContext {
  tranches: TrancheOptions[]
  /** Index of the base (closing) period and of the forecast periods, into the timeline's periods. */
  base: number
  forecast: number[]
  refs: {
    /** Relative A1 of a row of the block (or of the LBO) in period p: `D40`. */
    at(key: string, p: number): string
    /** Absolute A1 of a scalar row (the value column): `$B$12`. */
    value(key: string): string
    /** Absolute A1 of the tranche's amount at close (the sources line). */
    amount(i: number): string
    /** Relative A1 of the cash flow available for debt repayment in period p (after interest and tax). */
    cashFlow(p: number): string
    /** Absolute A1 of the cash put on the balance sheet at close, kept as the minimum. */
    minimumCash(): string
    /** Absolute A1 of the number of periods in a year (annual rates are divided by it). */
    perYear(): string
  }
}

export interface DebtBlock {
  /** Assumption rows (scalars in the value column), one group per tranche. */
  inputs: RowDef[]
  /** Period rows: the schedule. */
  schedule: RowDef[]
  /** Row keys the LBO reads. */
  keys: {
    /** Input row of a tranche's multiple of EBITDA (scalar). */
    multiple(i: number): string
    /** A tranche's closing balance (base period = amount at close). */
    closing(i: number): string
    /** Interest of all tranches in a period (positive). */
    interest: string
    /** Debt outstanding, all tranches, at period end (base period too). */
    debt: string
    /** Cash at period end (base period = cash at close). */
    cash: string
    /** Debt repaid in the period (negative). */
    repayment: string
  }
}

export type DebtBlockBuilder = (context: DebtBlockContext) => DebtBlock

export const simpleDebtBlock: DebtBlockBuilder = ({ tranches, base, refs }) => {
  const { at, value } = refs
  const fc = (make: (p: number) => Spec) => (p: number) => (p > base ? make(p) : null)
  const bf = (b: () => Spec, make: (p: number) => Spec) => (p: number) => (p === base ? b() : p > base ? make(p) : null)
  const k = (i: number, what: string) => `debt${i}${what}`
  const inputs: RowDef[] = []
  tranches.forEach((t, i) => {
    inputs.push({ key: k(i, 'Multiple'), label: `${t.name}: amount, × entry EBITDA`, format: MULT, value: I(t.multiple) })
    inputs.push({ key: k(i, 'Rate'), label: `${t.name}: interest rate a year`, format: PCT2, value: I(t.rate) })
    inputs.push({ key: k(i, 'Amortisation'), label: `${t.name}: mandatory amortisation a year (% of the original amount)`, format: PCT, value: I(t.amortisation) })
    inputs.push({ key: k(i, 'SweepShare'), label: `${t.name}: cash sweep (% of the cash available)`, format: PCT, value: I(t.sweep) })
  })

  const schedule: RowDef[] = []
  schedule.push({ label: 'Cash available for repayment', bold: true })
  schedule.push({ key: 'debtCashOpening', label: 'Opening cash', format: MONEY, cell: fc((p) => F(at('debtCash', p - 1))) })
  schedule.push({ key: 'debtCashFlow', label: 'Cash flow available for debt repayment', format: MONEY, cell: fc((p) => F(refs.cashFlow(p))) })
  schedule.push({ key: 'debtMandatory', label: 'Mandatory repayments, all tranches', format: MONEY, cell: fc((p) => F(tranches.map((_, i) => at(k(i, 'Mandatory'), p)).join('+'))) })
  schedule.push({ key: 'debtMinimum', label: 'Minimum cash kept', format: MONEY, cell: fc(() => F(`-${refs.minimumCash()}`)) })
  schedule.push({ key: 'debtPool', label: 'Cash available for the sweep', format: MONEY, cell: fc((p) => F(`MAX(0,${at('debtCashOpening', p)}+${at('debtCashFlow', p)}+${at('debtMandatory', p)}+${at('debtMinimum', p)})`)) })
  tranches.forEach((t, i) => {
    schedule.push({ label: t.name, bold: true })
    schedule.push({ key: k(i, 'Opening'), label: `${t.name}: opening balance`, format: MONEY, cell: fc((p) => F(at(k(i, 'Closing'), p - 1))) })
    schedule.push({ key: k(i, 'Mandatory'), label: `${t.name}: mandatory repayment`, format: MONEY, cell: fc((p) => F(`-MIN(${at(k(i, 'Opening'), p)},${refs.amount(i)}*${value(k(i, 'Amortisation'))}/${refs.perYear()})`)) })
    // The sweep takes what the tranches before it left of the pool (their sweeps are negative).
    const left = (p: number) => [at('debtPool', p), ...tranches.slice(0, i).map((_, j) => at(k(j, 'Sweep'), p))].join('+')
    schedule.push({ key: k(i, 'Sweep'), label: `${t.name}: cash sweep`, format: MONEY, cell: fc((p) => F(`-MIN(${at(k(i, 'Opening'), p)}+${at(k(i, 'Mandatory'), p)},MAX(0,${left(p)})*${value(k(i, 'SweepShare'))})`)) })
    schedule.push({ key: k(i, 'Closing'), label: `${t.name}: closing balance`, format: MONEY, bold: true, cell: bf(() => F(refs.amount(i)), (p) => F(`${at(k(i, 'Opening'), p)}+${at(k(i, 'Mandatory'), p)}+${at(k(i, 'Sweep'), p)}`)) })
    schedule.push({ key: k(i, 'Interest'), label: `${t.name}: interest (on the opening balance)`, format: MONEY, cell: fc((p) => F(`${at(k(i, 'Opening'), p)}*${value(k(i, 'Rate'))}/${refs.perYear()}`)) })
  })
  schedule.push({ label: 'All tranches', bold: true })
  schedule.push({ key: 'debtRepayment', label: 'Debt repaid in the period', format: MONEY, cell: fc((p) => F(tranches.flatMap((_, i) => [at(k(i, 'Mandatory'), p), at(k(i, 'Sweep'), p)]).join('+'))) })
  schedule.push({ key: 'debtCash', label: 'Closing cash', format: MONEY, bold: true, cell: bf(() => F(refs.minimumCash()), (p) => F(`${at('debtCashOpening', p)}+${at('debtCashFlow', p)}+${at('debtRepayment', p)}`)) })
  schedule.push({ key: 'debtOutstanding', label: 'Debt outstanding, all tranches', format: MONEY, bold: true, cell: bf(() => F(tranches.map((_, i) => at(k(i, 'Closing'), base)).join('+')), (p) => F(tranches.map((_, i) => at(k(i, 'Closing'), p)).join('+'))) })
  schedule.push({ key: 'debtInterest', label: 'Interest, all tranches', format: MONEY, cell: fc((p) => F(tranches.map((_, i) => at(k(i, 'Interest'), p)).join('+'))) })

  return {
    inputs,
    schedule,
    keys: {
      multiple: (i) => k(i, 'Multiple'),
      closing: (i) => k(i, 'Closing'),
      interest: 'debtInterest',
      debt: 'debtOutstanding',
      cash: 'debtCash',
      repayment: 'debtRepayment',
    },
  }
}
