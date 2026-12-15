import type { BaseValueObject, ErrorValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { broadcast, error, ErrorType, isError, number, omitted, toNumber } from '../helpers'
import { flatten, readDate, readNumber, readOptional } from './args'
import { datedFlows, robustXirr } from './solve'

/**
 * Return and payback helpers (not Excel functions):
 *
 *   CAGR(begin_value, end_value, years) = (end/begin)^(1/years) - 1. begin must be > 0,
 *     end >= 0 and years > 0 (#NUM!). Same as RRI(years, begin, end).
 *   CAGR.RANGE(values, [dates]): CAGR from the first to the last number in values (blanks and
 *     text skipped). Without dates each value is one period apart (n values = n - 1 years);
 *     with dates the years are (last date - first date) / 365, as XIRR counts them. Dates must
 *     be the same size as values and the last date after the first (#NUM!).
 *   XIRR.ROBUST(values, dates, [guess]): XIRR that does not give up when Newton's method does.
 *     Same checks as XIRR (same size, a positive and a negative flow, no date before the first:
 *     #NUM!; text #VALUE!; dates truncated; pairs where both cells are blank are skipped). The
 *     candidates are the root Newton's method reaches from the guess (default 0.1; XIRR's answer)
 *     and every sign change of XNPV for rates from -99.999998% to about 2,200,000%, solved with
 *     Brent's method; the root NEAREST THE GUESS is returned. With one root that equals XIRR
 *     wherever XIRR converges; flows that change sign more than once can have several, and the
 *     guess picks. #NUM! when there is none.
 *   PAYBACK(cashflows, [discount_rate]): periods until the cumulative (discounted) cash flow
 *     first reaches zero, interpolated within the period: cashflows[0] is at time 0 (usually the
 *     investment), cashflows[t] at the end of period t. Blank cells are 0. #N/A if it never does;
 *     0 when the first flow is not negative.
 *   DISCOUNTED.PAYBACK(cashflows, discount_rate): PAYBACK with each flow divided by (1+rate)^t.
 *   WACC(equity_value, debt_value, cost_of_equity, cost_of_debt, tax_rate)
 *     = E/(E+D)*Re + D/(E+D)*Rd*(1 - tax). Negative values: #NUM!; E + D = 0: #DIV/0!.
 *   CAPM(risk_free, beta, market_risk_premium) = rf + beta * mrp.
 */

export function cagr(begin: number, end: number, years: number): number | null {
  if (!(begin > 0 && end >= 0 && years > 0)) return null
  return (end / begin) ** (1 / years) - 1
}

/** Periods to payback, or null when the cumulative flow never reaches zero. */
export function payback(flows: number[], rate = 0): number | null {
  let cumulative = 0
  for (let t = 0; t < flows.length; t++) {
    const flow = flows[t] / (1 + rate) ** t
    const before = cumulative
    cumulative += flow
    if (t === 0) {
      if (cumulative >= 0) return 0
      continue
    }
    if (cumulative >= 0 && before < 0) return t - 1 + -before / flow
  }
  return null
}

export function wacc(equity: number, debt: number, costOfEquity: number, costOfDebt: number, tax: number): number {
  const total = equity + debt
  return (equity / total) * costOfEquity + (debt / total) * costOfDebt * (1 - tax)
}

// ---------------------------------------------------------------------------

/** Values and dates of dated cash flows, checked as XIRR checks them. */
function readDatedFlows(valuesArg: FunctionVariantType, datesArg: FunctionVariantType): { values: number[], dates: number[] } | ErrorValueObject {
  const valueCells = flatten(valuesArg)
  const dateCells = flatten(datesArg)
  if (valueCells.length !== dateCells.length) return error(ErrorType.NUM)
  const values: number[] = []
  const dates: number[] = []
  for (let i = 0; i < valueCells.length; i++) {
    const v = valueCells[i]
    const d = dateCells[i]
    if (v.isError()) return v as ErrorValueObject
    if (d.isError()) return d as ErrorValueObject
    if (v.isNull() && d.isNull()) continue
    if (!v.isNumber() || d.isNull()) return error(ErrorType.VALUE)
    const date = readDate(d)
    if (isError(date)) return date
    values.push(v.getValue() as number)
    dates.push(date)
  }
  if (values.length < 2) return error(ErrorType.NUM)
  if (dates.some((d) => d < dates[0])) return error(ErrorType.NUM)
  if (!values.some((v) => v > 0) || !values.some((v) => v < 0)) return error(ErrorType.NUM)
  return { values, dates }
}

export class XirrRobust extends BaseFunction {
  override minParams = 2
  override maxParams = 3
  override calculate(values: BaseValueObject, dates: BaseValueObject, guess?: BaseValueObject) {
    const flows = readDatedFlows(values, dates)
    if (isError(flows)) return flows
    const start = readOptional(guess, 0.1)
    if (isError(start)) return start
    if (start <= -1) return error(ErrorType.NUM)
    const rate = robustXirr(datedFlows(flows.values, flows.dates), start)
    return rate === null ? error(ErrorType.NUM) : number(rate)
  }
}

/** Solve XIRR from a guess with Newton and, failing that, the nearest bracketed root (used by the XIRR correction). */
export function solveXirr(values: number[], dates: number[], guess: number): number | null {
  return robustXirr(datedFlows(values, dates), guess)
}

export class Cagr extends BaseFunction {
  override minParams = 3
  override maxParams = 3
  override calculate(begin: BaseValueObject, end: BaseValueObject, years: BaseValueObject) {
    return broadcast([begin, end, years], (b, e, y) => {
      const nums = [toNumber(b), toNumber(e), toNumber(y)]
      const bad = nums.find(isError)
      if (bad) return bad as ErrorValueObject
      const result = cagr(...(nums as [number, number, number]))
      return result === null ? error(ErrorType.NUM) : number(result)
    })
  }
}

export class CagrRange extends BaseFunction {
  override minParams = 1
  override maxParams = 2
  override calculate(valuesArg: BaseValueObject, datesArg?: BaseValueObject) {
    const cells = flatten(valuesArg)
    const dateCells = omitted(datesArg) ? null : flatten(datesArg!)
    if (dateCells && dateCells.length !== cells.length) return error(ErrorType.NUM)
    const points: Array<{ value: number, index: number }> = []
    for (let i = 0; i < cells.length; i++) {
      const cell = cells[i]
      if (cell.isError()) return cell
      if (cell.isNumber()) points.push({ value: cell.getValue() as number, index: i })
    }
    if (points.length < 2) return error(ErrorType.NUM)
    const first = points[0]
    const last = points[points.length - 1]
    let years: number
    if (dateCells) {
      const d0 = readDate(dateCells[first.index])
      const d1 = readDate(dateCells[last.index])
      if (isError(d0)) return d0
      if (isError(d1)) return d1
      years = (d1 - d0) / 365
    } else {
      years = points.length - 1
    }
    const result = cagr(first.value, last.value, years)
    return result === null ? error(ErrorType.NUM) : number(result)
  }
}

function readFlows(arg: BaseValueObject): number[] | ErrorValueObject {
  const out: number[] = []
  for (const cell of flatten(arg)) {
    if (cell.isError()) return cell as ErrorValueObject
    if (cell.isNull()) out.push(0)
    else if (cell.isNumber()) out.push(cell.getValue() as number)
    else return error(ErrorType.VALUE)
  }
  return out
}

function paybackResult(flowsArg: BaseValueObject, rateArg: BaseValueObject | undefined, required: boolean): BaseValueObject {
  const flows = readFlows(flowsArg)
  if (isError(flows)) return flows
  const rate = required ? readNumber(rateArg) : readOptional(rateArg, 0)
  if (isError(rate)) return rate
  if (rate <= -1) return error(ErrorType.NUM)
  const periods = payback(flows, rate)
  return periods === null ? error(ErrorType.NA) : number(periods)
}

export class Payback extends BaseFunction {
  override minParams = 1
  override maxParams = 2
  override calculate(flows: BaseValueObject, rate?: BaseValueObject) {
    return paybackResult(flows, rate, false)
  }
}

export class DiscountedPayback extends BaseFunction {
  override minParams = 2
  override maxParams = 2
  override calculate(flows: BaseValueObject, rate: BaseValueObject) {
    return paybackResult(flows, rate, true)
  }
}

export class Wacc extends BaseFunction {
  override minParams = 5
  override maxParams = 5
  override calculate(...args: BaseValueObject[]) {
    return broadcast(args, (...values) => {
      const nums = values.map(toNumber)
      const bad = nums.find(isError)
      if (bad) return bad as ErrorValueObject
      const [equity, debt, re, rd, tax] = nums as number[]
      if (equity < 0 || debt < 0) return error(ErrorType.NUM)
      if (equity + debt === 0) return error(ErrorType.DIV_BY_ZERO)
      return number(wacc(equity, debt, re, rd, tax))
    })
  }
}

export class Capm extends BaseFunction {
  override minParams = 3
  override maxParams = 3
  override calculate(...args: BaseValueObject[]) {
    return broadcast(args, (...values) => {
      const nums = values.map(toNumber)
      const bad = nums.find(isError)
      if (bad) return bad as ErrorValueObject
      const [rf, beta, mrp] = nums as number[]
      return number(rf + beta * mrp)
    })
  }
}
