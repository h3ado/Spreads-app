import type { BaseValueObject } from '@univerjs/engine-formula'
import { builtin, value } from './builtin'
import { solveXirr } from './finance/returns'
import { cells, error, ErrorType, isError, number, omitted, scalar, toNumber } from './helpers'

/**
 * XIRR and XNPV, corrected for dates before the first one.
 * Excel: "If any number in dates precedes the starting date, XIRR [XNPV] returns the
 * #NUM! error value". Univer discounts such a flow backwards in time instead and
 * returns a number. The other dates may come in any order, as in Excel. Everything
 * else is Univer's.
 *
 * XIRR also takes a negative guess (above -100%), as Excel does: Univer 1.6.3 returns
 * #NUM! for any guess below 0, the usual way to reach a negative rate of return. Such a
 * call is checked by Univer with the default guess (so its errors stand) and then solved
 * from the given guess with XIRR.ROBUST's solver (src/functions/finance/solve.ts: the
 * root nearest the guess among Newton's and the bracketed ones).
 */
function precedesStart(dates: BaseValueObject): boolean {
  const values = cells(dates).flat()
  const first = values[0]
  if (!first?.isNumber()) return false
  const start = Math.floor(first.getValue() as number)
  return values.some((value) => value.isNumber() && Math.floor(value.getValue() as number) < start)
}

export class Xirr extends builtin('XIRR') {
  override calculate(...args: BaseValueObject[]) {
    if (args[1] && precedesStart(args[1])) return error(ErrorType.NUM)
    const guess = omitted(args[2]) ? 0.1 : toNumber(scalar(args[2]))
    if (isError(guess) || guess >= 0) return super.calculate(...args)
    if (guess <= -1) return error(ErrorType.NUM)
    // Let Univer check the arguments with a guess it accepts; then solve from the real one.
    const checked = value(super.calculate(args[0], args[1]))
    if (checked.isError()) {
      const type = checked.getValue()
      // A failure to converge from 0.1 says nothing about the given guess.
      if (type !== ErrorType.NUM) return checked
    }
    const values = cells(args[0]).flat()
    const dates = cells(args[1]).flat()
    if (values.length !== dates.length || values.some((v) => !v.isNumber()) || dates.some((d) => !d.isNumber())) return checked
    const flows = values.map((v) => v.getValue() as number)
    if (!flows.some((v) => v > 0) || !flows.some((v) => v < 0)) return error(ErrorType.NUM)
    const rate = solveXirr(flows, dates.map((d) => Math.floor(d.getValue() as number)), guess)
    return rate === null ? error(ErrorType.NUM) : number(rate)
  }
}

export class Xnpv extends builtin('XNPV') {
  override calculate(...args: BaseValueObject[]) {
    if (args[2] && precedesStart(args[2])) return error(ErrorType.NUM)
    return super.calculate(...args)
  }
}

/**
 * MIRR with a finance or reinvestment rate of -100%: Univer 1.6.3 returned NaN for the
 * finance rate (a cell value Excel cannot hold). Excel's formula divides by (1 + rate),
 * so both give #DIV/0!; any other non-finite result is #NUM!.
 */
export class Mirr extends builtin('MIRR') {
  override calculate(...args: BaseValueObject[]) {
    for (const rate of [args[1], args[2]]) {
      const n = rate === undefined ? Number.NaN : toNumber(scalar(rate))
      if (!isError(n) && n === -1) return error(ErrorType.DIV_BY_ZERO)
    }
    const result = value(super.calculate(...args))
    if (result.isNumber() && !Number.isFinite(result.getValue() as number)) return error(ErrorType.NUM)
    return result
  }
}
