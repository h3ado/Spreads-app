import type { BaseValueObject } from '@univerjs/engine-formula'
import { builtin } from './builtin'
import { cells, error, ErrorType } from './helpers'

/**
 * XIRR and XNPV, corrected for dates before the first one.
 * Excel: "If any number in dates precedes the starting date, XIRR [XNPV] returns the
 * #NUM! error value". Univer discounts such a flow backwards in time instead and
 * returns a number. The other dates may come in any order, as in Excel. Everything
 * else is Univer's.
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
    return super.calculate(...args)
  }
}

export class Xnpv extends builtin('XNPV') {
  override calculate(...args: BaseValueObject[]) {
    if (args[2] && precedesStart(args[2])) return error(ErrorType.NUM)
    return super.calculate(...args)
  }
}
