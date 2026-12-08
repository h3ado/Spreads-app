import type { BaseValueObject } from '@univerjs/engine-formula'
import { builtin } from './builtin'
import { isError, number, omitted, scalar, toNumber } from './helpers'

/**
 * DB, corrected for the extra final period.
 * When the first year is partial (`month` under 12), an asset with a life of n
 * years depreciates over n + 1 periods, the last one covering the remaining
 * months: Microsoft's own example ends with DB(1000000,100000,6,7,7) = 15,845.10.
 * Univer rejects any period beyond the life with #NUM!. Everything else is Univer's.
 */

/** Depreciation in period `life + 1`. Exported for tests. */
export function finalPartialPeriod(cost: number, salvage: number, life: number, month: number): number {
  // Excel rounds the rate to three decimals.
  const rate = Math.round((1 - (salvage / cost) ** (1 / life)) * 1000) / 1000
  let total = (cost * rate * month) / 12
  for (let period = 2; period <= life; period++) total += (cost - total) * rate
  return ((cost - total) * rate * (12 - month)) / 12
}

export class Db extends builtin('DB') {
  override calculate(...args: BaseValueObject[]) {
    const [cost, salvage, life, period] = args.slice(0, 4).map((arg) => toNumber(scalar(arg)))
    const month = omitted(args[4]) ? 12 : toNumber(scalar(args[4]))
    const simple = args.every((arg) => !arg.isArray()) && ![cost, salvage, life, period, month].some(isError)
    if (simple) {
      const [c, s, l, p, m] = [cost, salvage, life, period, month] as number[]
      const months = Math.trunc(m)
      if (c > 0 && s >= 0 && Number.isInteger(l) && l > 0 && p === l + 1 && months >= 1 && months < 12) {
        return number(finalPartialPeriod(c, s, l, months))
      }
    }
    return super.calculate(...args)
  }
}
