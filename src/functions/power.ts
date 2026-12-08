import type { BaseValueObject } from '@univerjs/engine-formula'
import { builtin, value } from './builtin'
import { broadcast, isError, number, toNumber } from './helpers'

/**
 * POWER and the ^ operator, corrected for odd roots of negative numbers.
 * Excel evaluates (-8)^(1/3) as -2: when the exponent is the reciprocal of an odd
 * whole number, the real root exists and Excel returns it. Univer returns #NUM!
 * for every fractional power of a negative number. (The operator calls this function.)
 */
export class Power extends builtin('POWER') {
  override calculate(base: BaseValueObject, exponent: BaseValueObject) {
    return broadcast([base, exponent], (b, e) => {
      const x = toNumber(b)
      const y = toNumber(e)
      if (!isError(x) && !isError(y) && x < 0 && y !== 0 && !Number.isInteger(y)) {
        const root = 1 / y
        const nearest = Math.round(root)
        // 1/3 is not exact in binary, so "is the reciprocal an odd integer" needs a tolerance.
        if (Math.abs(root - nearest) < 1e-9 * Math.abs(nearest) && Math.abs(nearest) % 2 === 1) return number(-((-x) ** y))
      }
      return value(super.calculate(b, e))
    })
  }
}
