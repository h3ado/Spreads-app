import type { BaseValueObject } from '@univerjs/engine-formula'
import { builtin, value } from './builtin'
import { broadcast, isError, number, toBoolean, toNumber } from './helpers'
import { gamma, logGamma } from './numeric'

/**
 * GAMMA and the density of T.DIST, corrected for precision.
 * Univer's gamma function is good to about nine significant digits, so GAMMA(2.5)
 * and T.DIST(8,3,FALSE) differ from Excel in the ninth digit. Both keep Univer's
 * argument checks and error values; only a numeric result is recomputed.
 */
export class Gamma extends builtin('GAMMA') {
  override calculate(input: BaseValueObject) {
    return broadcast([input], (cell) => {
      const result = value(super.calculate(cell))
      const x = toNumber(cell)
      return result.isNumber() && !isError(x) ? number(gamma(x)) : result
    })
  }
}

export class TDist extends builtin('T.DIST') {
  override calculate(x: BaseValueObject, degreesOfFreedom: BaseValueObject, cumulative: BaseValueObject) {
    return broadcast([x, degreesOfFreedom, cumulative], (xCell, dfCell, cumulativeCell) => {
      const result = value(super.calculate(xCell, dfCell, cumulativeCell))
      const t = toNumber(xCell)
      const df = toNumber(dfCell)
      const isCumulative = toBoolean(cumulativeCell)
      if (!result.isNumber() || isError(t) || isError(df) || isCumulative !== false) return result
      // Excel uses whole degrees of freedom.
      const v = Math.trunc(df)
      const logDensity = logGamma((v + 1) / 2) - logGamma(v / 2) - 0.5 * Math.log(v * Math.PI) - ((v + 1) / 2) * Math.log(1 + (t * t) / v)
      return number(Math.exp(logDensity))
    })
  }
}
