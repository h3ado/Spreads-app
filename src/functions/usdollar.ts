import type { BaseValueObject } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { broadcast, describe, error, ErrorType, FunctionType, isError, optionalNumber, text, toNumber } from './helpers'

/** Rounds half away from zero at `decimals` places (negative: left of the decimal point), as Excel's ROUND does. */
function roundHalfAwayFromZero(value: number, decimals: number): number {
  const factor = 10 ** decimals
  // The epsilon scaled to the value absorbs binary noise such as 1.005 * 100 = 100.49999999999999.
  const scaled = Math.abs(value) * factor
  const rounded = Math.round(scaled + scaled * Number.EPSILON) / factor
  return value < 0 ? -rounded : rounded
}

/** Formats like the number format $#,##0.00_);($#,##0.00). Exported for tests. */
export function formatUsDollar(value: number, decimals: number): string {
  const places = Math.max(0, decimals)
  const rounded = roundHalfAwayFromZero(value, decimals)
  const [whole, fraction] = Math.abs(rounded).toFixed(places).split('.')
  const body = `$${whole.replace(/\B(?=(\d{3})+(?!\d))/g, ',')}${fraction ? `.${fraction}` : ''}`
  return rounded < 0 ? `(${body})` : body
}

/** USDOLLAR(number, [decimals]): DOLLAR with the US currency format regardless of locale. */
export class UsDollar extends BaseFunction {
  override minParams = 1
  override maxParams = 2

  override calculate(value: BaseValueObject, decimals?: BaseValueObject): BaseValueObject {
    return broadcast(decimals ? [value, decimals] : [value], (cell, places) => {
      const amount = toNumber(cell)
      if (isError(amount)) return amount
      const digits = optionalNumber(places, 2)
      if (isError(digits)) return digits
      const whole = Math.trunc(digits)
      // Excel's limit on decimal places in a number format.
      if (whole > 127) return error(ErrorType.VALUE)
      return text(formatUsDollar(amount, whole))
    })
  }
}

export const usDollarDescription = describe(
  'USDOLLAR',
  FunctionType.Text,
  'Converts a number to text, using the US dollar currency format.',
  [
    ['number', 'A number, a reference to a cell containing a number, or a formula that evaluates to a number.', '1234.567'],
    ['decimals', 'Digits to the right of the decimal point (2 if omitted). Negative values round to the left of the decimal point.', '2', 'optional'],
  ],
)
