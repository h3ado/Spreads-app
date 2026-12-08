import type { BaseValueObject } from '@univerjs/engine-formula'
import { builtin } from './builtin'
import { blank, broadcast, error, ErrorType, isError, text, toNumber } from './helpers'

/**
 * VALUETOTEXT, corrected: the result is always text.
 * Univer hands a number back as a number, so ISTEXT(VALUETOTEXT(12)) is FALSE and
 * the cell right-aligns. Format 0 (default) is concise; format 1 is strict, which
 * wraps text in quotes so the result can be pasted back into a formula.
 */
export class ValueToText extends builtin('VALUETOTEXT') {
  override calculate(input: BaseValueObject, format?: BaseValueObject) {
    return broadcast([input, format ?? blank()], (cell, mode) => {
      const strict = toNumber(mode)
      if (isError(strict)) return strict
      if (strict !== 0 && strict !== 1) return error(ErrorType.VALUE)
      if (cell.isNull()) return text('')
      // An error is described, not propagated: that is the point of converting it to text.
      if (cell.isError()) return text(String(cell.getValue()))
      if (cell.isBoolean()) return text(cell.getValue() ? 'TRUE' : 'FALSE')
      if (cell.isNumber()) return text(String(Number((cell.getValue() as number).toPrecision(15))))
      const raw = String(cell.getValue())
      return text(strict ? `"${raw.replaceAll('"', '""')}"` : raw)
    })
  }
}
