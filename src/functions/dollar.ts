import type { BaseValueObject } from '@univerjs/engine-formula'
import { builtin, mapResult } from './builtin'
import { text } from './helpers'

/**
 * DOLLAR, corrected: no trailing space after a positive amount.
 * Univer formats with $#,##0.00_);($#,##0.00) and renders the `_)` padding as a
 * space, so DOLLAR(5) is "$5.00 " (seven characters). Excel returns "$5.00".
 */
export class Dollar extends builtin('DOLLAR') {
  override calculate(...args: BaseValueObject[]) {
    return mapResult(super.calculate(...args), (cell) => (cell.isString() ? text(String(cell.getValue()).replace(/ $/, '')) : cell))
  }
}
