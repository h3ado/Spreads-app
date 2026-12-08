import type { ArrayValueObject, BaseValueObject } from '@univerjs/engine-formula'
import { builtin } from './builtin'

/**
 * AVERAGE, corrected: an error inside a range must come back as that error.
 * Univer returns #VALUE! for =AVERAGE(A1:A5) when A3 holds #DIV/0!; Excel returns #DIV/0!.
 * (Errors passed as direct arguments were already right.)
 */
export class Average extends builtin('AVERAGE') {
  override calculate(...args: BaseValueObject[]) {
    for (const arg of args) {
      if (!arg.isArray()) continue
      let found: BaseValueObject | null = null
      ;(arg as ArrayValueObject).iterator((cell) => {
        if (!cell?.isError()) return true
        found = cell
        return false
      })
      if (found) return found
    }
    return super.calculate(...args)
  }
}
