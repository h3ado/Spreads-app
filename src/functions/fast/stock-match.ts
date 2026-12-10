import type { BaseValueObject } from '@univerjs/engine-formula'
import { ArrayValueObject, NumberValueObject, StringValueObject } from '@univerjs/engine-formula'
import { builtin } from '../builtin'

/**
 * Univer's own criteria test (COUNTIF/SUMIF/…IFS), applied to a list of values.
 *
 * The *IFS functions decide whether a cell meets a criterion with two internal helpers,
 * `valueObjectCompare` and `filterSameValueObjectResult` (operators, wildcards, numbers
 * stored as text, blanks, dates, errors). They are not exported, but SUMIF's
 * `_handleSingleObject(range, criteria, sumRange)` runs exactly those two on
 * `range.toArrayValueObject()` and hands the resulting true/false mask to
 * `sumRange.toArrayValueObject().pick(mask)`. Calling it with a stand-in range that holds
 * our values and a stand-in sum range that records the mask gives the stock verdict for
 * every value in one call, with the stock code itself deciding.
 *
 * The fast functions call this on each *distinct* value of a range (a 200,000-row column
 * often has a handful), never on the rows, and cache the verdicts for the calculation.
 * The array built here has no position and no calculation cache, so the comparison runs
 * cell by cell, never through the engine's inverted index.
 *
 * Engine internals used: `Sumif.prototype._handleSingleObject` and the `pick` call it makes
 * (checked once by `stockMatchWorks`; if the check fails the fast functions stay off).
 */

type HandleSingle = (range: unknown, criteria: BaseValueObject, sumRange: unknown) => unknown

const sumifProto = builtin('SUMIF').prototype as unknown as { _handleSingleObject?: HandleSingle }

/** For each value, whether it meets `criterion` by Univer's rules. Null when the engine did not behave as expected. */
export function stockMatches(values: BaseValueObject[], criterion: BaseValueObject): boolean[] | null {
  const handle = sumifProto._handleSingleObject
  if (typeof handle !== 'function' || values.length === 0) return values.length === 0 ? [] : null
  const array = ArrayValueObject.create({
    calculateValueList: values.map((value) => [value]),
    rowCount: values.length,
    columnCount: 1,
    unitId: '',
    sheetId: '',
    row: -1,
    column: -1,
  })
  let mask: ArrayValueObject | undefined
  const range = { toArrayValueObject: () => array }
  const recorder = {
    getRowCount: () => values.length,
    getColumnCount: () => 1,
    pick(taken: ArrayValueObject) {
      mask = taken
      return { sum: () => NumberValueObject.create(0) }
    },
  }
  handle.call(sumifProto, range, criterion, { toArrayValueObject: () => recorder })
  if (!mask || mask.getRowCount() !== values.length) return null
  const out: boolean[] = new Array(values.length)
  for (let i = 0; i < values.length; i++) {
    const cell = mask.get(i, 0)
    // pick() keeps a row only for a boolean TRUE (errors and anything else are skipped).
    out[i] = !!cell && cell.isBoolean() && cell.getValue() === true
  }
  return out
}

let works: boolean | undefined

/** Whether the stock criteria test can be reached and gives known answers. */
export function stockMatchWorks(): boolean {
  if (works !== undefined) return works
  try {
    const result = stockMatches([NumberValueObject.create(5), NumberValueObject.create(2), StringValueObject.create('x')], StringValueObject.create('>3'))
    works = !!result && result.join() === 'true,false,false'
  } catch {
    works = false
  }
  if (!works) console.warn('[fast lookups] Univer\'s SUMIF internals are not as expected; using the stock *IFS functions.')
  return works
}
