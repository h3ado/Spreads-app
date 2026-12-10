import type { BaseValueObject } from '@univerjs/engine-formula'
import type { RangeValues, Verdict } from './range-values'
import { ArrayValueObject, ErrorType, ErrorValueObject, NumberValueObject } from '@univerjs/engine-formula'
import { perArray } from './pass-cache'
import { positionsOf } from './range-values'

/**
 * Intersecting the matches of several criteria and aggregating the matched cells of the
 * target range, with the stock aggregates' rules (ArrayValueObject.sum/count/max/min over
 * `pick(mask)`): the matched cells are visited in row-major order, text, logical values and
 * blanks are skipped, and the first error among them is the result.
 */

export interface Pair {
  values: RangeValues
  verdict: Verdict
}

const NONE = new Int32Array(0)

/** Ascending positions that meet every criterion. Starts from the criterion with the fewest matches. */
export function matchedPositions(pairs: Pair[]): Int32Array {
  let driver = pairs[0]
  for (const pair of pairs) if (pair.verdict.count < driver.verdict.count) driver = pair
  if (driver.verdict.count === 0) return NONE
  const others = pairs.filter((pair) => pair !== driver)
  const { size } = driver.values
  const allOthers = (p: number) => {
    for (const { values, verdict } of others) if (!verdict.has(values.ids[p])) return false
    return true
  }
  if (driver.verdict.ids.length === 1 || driver.verdict.count * 4 <= size) {
    const list = positionsOf(driver.values, driver.verdict)
    if (others.length === 0) return list
    const out = new Int32Array(list.length)
    let k = 0
    for (let i = 0; i < list.length; i++) if (allOthers(list[i])) out[k++] = list[i]
    return out.subarray(0, k)
  }
  // The driver matches most of the range: one pass over it beats gathering and sorting its lists.
  const { has } = driver.verdict
  const ids = driver.values.ids
  const out = new Int32Array(driver.verdict.count)
  let k = 0
  for (let p = 0; p < size; p++) if (has(ids[p]) && allOthers(p)) out[k++] = p
  return out.subarray(0, k)
}

/** The target range's cells as numbers, for summing without a value object per cell. */
interface Numbers {
  /** 1 number, 2 error, 0 anything else (skipped by SUM/COUNT). */
  kind: Uint8Array
  value: Float64Array
}

const numbersStore = new WeakMap<object, Numbers | null>()

function numbersOf(target: ArrayValueObject): Numbers | undefined {
  return perArray(numbersStore, target, () => {
    const rows = target.getRowCount()
    const columns = target.getColumnCount()
    const kind = new Uint8Array(rows * columns)
    const value = new Float64Array(rows * columns)
    let p = 0
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < columns; c++, p++) {
        const cell = target.get(r, c)
        if (!cell) return null
        if (cell.isError()) kind[p] = 2
        else if (cell.isNumber()) {
          kind[p] = 1
          value[p] = Number(cell.getValue())
        }
      }
    }
    return { kind, value }
  })
}

const at = (target: ArrayValueObject, p: number): BaseValueObject => {
  const columns = target.getColumnCount()
  return target.get(Math.floor(p / columns), p % columns) as BaseValueObject
}

/** SUM of the matched cells, as `pick(mask).sum()` gives it; undefined if the target could not be read. */
export function sumAt(target: ArrayValueObject, positions: Int32Array): BaseValueObject | undefined {
  const numbers = numbersOf(target)
  if (!numbers) return undefined
  const { kind, value } = numbers
  let total = 0
  let overflow = false
  for (let i = 0; i < positions.length; i++) {
    const p = positions[i]
    const k = kind[p]
    if (k === 2) return at(target, p)
    if (k === 1 && !overflow) {
      total += value[p]
      if (!Number.isFinite(total)) overflow = true
    }
  }
  return overflow ? ErrorValueObject.create(ErrorType.NUM) : NumberValueObject.create(total)
}

/** Number of numeric cells among the matched ones (`pick(mask).count()`). */
export function countNumbersAt(target: ArrayValueObject, positions: Int32Array): number | undefined {
  const numbers = numbersOf(target)
  if (!numbers) return undefined
  let count = 0
  for (let i = 0; i < positions.length; i++) if (numbers.kind[positions[i]] === 1) count++
  return count
}

/** The matched cells as the one-row array `pick(mask)` makes, for the stock max()/min(). */
export function pickedAt(target: ArrayValueObject, positions: Int32Array): ArrayValueObject {
  const row: BaseValueObject[] = new Array(positions.length)
  for (let i = 0; i < positions.length; i++) row[i] = at(target, positions[i])
  return ArrayValueObject.create({ calculateValueList: [row], rowCount: 1, columnCount: row.length, unitId: '', sheetId: '', row: -1, column: -1 })
}

export type Aggregate = 'SUMIFS' | 'COUNTIFS' | 'AVERAGEIFS' | 'MAXIFS' | 'MINIFS'

/** The stock result of an *IFS aggregate over the matched cells; undefined when it cannot be computed here. */
export function aggregate(kind: Aggregate, target: ArrayValueObject | undefined, positions: Int32Array): BaseValueObject | undefined {
  if (kind === 'COUNTIFS') return NumberValueObject.create(positions.length)
  if (!target) return undefined
  switch (kind) {
    case 'SUMIFS':
      return sumAt(target, positions)
    case 'AVERAGEIFS': {
      const sum = sumAt(target, positions)
      const count = countNumbersAt(target, positions)
      if (!sum || count === undefined) return undefined
      return sum.divided(NumberValueObject.create(count))
    }
    case 'MAXIFS':
      return positions.length === 0 ? NumberValueObject.create(0) : pickedAt(target, positions).max()
    case 'MINIFS':
      return positions.length === 0 ? NumberValueObject.create(0) : pickedAt(target, positions).min()
  }
}
