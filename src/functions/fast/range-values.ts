import type { ArrayValueObject, BaseValueObject } from '@univerjs/engine-formula'
import { normalizeTextForComparison, stripErrorMargin } from '@univerjs/engine-formula'
import { perArray } from './pass-cache'
import { numberFromText } from './criteria-text'

/**
 * A range array grouped by distinct cell value, built once per array per calculation.
 *
 * Every position (row-major) gets the id of its distinct value; `distinct[id]` is one value
 * object standing for all cells with that value (same type, raw value and number format,
 * so the stock criteria test answers the same for all of them). Positions of each distinct
 * value are kept in ascending order (`order[start[id]] … order[start[id + 1] - 1]`).
 *
 * The equality indexes (text and number keys → distinct ids) mirror the keys Univer's own
 * equality index uses for *IFS criteria (`getEqualityValueKeys`): text by its normalised
 * (case-folded) form; numbers, and text that reads as a number, by the number rounded the
 * way Univer compares numbers. They are only built when a criterion needs them.
 */
export interface RangeValues {
  rows: number
  columns: number
  size: number
  ids: Int32Array
  distinct: BaseValueObject[]
  start: Int32Array
  order: Int32Array
  textIndex?: Map<string, number[]>
  numberIndex?: Map<number, number[]>
  /** Criterion key → which distinct values meet it (filled by criteria.ts). */
  verdicts: Map<string, Verdict>
  /** Bytes held by `verdicts`, kept under VERDICT_BUDGET. */
  verdictBytes: number
}

export interface Verdict {
  /** Ascending ids of the distinct values that meet the criterion. */
  ids: Int32Array
  /** Whether distinct value `id` meets it. */
  has: (id: number) => boolean
  /** Number of positions that meet it. */
  count: number
  /** Ascending positions that meet it, when cheap to keep. */
  positions?: Int32Array
}

/**
 * Most bytes of verdicts and position lists kept per range per calculation. Many distinct
 * criteria against a column of many distinct values (5,000 keys over 200,000 rows) would
 * otherwise hold a lot; past the budget verdicts are still computed, just not kept.
 */
export const VERDICT_BUDGET = 64 * 1024 * 1024

const store = new WeakMap<object, RangeValues | null>()

export function rangeValues(array: ArrayValueObject): RangeValues | undefined {
  return perArray(store, array, () => build(array))
}

function build(array: ArrayValueObject): RangeValues | null {
  const rows = array.getRowCount()
  const columns = array.getColumnCount()
  const size = rows * columns
  const ids = new Int32Array(size)
  const distinct: BaseValueObject[] = []
  const counts: number[] = []
  const plainNumbers = new Map<number, number>()
  const keyed = new Map<string, number>()
  let nullId = -1
  let trueId = -1
  let falseId = -1
  let dateSystem: unknown
  const add = (value: BaseValueObject) => {
    distinct.push(value)
    counts.push(0)
    return distinct.length - 1
  }
  let p = 0
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < columns; c++, p++) {
      const value = array.get(r, c)
      if (!value) return null
      let id: number | undefined
      if (value.isNull()) {
        if (nullId < 0) nullId = add(value)
        id = nullId
      } else {
        if (dateSystem === undefined) dateSystem = value.getDateSystem()
        else if (value.getDateSystem() !== dateSystem) return null
        if (value.isNumber()) {
          const pattern = value.getPattern()
          const n = Number(value.getValue())
          if (!pattern) {
            id = plainNumbers.get(n)
            if (id === undefined) plainNumbers.set(n, (id = add(value)))
          } else {
            const key = `n${pattern}\u0000${n}`
            id = keyed.get(key)
            if (id === undefined) keyed.set(key, (id = add(value)))
          }
        } else if (value.isString()) {
          const key = `s${String(value.getValue())}`
          id = keyed.get(key)
          if (id === undefined) keyed.set(key, (id = add(value)))
        } else if (value.isBoolean()) {
          if (value.getValue()) {
            if (trueId < 0) trueId = add(value)
            id = trueId
          } else {
            if (falseId < 0) falseId = add(value)
            id = falseId
          }
        } else if (value.isError()) {
          const key = `e${String(value.getValue())}`
          id = keyed.get(key)
          if (id === undefined) keyed.set(key, (id = add(value)))
        } else {
          // Arrays inside arrays, lambdas… not a cell value: leave it to the stock function.
          return null
        }
      }
      ids[p] = id
      counts[id]++
    }
  }
  const start = new Int32Array(distinct.length + 1)
  for (let d = 0; d < distinct.length; d++) start[d + 1] = start[d] + counts[d]
  const fill = start.slice(0, distinct.length)
  const order = new Int32Array(size)
  for (let i = 0; i < size; i++) order[fill[ids[i]]++] = i
  return { rows, columns, size, ids, distinct, start, order, verdicts: new Map(), verdictBytes: 0 }
}

/** Distinct ids whose value is text equal (ignoring case) to `key` (already normalised). */
export function textCandidates(values: RangeValues, key: string): number[] {
  if (!values.textIndex) {
    const index = new Map<string, number[]>()
    values.distinct.forEach((value, id) => {
      if (!value.isString()) return
      const k = normalizeTextForComparison(String(value.getValue()))
      const list = index.get(k)
      if (list) list.push(id)
      else index.set(k, [id])
    })
    values.textIndex = index
  }
  return values.textIndex.get(key) ?? []
}

/** Distinct ids whose value is a number, or text that reads as a number, equal to `key` (already rounded). */
export function numberCandidates(values: RangeValues, key: number): number[] {
  if (!values.numberIndex) {
    const index = new Map<number, number[]>()
    const push = (k: number, id: number) => {
      const list = index.get(k)
      if (list) list.push(id)
      else index.set(k, [id])
    }
    values.distinct.forEach((value, id) => {
      if (value.isNumber()) {
        const n = Number(value.getValue())
        if (Number.isFinite(n)) push(stripErrorMargin(n), id)
      } else if (value.isString()) {
        const n = numberFromText(String(value.getValue()), value.getDateSystem())
        if (n !== null) push(stripErrorMargin(n), id)
      }
    })
    values.numberIndex = index
  }
  return values.numberIndex.get(key) ?? []
}

/** Ascending positions of the distinct values marked in `verdict`. */
export function positionsOf(values: RangeValues, verdict: Verdict): Int32Array {
  if (verdict.positions) return verdict.positions
  const { start, order } = values
  const { ids } = verdict
  if (ids.length === 1) return order.subarray(start[ids[0]], start[ids[0] + 1])
  const out = new Int32Array(verdict.count)
  let k = 0
  for (let i = 0; i < ids.length; i++) {
    const id = ids[i]
    out.set(order.subarray(start[id], start[id + 1]), k)
    k += start[id + 1] - start[id]
  }
  out.sort()
  if (values.verdictBytes + out.byteLength <= VERDICT_BUDGET) {
    values.verdictBytes += out.byteLength
    verdict.positions = out
  }
  return out
}
