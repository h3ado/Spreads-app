import type { ArrayValueObject, BaseValueObject } from '@univerjs/engine-formula'
import { normalizeTextForComparison, stripErrorMargin } from '@univerjs/engine-formula'
import { fastStats, perArray, worthIndexing } from './pass-cache'

/**
 * Exact-match index of a one-row or one-column lookup array: value → ascending positions,
 * built once per array per calculation (see pass-cache.ts for why that is always fresh).
 *
 * Keys group values that *may* be equal under the lookup functions' exact comparisons:
 * numbers by Univer's rounded form (`stripErrorMargin`, which its `equals` compares), text by
 * its case-folded form (`normalizeTextForComparison`, which text `=` compares), logical values
 * by value. Blank cells are not indexed (callers leave lookups that can match a blank to the
 * stock code). A key only narrows the search: the caller confirms each candidate with the
 * stock comparison of the function at hand, in order, so the first (or last) confirmed
 * position is the one the stock linear search would stop at.
 */
interface LookupIndex {
  columns: number
  numbers: Map<number, number[]>
  texts: Map<string, number[]>
  trues: number[]
  falses: number[]
}

const store = new WeakMap<object, LookupIndex | null>()

function build(array: ArrayValueObject): LookupIndex | null {
  const rows = array.getRowCount()
  const columns = array.getColumnCount()
  const index: LookupIndex = { columns, numbers: new Map(), texts: new Map(), trues: [], falses: [] }
  const push = <K>(map: Map<K, number[]>, key: K, p: number) => {
    const list = map.get(key)
    if (list) list.push(p)
    else map.set(key, [p])
  }
  let p = 0
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < columns; c++, p++) {
      const value = array.get(r, c)
      if (!value || value.isNull() || value.isError()) continue
      if (value.isNumber()) {
        const n = Number(value.getValue())
        if (Number.isFinite(n)) push(index.numbers, stripErrorMargin(n), p)
      } else if (value.isString()) push(index.texts, normalizeTextForComparison(String(value.getValue())), p)
      else if (value.isBoolean()) (value.getValue() ? index.trues : index.falses).push(p)
    }
  }
  return index
}

function candidates(index: LookupIndex, value: BaseValueObject): number[] | undefined {
  if (value.isNumber()) {
    const n = Number(value.getValue())
    return Number.isFinite(n) ? (index.numbers.get(stripErrorMargin(n)) ?? []) : undefined
  }
  if (value.isString()) return index.texts.get(normalizeTextForComparison(String(value.getValue()))) ?? []
  if (value.isBoolean()) return value.getValue() ? index.trues : index.falses
  return undefined
}

export interface Position {
  row: number
  column: number
}

/**
 * The first (or last) position of `array` whose cell `accept`s, looked up through the index:
 * a position, null when there is none, or undefined when the index cannot answer (the
 * caller then runs the stock search).
 */
export function findExact(array: BaseValueObject, value: BaseValueObject, accept: (cell: BaseValueObject) => boolean, last = false): Position | null | undefined {
  if (!array.isArray()) return undefined
  const lookup = array as ArrayValueObject
  if (lookup.getRowCount() !== 1 && lookup.getColumnCount() !== 1) return undefined
  if (!store.has(lookup) && !worthIndexing(lookup)) return undefined
  const index = perArray(store, lookup, () => build(lookup))
  if (!index) return undefined
  const list = candidates(index, value)
  if (!list) return undefined
  fastStats.fast++
  const { columns } = index
  const check = (p: number): Position | undefined => {
    const row = Math.floor(p / columns)
    const column = p % columns
    const cell = lookup.get(row, column)
    return cell && accept(cell) ? { row, column } : undefined
  }
  if (last) {
    for (let i = list.length - 1; i >= 0; i--) {
      const found = check(list[i])
      if (found) return found
    }
  } else {
    for (let i = 0; i < list.length; i++) {
      const found = check(list[i])
      if (found) return found
    }
  }
  return null
}
