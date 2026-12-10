import type { ArrayValueObject } from '@univerjs/engine-formula'

/**
 * Per-calculation caches for the fast lookup functions, keyed by the identity of the
 * range array the engine hands out.
 *
 * Why identity is a safe key: a range argument reaches a function either as an
 * ArrayValueObject or as a reference whose `toArrayValueObject()` the function calls.
 * The engine caches that array per calculation pass (`FormulaCalculationCache.references`,
 * keyed by unit, sheet and range) and drops the cache when the pass ends, and also in the
 * middle of a pass whenever cell values it may hold change (between the iterations of a
 * circular group, and before the second pass over spilled array formulas). After a drop
 * the same range comes back as a new array object. Arrays are never changed in place
 * (ArrayValueObject.set/setArrayValue are unused by the engine). So anything derived from
 * one array object and stored against it in a WeakMap is exactly as fresh as the array
 * the stock function would read: stock and fast code see the same input, always.
 *
 * Arrays that are not reused (computed arrays, ranges read once) cost a full build for a
 * single use, which is slower than the stock linear scan; so an index is only built from
 * the `minSightings`-th time an array is seen, and only for arrays of `minCells` cells or
 * more. Tests lower both to exercise the fast path on small workbooks.
 */

export const fastTuning = {
  /** Smallest array (cells) worth indexing. */
  minCells: 256,
  /** Build an index when an array is seen for this many-th time in one calculation. */
  minSightings: 2,
}

/** How many searches the fast path answered (`fast`) since start; for tests and benchmarks. */
export const fastStats = { fast: 0 }

const sightings = new WeakMap<object, number>()

/**
 * Counts one use of `array`; true once it is big enough and has been used often enough to index.
 * With `eager`, a range read through the engine's per-calculation cache (the array a reference
 * argument resolves to) is indexed on first use: grouping a column by value costs less than one
 * stock *IFS scan of it, and the array is kept for the rest of the calculation anyway.
 */
export function worthIndexing(array: ArrayValueObject, eager = false): boolean {
  if (array.getRowCount() * array.getColumnCount() < fastTuning.minCells) return false
  if (eager && array.usesInvertedIndexCache()) return true
  const seen = (sightings.get(array) ?? 0) + 1
  sightings.set(array, seen)
  return seen >= fastTuning.minSightings
}

/** The value built for `array` by `build`, built once per array object; undefined when `build` declines. */
export function perArray<T>(store: WeakMap<object, T | null>, array: ArrayValueObject, build: () => T | null): T | undefined {
  let entry = store.get(array)
  if (entry === undefined) {
    entry = build()
    store.set(array, entry)
  }
  return entry ?? undefined
}
