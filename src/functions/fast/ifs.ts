import type { ArrayValueObject, BaseReferenceObject, BaseValueObject } from '@univerjs/engine-formula'
import type { Aggregate, Pair } from './aggregate'
import { NumberValueObject } from '@univerjs/engine-formula'
import { builtin } from '../builtin'
import { aggregate, matchedPositions } from './aggregate'
import { verdictFor } from './criteria'
import { fastStats, worthIndexing } from './pass-cache'
import { rangeValues } from './range-values'
import { stockMatchWorks } from './stock-match'

/**
 * SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS, SUMIF, COUNTIF, AVERAGEIF: Univer's
 * functions with a faster path for the common form, where every range is a plain reference
 * of the same shape and every criterion is one value (typed, or one cell).
 *
 * Stock Univer compares the criterion with every cell of the range, as value objects, for
 * every formula (about 14 ms per two-criteria SUMIFS over 50,000 rows). Here each range is
 * grouped by distinct value once per calculation (range-values.ts), each criterion is
 * decided once per distinct value with the stock test (criteria.ts), the matches of several
 * criteria are intersected starting from the smallest, and the matched cells are summed
 * from a numeric copy of the target range (aggregate.ts). All of it is cached per range
 * array, which the engine itself renews whenever the cells may have changed
 * (pass-cache.ts), so a result can never come from stale data.
 *
 * Everything else goes to the stock function unchanged: criteria given as arrays or
 * multi-cell ranges (array results), ranges of different shapes (#VALUE! or SUMIF's resized
 * sum range), arguments that are not references, the first use of a range in a calculation,
 * and small ranges.
 */

type Variant = BaseValueObject | BaseReferenceObject

const isReference = (v: Variant | undefined): v is BaseReferenceObject => !!v && v.isReferenceObject()

/** The single criterion value of an argument, as the stock code reads it, or undefined for anything else. */
function singleCriterion(criteria: Variant): BaseValueObject | undefined {
  if (isReference(criteria)) {
    const array = criteria.toArrayValueObject()
    if (array.getRowCount() !== 1 || array.getColumnCount() !== 1) return undefined
    return array.get(0, 0) ?? undefined
  }
  if (criteria.isArray()) return undefined
  return criteria as BaseValueObject
}

const sameShape = (a: ArrayValueObject, b: ArrayValueObject) => a.getRowCount() === b.getRowCount() && a.getColumnCount() === b.getColumnCount()

/**
 * The fast result for ranges/criteria pairs aggregated over `target`, or undefined to let the
 * stock function answer. `criteria[i]` applies to `ranges[i]`.
 */
export function fastConditional(kind: Aggregate, target: ArrayValueObject | undefined, ranges: ArrayValueObject[], criteria: BaseValueObject[]): BaseValueObject | undefined {
  if (!stockMatchWorks()) return undefined
  const shape = target ?? ranges[0]
  if (ranges.some((range) => !sameShape(range, shape))) return undefined
  // Count a use of every array, then go fast only if all of them are worth indexing.
  let ready = true
  for (const array of target ? [target, ...ranges] : ranges) if (!worthIndexing(array, true)) ready = false
  if (!ready) return undefined
  const pairs: Pair[] = []
  for (let i = 0; i < ranges.length; i++) {
    const values = rangeValues(ranges[i])
    if (!values) return undefined
    const verdict = verdictFor(values, criteria[i])
    if (!verdict) return undefined
    pairs.push({ values, verdict })
  }
  const result = aggregate(kind, target, matchedPositions(pairs))
  if (result) fastStats.fast++
  return result
}

/** Splits `range1, criteria1, range2, criteria2…` for the fast path; undefined if any pair is not the plain form. */
function plainPairs(variants: Variant[]): { ranges: ArrayValueObject[]; criteria: BaseValueObject[] } | undefined {
  if (variants.length === 0 || variants.length % 2 !== 0) return undefined
  const ranges: ArrayValueObject[] = []
  const criteria: BaseValueObject[] = []
  for (let i = 0; i < variants.length; i += 2) {
    const range = variants[i]
    if (!isReference(range)) return undefined
    const criterion = singleCriterion(variants[i + 1])
    if (!criterion) return undefined
    ranges.push(range.toArrayValueObject())
    criteria.push(criterion)
  }
  return { ranges, criteria }
}

function ifsWithTarget(kind: Exclude<Aggregate, 'COUNTIFS'>, target: Variant, variants: Variant[]): BaseValueObject | undefined {
  if (!isReference(target)) return undefined
  const pairs = plainPairs(variants)
  if (!pairs) return undefined
  return fastConditional(kind, target.toArrayValueObject(), pairs.ranges, pairs.criteria)
}

export class Sumifs extends builtin('SUMIFS') {
  override calculate(sumRange: BaseValueObject, ...variants: BaseValueObject[]) {
    return ifsWithTarget('SUMIFS', sumRange, variants) ?? super.calculate(sumRange, ...variants)
  }
}

export class Averageifs extends builtin('AVERAGEIFS') {
  override calculate(averageRange: BaseValueObject, ...variants: BaseValueObject[]) {
    return ifsWithTarget('AVERAGEIFS', averageRange, variants) ?? super.calculate(averageRange, ...variants)
  }
}

export class Maxifs extends builtin('MAXIFS') {
  override calculate(maxRange: BaseValueObject, ...variants: BaseValueObject[]) {
    return ifsWithTarget('MAXIFS', maxRange, variants) ?? super.calculate(maxRange, ...variants)
  }
}

export class Minifs extends builtin('MINIFS') {
  override calculate(minRange: BaseValueObject, ...variants: BaseValueObject[]) {
    return ifsWithTarget('MINIFS', minRange, variants) ?? super.calculate(minRange, ...variants)
  }
}

export class Countifs extends builtin('COUNTIFS') {
  override calculate(...variants: BaseValueObject[]) {
    const pairs = plainPairs(variants)
    const fast = pairs && fastConditional('COUNTIFS', undefined, pairs.ranges, pairs.criteria)
    return fast ?? super.calculate(...variants)
  }
}

/**
 * SUMIF/AVERAGEIF: the stock code returns range errors first (SUMIF only), wants references,
 * and resizes a sum range of another shape (left to it here).
 */
function singleWithTarget(kind: 'SUMIFS' | 'AVERAGEIFS', range: Variant, criteria: Variant, target: Variant | undefined): BaseValueObject | undefined {
  if (!isReference(range) || (target !== undefined && !isReference(target))) return undefined
  const criterion = singleCriterion(criteria)
  if (!criterion) return undefined
  const rangeArray = range.toArrayValueObject()
  const targetArray = target ? target.toArrayValueObject() : rangeArray
  return fastConditional(kind, targetArray, [rangeArray], [criterion])
}

export class Sumif extends builtin('SUMIF') {
  override calculate(range: BaseValueObject, criteria: BaseValueObject, sumRange?: BaseValueObject) {
    return singleWithTarget('SUMIFS', range, criteria, sumRange) ?? super.calculate(range, criteria, ...(sumRange ? [sumRange] : []))
  }
}

export class Averageif extends builtin('AVERAGEIF') {
  override calculate(range: BaseValueObject, criteria: BaseValueObject, averageRange?: BaseValueObject) {
    return singleWithTarget('AVERAGEIFS', range, criteria, averageRange) ?? super.calculate(range, criteria, ...(averageRange ? [averageRange] : []))
  }
}

/** COUNTIF reads a blank criterion cell as 0 (unlike COUNTIFS). */
export class Countif extends builtin('COUNTIF') {
  override calculate(range: BaseValueObject, criteria: BaseValueObject) {
    let fast: BaseValueObject | undefined
    const reference = range as Variant
    if (isReference(reference)) {
      let criterion = singleCriterion(criteria)
      if (criterion && (criteria as Variant).isReferenceObject() && criterion.isNull()) criterion = NumberValueObject.create(0)
      if (criterion) fast = fastConditional('COUNTIFS', undefined, [reference.toArrayValueObject()], [criterion])
    }
    return fast ?? super.calculate(range, criteria)
  }
}
