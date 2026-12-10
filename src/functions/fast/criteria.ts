import type { BaseValueObject } from '@univerjs/engine-formula'
import type { RangeValues, Verdict } from './range-values'
import { normalizeTextForComparison, stripErrorMargin } from '@univerjs/engine-formula'
import { criteriaValue, isWildcard, numberFromText, splitOperator } from './criteria-text'
import { numberCandidates, textCandidates, VERDICT_BUDGET } from './range-values'
import { stockMatches } from './stock-match'

/**
 * Which cells of a range meet one criterion, cached per range array and criterion for the
 * calculation (so 2,500 SUMIFS over the same column with five distinct regions test five
 * criteria, not 2,500).
 *
 * Plain equality criteria (a number, or text without an operator other than "=", not blank,
 * not a wildcard, not a date) go through an index: the keys are those of Univer's own
 * equality index for *IFS (`getExactCriteriaKeys` / `getEqualityValueKeys`), which Univer
 * relies on to find every matching cell. Every candidate is then confirmed with the stock
 * test, so the index only has to be complete, not exact. Everything else (">5", "<>x",
 * "a*", "", "=", booleans, errors, dates) runs the stock test once per *distinct* value.
 */

/** A key identifying the criterion for caching, or null for a criterion this code does not handle. */
export function criterionKey(criterion: BaseValueObject): string | null {
  if (criterion.isNull()) return 'z'
  const ds = criterion.getDateSystem()
  if (criterion.isNumber()) return `n${ds}\u0000${criterion.getPattern()}\u0000${Number(criterion.getValue())}`
  if (criterion.isString()) return `s${ds}\u0000${String(criterion.getValue())}`
  if (criterion.isBoolean()) return `b${criterion.getValue() ? 1 : 0}`
  if (criterion.isError()) return `e${String(criterion.getValue())}`
  return null
}

/** Index keys for a plain equality criterion, or null when it is not one. */
function equalityKeys(criterion: BaseValueObject): Array<string | number> | null {
  let value = criterion
  if (criterion.isString()) {
    const [operator, content] = splitOperator(String(criterion.getValue()))
    if (operator !== '=') return null
    value = criteriaValue(content, criterion.getDateSystem())
  } else if (!criterion.isNumber()) {
    return null
  }
  if (value.isDateFormat()) return null
  if (value.isString()) {
    const text = String(value.getValue())
    if (text === '' || isWildcard(text)) return null
    const keys: Array<string | number> = [normalizeTextForComparison(text)]
    const n = numberFromText(text, value.getDateSystem())
    if (n !== null) keys.push(stripErrorMargin(n))
    return keys
  }
  if (value.isNumber()) {
    const n = Number(value.getValue())
    return Number.isFinite(n) ? [stripErrorMargin(n)] : null
  }
  return null
}

/** The cells of `values` that meet `criterion`, or null when the stock function should decide. */
export function verdictFor(values: RangeValues, criterion: BaseValueObject): Verdict | null {
  const key = criterionKey(criterion)
  if (key === null) return null
  const cached = values.verdicts.get(key)
  if (cached) return cached
  const { distinct, start } = values
  const keys = equalityKeys(criterion)
  let ids: number[]
  if (keys) {
    const found = new Set<number>()
    for (const k of keys) for (const id of typeof k === 'string' ? textCandidates(values, k) : numberCandidates(values, k)) found.add(id)
    ids = [...found]
  } else {
    ids = distinct.map((_, id) => id)
  }
  const verdicts = stockMatches(ids.map((id) => distinct[id]), criterion)
  if (!verdicts) return null
  const matched = Int32Array.from(ids.filter((_, i) => verdicts[i])).sort()
  let count = 0
  for (const id of matched) count += start[id + 1] - start[id]
  // A few matching values (equality criteria): test membership by scanning them; many: a lookup table.
  let has: (id: number) => boolean
  let bytes = matched.byteLength
  if (matched.length <= 4) {
    has = (id) => {
      for (let i = 0; i < matched.length; i++) if (matched[i] === id) return true
      return false
    }
  } else {
    const hit = new Uint8Array(distinct.length)
    for (const id of matched) hit[id] = 1
    has = (id) => hit[id] === 1
    bytes += hit.byteLength
  }
  const verdict: Verdict = { ids: matched, has, count }
  if (values.verdictBytes + bytes <= VERDICT_BUDGET) {
    values.verdictBytes += bytes
    values.verdicts.set(key, verdict)
  }
  return verdict
}
