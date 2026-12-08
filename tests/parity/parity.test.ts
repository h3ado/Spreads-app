import { beforeAll, describe, expect, it } from 'vitest'
import knownDifferences from './known-differences.json'
import { evaluateSuite, GROUPS, matches, type KnownDifference, type Result } from './suite'

/**
 * Formula parity with Excel, on the real engine.
 *
 * Every case in tests/parity/cases pairs a formula with Excel's answer. A case the
 * engine gets wrong is not deleted or loosened: it is recorded in
 * known-differences.json and runs here as an expected failure (`it.fails`), so it
 * stays visible, is listed in docs/function-coverage.md, and turns red the day it
 * starts passing, as a reminder to remove it from the list.
 *
 * `node scripts/parity-diff.mjs` prints the current differences.
 */

const known = new Map((knownDifferences as KnownDifference[]).map((difference) => [difference.formula, difference]))
const allCases = Object.values(GROUPS).flat()
let results: Map<string, Result>

beforeAll(async () => {
  results = await evaluateSuite(allCases)
}, 120_000)

describe('the suite itself', () => {
  it('has at least 250 cases and no formula twice', () => {
    expect(allCases.length).toBeGreaterThanOrEqual(250)
    const seen = new Set<string>()
    const repeated = allCases.filter(({ formula }) => seen.size === seen.add(formula).size).map(({ formula }) => formula)
    expect(repeated).toEqual([])
  })

  it('lists only known differences that are cases, with a note, and with what the engine returns today', () => {
    const formulas = new Set(allCases.map(({ formula }) => formula))
    for (const difference of known.values()) {
      expect(formulas.has(difference.formula), `${difference.formula} is not a parity case`).toBe(true)
      expect(difference.note.length, `${difference.formula} needs a note`).toBeGreaterThan(20)
      // The report prints `actual`; keep it true.
      expect(matches(results.get(difference.formula)!, { formula: difference.formula, expected: difference.actual })).toBe(true)
      const parityCase = allCases.find(({ formula }) => formula === difference.formula)!
      expect(difference.excel).toEqual(parityCase.expected)
    }
  })
})

for (const [group, cases] of Object.entries(GROUPS)) {
  describe(`parity: ${group}`, () => {
    for (const parityCase of cases) {
      const run = known.has(parityCase.formula) ? it.fails : it
      run(parityCase.formula, () => {
        const actual = results.get(parityCase.formula)
        if (!matches(actual!, parityCase)) expect(actual).toEqual(parityCase.expected)
      })
    }
  })
}
