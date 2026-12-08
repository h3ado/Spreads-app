/**
 * Lists every parity case whose result differs from Excel's, as JSON.
 *
 *   node scripts/parity-diff.mjs            all differences
 *   node scripts/parity-diff.mjs --new      only those not yet recorded in tests/parity/known-differences.json
 *   node scripts/parity-diff.mjs --stock    against stock Univer, without this repo's functions
 *
 * Use it when a parity case fails: decide whether to fix the function in src/functions
 * or to record the difference (with a note) in known-differences.json. It prints and
 * never writes, so a regression cannot slip into the known list unnoticed.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createTsLoader, repoRoot } from './lib/load-ts.mjs'

const loader = await createTsLoader()
const { GROUPS, evaluateSuite, matches } = await loader.load('tests/parity/suite.ts')
const { createHeadlessEngine } = await loader.load('tests/parity/engine.ts')
const { FIXTURE } = await loader.load('tests/parity/cases/types.ts')

const stock = process.argv.includes('--stock')
const known = new Set(JSON.parse(readFileSync(join(repoRoot, 'tests/parity/known-differences.json'), 'utf8')).map((d) => d.formula))
const cases = Object.values(GROUPS).flat()

let results
if (stock) {
  // Same procedure as evaluateSuite, on an engine without extensions. One formula at a time,
  // because the stock engine can halt and the culprit should be identifiable.
  const engine = createHeadlessEngine({ extensions: false })
  await engine.set(FIXTURE)
  results = new Map()
  for (const parityCase of cases) {
    try {
      results.set(parityCase.formula, Array.isArray(parityCase.expected) ? await engine.evaluateArray(parityCase.formula) : await engine.evaluate(parityCase.formula))
    } catch (error) {
      console.error(`Stock engine stopped at ${parityCase.formula}: ${error.message}`)
      break
    }
  }
} else {
  results = await evaluateSuite(cases)
}
await loader.close()

const differences = []
for (const [group, groupCases] of Object.entries(GROUPS)) {
  for (const parityCase of groupCases) {
    if (!results.has(parityCase.formula)) continue
    const actual = results.get(parityCase.formula)
    if (matches(actual, parityCase)) continue
    if (process.argv.includes('--new') && known.has(parityCase.formula)) continue
    differences.push({ group, formula: parityCase.formula, excel: parityCase.expected, actual })
  }
}

for (const d of differences) console.log(JSON.stringify(d))
console.error(`\n${cases.length} cases, ${differences.length} ${process.argv.includes('--new') ? 'unrecorded ' : ''}differences${stock ? ' (stock Univer)' : ''}.`)
process.exit(0)
