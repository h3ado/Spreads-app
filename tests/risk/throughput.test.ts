/**
 * Monte Carlo throughput on the finance templates. A short run always (it checks the
 * templates simulate at all); `RISK_BENCH=1` runs 10,000 trials each and prints trials/s.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { buildDcf } from '../../src/finance/templates/dcf'
import { buildLoan } from '../../src/finance/templates/loan'
import { readModel } from '../../src/risk/model'
import { at, createRig, type Rig } from './helpers'

let rig: Rig
afterEach(() => rig?.dispose())

const BENCH = process.env.RISK_BENCH === '1'
const TRIALS = BENCH ? Number(process.env.RISK_TRIALS ?? 10_000) : 300
const PRUNE = process.env.RISK_PRUNE !== '0'

describe('Monte Carlo throughput', () => {
  it(`DCF: growth, margin, beta and terminal growth uncertain; share price out (${TRIALS} trials)`, async () => {
    rig = createRig(buildDcf())
    const s = 'dcf'
    const model = {
      ...readModel({}),
      inputs: [
        { id: 'g', cell: at('C6', s), distribution: { kind: 'triangular' as const, min: 0.02, mode: 0.08, max: 0.12 } },
        { id: 'm', cell: at('C7', s), distribution: { kind: 'normal' as const, mean: 0.25, sd: 0.03 } },
        { id: 'b', cell: at('C16', s), distribution: { kind: 'pert' as const, min: 0.8, mode: 1.1, max: 1.6 } },
        { id: 't', cell: at('C41', s), distribution: { kind: 'uniform' as const, min: 0.015, max: 0.03 } },
      ],
      correlations: [{ a: 'g', b: 'm', r: 0.5 }],
      outputs: [{ id: 'p', cell: at('C56', s), threshold: 20 }, { id: 'ev', cell: at('C52', s) }],
      trials: TRIALS,
      seed: 1,
    }
    const result = await rig.risk.simulate({ prune: PRUNE }, rig.unitId, model)
    if (BENCH) console.log(`DCF${PRUNE ? '' : ' (no pruning)'}: ${result.completed} trials in ${result.seconds.toFixed(2)} s = ${Math.round(result.trialsPerSecond)} trials/s`)
    expect(result.completed).toBe(TRIALS)
    expect(result.outputs[0].summary.errors).toBe(0)
    expect(result.outputs[0].summary.mean).toBeGreaterThan(10)
  }, 600_000)

  it(`Loan (360-row schedule): rate and amount uncertain; total interest out (${TRIALS} trials)`, async () => {
    rig = createRig(buildLoan())
    const s = 'loan'
    const model = {
      ...readModel({}),
      inputs: [
        { id: 'r', cell: at('C5', s), distribution: { kind: 'normal' as const, mean: 0.065, sd: 0.01 }, truncation: { lower: 0.01, upper: null } },
        { id: 'a', cell: at('C4', s), distribution: { kind: 'uniform' as const, min: 200_000, max: 300_000 } },
      ],
      outputs: [{ id: 'i', cell: at('G8', s) }, { id: 'p', cell: at('G7', s) }],
      trials: TRIALS,
      seed: 1,
    }
    const result = await rig.risk.simulate({ prune: PRUNE }, rig.unitId, model)
    if (BENCH) console.log(`Loan${PRUNE ? '' : ' (no pruning)'}: ${result.completed} trials in ${result.seconds.toFixed(2)} s = ${Math.round(result.trialsPerSecond)} trials/s`)
    expect(result.completed).toBe(TRIALS)
    expect(result.outputs[0].summary.errors).toBe(0)
  }, 600_000)

  it('pruning to the formulas that feed the outputs gives the same results', async () => {
    rig = createRig(buildLoan())
    const s = 'loan'
    // G9 (total paid) reads G8, which reads the interest column; the principal and balance columns feed no output.
    const model = {
      ...readModel({}),
      inputs: [{ id: 'r', cell: at('C5', s), distribution: { kind: 'normal' as const, mean: 0.065, sd: 0.01 } }],
      outputs: [{ id: 'i', cell: at('G9', s) }],
      trials: 40,
      seed: 3,
    }
    const keep = await rig.risk.formulasFeeding(rig.unitId, [at('G9', s)])
    expect(keep).not.toBeNull()
    expect(keep!.some((cell) => cell.column === 3 && cell.row === 20)).toBe(true) // D21, interest
    expect(keep!.some((cell) => cell.column === 5 && cell.row === 20)).toBe(false) // F21, closing balance
    const pruned = await rig.risk.simulate({}, rig.unitId, model)
    const full = await rig.risk.simulate({ prune: false }, rig.unitId, model)
    expect(pruned.outputs[0].summary.sorted).toEqual(full.outputs[0].summary.sorted)
  }, 120_000)
})
