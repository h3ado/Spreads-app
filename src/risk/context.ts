/**
 * Whether the formula engine on this thread is calculating a Monte Carlo trial,
 * and which one. The scratch evaluator (src/whatif/scratch.ts) sets it around
 * each trial, inside the engine's serial queue, so an ordinary recalculation
 * never sees it; the RISK.* functions read it.
 *
 * Outside a trial RISK.* return their distribution's mean, so a sheet that uses
 * them is stable. Inside one they draw a value that depends only on the seed,
 * the trial number, the cell and the call's position within the cell's formula.
 * Worker-safe: no imports beyond pure modules.
 */
import { hashString, keyedUniform } from './random'

export interface SamplingContext {
  seed: number
  trial: number
}

let current: SamplingContext | null = null
/** Calls made so far in this trial, per cell, so two RISK calls in one formula draw differently. */
const calls = new Map<string, number>()

export function beginTrial(context: SamplingContext): void {
  current = context
  calls.clear()
}

export function endTrial(): void {
  current = null
  calls.clear()
}

export function isSampling(): boolean {
  return current !== null
}

/** A uniform for the next RISK call in this cell during a trial, or null outside one. */
export function riskUniform(sheetId: string | undefined, row: number, column: number): number | null {
  if (!current) return null
  const cell = `${sheetId ?? ''}!${row},${column}`
  const n = calls.get(cell) ?? 0
  calls.set(cell, n + 1)
  return keyedUniform(current.seed, current.trial, hashString(`${cell}#${n}`))
}
