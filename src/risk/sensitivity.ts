/**
 * One-at-a-time sensitivity: each input moved to a low and a high value with
 * the others left at their base, the output read each time; the tornado ranks
 * inputs by how far the output swings. The spider moves each input by the same
 * percentages and traces the output. Pure: the cases are evaluated elsewhere.
 */

export interface SensitivityInputSpec {
  /** Low/high as a fraction of the base value either side (0.1 = ±10%). Used when `low`/`high` are not given. */
  percent?: number
  low?: number
  high?: number
}

export interface ResolvedInput {
  label: string
  base: number
  low: number
  high: number
}

export const DEFAULT_PERCENT = 0.1

/** The low and high values for an input; throws a readable message when they cannot be worked out. */
export function resolveRange(label: string, base: unknown, spec: SensitivityInputSpec): ResolvedInput {
  if (typeof base !== 'number' || !Number.isFinite(base)) throw new Error(`${label}: the input must hold a number.`)
  const explicit = spec.low !== undefined && spec.low !== null && spec.high !== undefined && spec.high !== null
  if (explicit) {
    if (!Number.isFinite(spec.low) || !Number.isFinite(spec.high)) throw new Error(`${label}: low and high must be numbers.`)
    return { label, base, low: spec.low!, high: spec.high! }
  }
  const percent = spec.percent ?? DEFAULT_PERCENT
  if (!Number.isFinite(percent) || percent <= 0) throw new Error(`${label}: the percentage must be greater than zero.`)
  if (base === 0) throw new Error(`${label}: the base value is 0, so a percentage change does nothing. Give low and high values instead.`)
  return { label, base, low: base * (1 - percent), high: base * (1 + percent) }
}

/**
 * Cases for the evaluator: the base (nothing changed) first, then each input at
 * its low and at its high. `cases[i][j]` is the value of input j in case i.
 */
export function tornadoCases(inputs: ResolvedInput[]): Array<Array<number | undefined>> {
  const cases: Array<Array<number | undefined>> = [inputs.map(() => undefined)]
  inputs.forEach((input, j) => {
    for (const value of [input.low, input.high]) cases.push(inputs.map((_, k) => (k === j ? value : undefined)))
  })
  return cases
}

export interface TornadoRow extends ResolvedInput {
  outputLow: number | string | boolean | null
  outputHigh: number | string | boolean | null
  /** |output@high − output@low|; NaN when either is not a number. */
  swing: number
}

/** Results in tornado order: largest swing first; inputs whose output failed go last. */
export function tornadoRows(inputs: ResolvedInput[], values: Array<Array<number | string | boolean | null>>): { base: number | string | boolean | null; rows: TornadoRow[] } {
  const base = values[0]?.[0] ?? null
  const rows = inputs.map((input, j) => {
    const outputLow = values[1 + 2 * j]?.[0] ?? null
    const outputHigh = values[2 + 2 * j]?.[0] ?? null
    const swing = typeof outputLow === 'number' && typeof outputHigh === 'number' ? Math.abs(outputHigh - outputLow) : Number.NaN
    return { ...input, outputLow, outputHigh, swing }
  })
  rows.sort((a, b) => (Number.isNaN(a.swing) ? 1 : 0) - (Number.isNaN(b.swing) ? 1 : 0) || b.swing - a.swing)
  return { base, rows }
}

/** The percentage changes a spider plot steps through: −range…+range in `step`s (default −20%…+20% by 5%). */
export function spiderSteps(range = 0.2, step = 0.05): number[] {
  const count = Math.round(range / step)
  return Array.from({ length: 2 * count + 1 }, (_, i) => Number(((i - count) * step).toFixed(10)))
}

/** Cases for the spider: input j at base·(1 + p) for every step p, the others at base. */
export function spiderCases(inputs: ResolvedInput[], steps: number[]): Array<Array<number | undefined>> {
  const cases: Array<Array<number | undefined>> = []
  inputs.forEach((input, j) => {
    for (const p of steps) cases.push(inputs.map((_, k) => (k === j ? input.base * (1 + p) : undefined)))
  })
  return cases
}
