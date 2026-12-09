/**
 * Multiple linear regression by least squares, as the ToolPak's Regression
 * tool reports it. Solved with Householder QR rather than the normal
 * equations, so badly conditioned data (NIST's Longley set) keeps its digits.
 */
import { mean, stdev, sum } from './basic'
import { fRight, tInv2, tTwoTail } from './distributions'

export interface RegressionOptions {
  /** Fit without an intercept ("Constant is Zero"). */
  zeroConstant?: boolean
  /** Confidence level for the extra pair of interval columns, e.g. 0.95. */
  confidence?: number
}

export interface Coefficient {
  value: number
  standardError: number
  t: number
  p: number
  lower95: number
  upper95: number
  lower: number
  upper: number
}

export interface RegressionResult {
  n: number
  /** Number of X variables. */
  k: number
  multipleR: number
  rSquare: number
  adjustedRSquare: number
  standardError: number
  anova: {
    regression: { df: number; ss: number; ms: number; f: number; significanceF: number }
    residual: { df: number; ss: number; ms: number }
    total: { df: number; ss: number }
  }
  /** Intercept (null with a zero constant), then one per X column. */
  intercept: Coefficient | null
  slopes: Coefficient[]
  predicted: number[]
  residuals: number[]
  standardResiduals: number[]
  /** For the normal probability plot: percentiles and the sorted Y values. */
  probability: { percentile: number[]; y: number[] }
}

export class RegressionError extends Error {}

/** Least squares by Householder QR. Returns coefficients and the inverse of R (for (X'X)^-1 = R^-1 R^-T). */
function leastSquares(columns: number[][], y: number[]): { beta: number[]; rInverse: number[][] } {
  const n = y.length
  const p = columns.length
  // Working copy: a[column][row].
  const a = columns.map((column) => column.slice())
  const b = y.slice()
  const diagonal: number[] = []
  for (let j = 0; j < p; j++) {
    let norm = 0
    for (let i = j; i < n; i++) norm = Math.hypot(norm, a[j][i])
    if (norm === 0) throw new RegressionError('The X range contains a column that is constant zero or repeats another column.')
    const alpha = a[j][j] > 0 ? -norm : norm
    // v = x - alpha e1, stored in a[j][j..n).
    a[j][j] -= alpha
    let vv = 0
    for (let i = j; i < n; i++) vv += a[j][i] * a[j][i]
    for (const target of [...a.slice(j + 1), b]) {
      let dot = 0
      for (let i = j; i < n; i++) dot += a[j][i] * target[i]
      const factor = (2 * dot) / vv
      for (let i = j; i < n; i++) target[i] -= factor * a[j][i]
    }
    diagonal[j] = alpha
  }
  // R: diagonal plus the transformed columns above it.
  const r = (i: number, j: number) => (i === j ? diagonal[j] : a[j][i])
  const scale = Math.max(...diagonal.map(Math.abs))
  if (diagonal.some((d) => Math.abs(d) <= scale * 1e-13)) {
    throw new RegressionError('The X variables are linearly dependent (one is a combination of the others).')
  }
  const beta = new Array<number>(p).fill(0)
  for (let i = p - 1; i >= 0; i--) {
    let s = b[i]
    for (let j = i + 1; j < p; j++) s -= r(i, j) * beta[j]
    beta[i] = s / r(i, i)
  }
  const rInverse = Array.from({ length: p }, () => new Array<number>(p).fill(0))
  for (let col = 0; col < p; col++) {
    for (let i = col; i >= 0; i--) {
      let s = i === col ? 1 : 0
      for (let j = i + 1; j <= col; j++) s -= r(i, j) * rInverse[j][col]
      rInverse[i][col] = s / r(i, i)
    }
  }
  return { beta, rInverse }
}

/**
 * `x[i][j]` is observation i of variable j. Throws a `RegressionError` the user can read
 * when the data cannot be fitted.
 */
export function regression(y: readonly number[], x: readonly (readonly number[])[], options: RegressionOptions = {}): RegressionResult {
  const n = y.length
  const k = x[0]?.length ?? 0
  const zero = !!options.zeroConstant
  const level = options.confidence ?? 0.95
  const p = k + (zero ? 0 : 1)
  if (k === 0) throw new RegressionError('Input X range is empty.')
  if (k > 16) throw new RegressionError('Input X range can have at most 16 columns.')
  if (n <= p) throw new RegressionError('There must be more observations than coefficients to estimate.')
  const columns: number[][] = []
  if (!zero) columns.push(new Array<number>(n).fill(1))
  for (let j = 0; j < k; j++) columns.push(x.map((row) => row[j]))
  const { beta, rInverse } = leastSquares(columns, [...y])

  const predicted = y.map((_, i) => sum(columns.map((column, j) => column[i] * beta[j])))
  const residuals = y.map((value, i) => value - predicted[i])
  const ssResidual = sum(residuals.map((e) => e * e))
  const yMean = mean(y)
  const ssTotal = zero ? sum(y.map((value) => value * value)) : sum(y.map((value) => (value - yMean) ** 2))
  const ssRegression = ssTotal - ssResidual
  const dfResidual = n - p
  const dfRegression = k
  const dfTotal = zero ? n : n - 1
  const msResidual = ssResidual / dfResidual
  const msRegression = ssRegression / dfRegression
  const f = msRegression / msResidual
  const rSquare = ssRegression / ssTotal
  const tAt95 = tInv2(0.05, dfResidual)
  const tAtLevel = tInv2(1 - level, dfResidual)

  const coefficient = (j: number): Coefficient => {
    // Var(beta_j) = s^2 * sum_c (R^-1)[j][c]^2
    let v = 0
    for (let c = 0; c < p; c++) v += rInverse[j][c] ** 2
    const se = Math.sqrt(msResidual * v)
    const value = beta[j]
    const t = value / se
    return {
      value,
      standardError: se,
      t,
      p: tTwoTail(t, dfResidual),
      lower95: value - tAt95 * se,
      upper95: value + tAt95 * se,
      lower: value - tAtLevel * se,
      upper: value + tAtLevel * se,
    }
  }
  const residualSd = stdev(residuals)
  const sorted = [...y].sort((a, b) => a - b)
  return {
    n,
    k,
    multipleR: Math.sqrt(Math.max(0, rSquare)),
    rSquare,
    adjustedRSquare: 1 - (1 - rSquare) * dfTotal / dfResidual,
    standardError: Math.sqrt(msResidual),
    anova: {
      regression: { df: dfRegression, ss: ssRegression, ms: msRegression, f, significanceF: fRight(f, dfRegression, dfResidual) },
      residual: { df: dfResidual, ss: ssResidual, ms: msResidual },
      total: { df: dfTotal, ss: ssTotal },
    },
    intercept: zero ? null : coefficient(0),
    slopes: Array.from({ length: k }, (_, j) => coefficient(j + (zero ? 0 : 1))),
    predicted,
    residuals,
    standardResiduals: residuals.map((e) => e / residualSd),
    probability: { percentile: sorted.map((_, i) => (100 * (i + 0.5)) / n), y: sorted },
  }
}
