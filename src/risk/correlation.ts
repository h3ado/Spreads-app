/**
 * Correlated inputs through a Gaussian copula: draw independent standard
 * normals ε, form z = L·ε where L·Lᵀ is the correlation matrix (Cholesky), map
 * each z to a uniform with the normal CDF and each uniform through its input's
 * inverse CDF. The rank correlation between inputs follows the matrix; the
 * marginal distributions are untouched. Pure.
 */
import { normCdf, normInv } from '../analysis/stats/distributions'

export type Matrix = number[][]

/** What is wrong with a correlation matrix, apart from definiteness, or null. */
export function correlationMatrixProblem(matrix: Matrix): string | null {
  const n = matrix.length
  for (let i = 0; i < n; i++) {
    if (matrix[i].length !== n) return 'The correlation matrix must be square.'
    for (let j = 0; j < n; j++) {
      const r = matrix[i][j]
      if (typeof r !== 'number' || !Number.isFinite(r)) return 'Correlations must be numbers.'
      if (i === j && Math.abs(r - 1) > 1e-12) return 'A correlation matrix has 1 on its diagonal.'
      if (Math.abs(r) > 1 + 1e-12) return 'Correlations must be between −1 and 1.'
      if (Math.abs(r - matrix[j][i]) > 1e-12) return 'The correlation matrix must be symmetric.'
    }
  }
  return null
}

/**
 * Lower-triangular L with L·Lᵀ = matrix. Accepts positive semi-definite matrices
 * (a pivot within `tolerance` of zero gives a zero column, as for two inputs
 * correlated exactly). Throws when the matrix is not positive semi-definite.
 */
export function cholesky(matrix: Matrix, tolerance = 1e-10): Matrix {
  const n = matrix.length
  const L: Matrix = Array.from({ length: n }, () => new Array<number>(n).fill(0))
  for (let j = 0; j < n; j++) {
    let pivot = matrix[j][j]
    for (let k = 0; k < j; k++) pivot -= L[j][k] * L[j][k]
    if (pivot < -tolerance) throw new Error('The correlations are not consistent with each other (the matrix is not positive semi-definite).')
    const diagonal = pivot > tolerance ? Math.sqrt(pivot) : 0
    L[j][j] = diagonal
    for (let i = j + 1; i < n; i++) {
      let sum = matrix[i][j]
      for (let k = 0; k < j; k++) sum -= L[i][k] * L[j][k]
      if (diagonal === 0) {
        // A dependent column must have nothing left to explain, or the matrix is not PSD.
        if (Math.abs(sum) > Math.sqrt(tolerance)) throw new Error('The correlations are not consistent with each other (the matrix is not positive semi-definite).')
        L[i][j] = 0
      } else {
        L[i][j] = sum / diagonal
      }
    }
  }
  return L
}

/** Whether a symmetric matrix is positive semi-definite (by attempting the factorisation). */
export function isPositiveSemiDefinite(matrix: Matrix): boolean {
  try {
    cholesky(matrix)
    return true
  } catch {
    return false
  }
}

/** Maps independent uniforms to uniforms with the copula's correlation. `L` from `cholesky`. */
export function correlateUniforms(L: Matrix, uniforms: number[]): number[] {
  const n = L.length
  const e = uniforms.map((u) => normInv(u))
  const out = new Array<number>(n)
  for (let i = 0; i < n; i++) {
    let z = 0
    for (let k = 0; k <= i; k++) z += L[i][k] * e[k]
    // Keep away from exactly 0 or 1, which inverse CDFs map to infinities.
    out[i] = Math.min(1 - 1e-16, Math.max(1e-16, normCdf(z)))
  }
  return out
}

/** Pearson correlation of two samples. */
export function pearson(x: ArrayLike<number>, y: ArrayLike<number>): number {
  const n = x.length
  let mx = 0
  let my = 0
  for (let i = 0; i < n; i++) {
    mx += x[i]
    my += y[i]
  }
  mx /= n
  my /= n
  let sxy = 0
  let sxx = 0
  let syy = 0
  for (let i = 0; i < n; i++) {
    sxy += (x[i] - mx) * (y[i] - my)
    sxx += (x[i] - mx) ** 2
    syy += (y[i] - my) ** 2
  }
  return sxy / Math.sqrt(sxx * syy)
}

/** Spearman rank correlation (ties get average ranks). */
export function spearman(x: ArrayLike<number>, y: ArrayLike<number>): number {
  return pearson(ranks(x), ranks(y))
}

function ranks(values: ArrayLike<number>): number[] {
  const order = Array.from({ length: values.length }, (_, i) => i).sort((a, b) => values[a] - values[b])
  const out = new Array<number>(values.length)
  for (let i = 0; i < order.length;) {
    let j = i
    while (j + 1 < order.length && values[order[j + 1]] === values[order[i]]) j++
    for (let k = i; k <= j; k++) out[order[k]] = (i + j) / 2 + 1
    i = j + 1
  }
  return out
}
