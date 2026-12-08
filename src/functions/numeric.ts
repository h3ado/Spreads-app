/**
 * Special functions at double precision, for the corrections that need them.
 * Univer's own gamma is accurate to about nine significant digits, which shows
 * up against Excel in GAMMA and in the density of Student's t.
 */

// Lanczos approximation, g = 7 with nine coefficients: relative error about 1e-15.
const LANCZOS_G = 7
const LANCZOS = [
  0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059,
  12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7,
]

function lanczosSeries(z: number): number {
  let sum = LANCZOS[0]
  for (let i = 1; i < LANCZOS.length; i++) sum += LANCZOS[i] / (z + i)
  return sum
}

/** Gamma function. Poles (zero and the negative integers) give NaN. */
export function gamma(x: number): number {
  if (x <= 0 && Number.isInteger(x)) return Number.NaN
  // Small whole numbers are factorials; returning them exactly keeps integer results integral.
  if (Number.isInteger(x) && x <= 171) {
    let product = 1
    for (let i = 2; i < x; i++) product *= i
    return product
  }
  if (x < 0.5) return Math.PI / (Math.sin(Math.PI * x) * gamma(1 - x))
  const z = x - 1
  const t = z + LANCZOS_G + 0.5
  return Math.sqrt(2 * Math.PI) * t ** (z + 0.5) * Math.exp(-t) * lanczosSeries(z)
}

/** Natural logarithm of the gamma function, for x > 0. */
export function logGamma(x: number): number {
  if (x < 0.5) return Math.log(Math.PI / Math.abs(Math.sin(Math.PI * x))) - logGamma(1 - x)
  const z = x - 1
  const t = z + LANCZOS_G + 0.5
  return 0.5 * Math.log(2 * Math.PI) + (z + 0.5) * Math.log(t) - t + Math.log(lanczosSeries(z))
}
