/**
 * Seeded randomness for risk analysis. Two kinds:
 *  - a stream (`createRandom`, xoshiro128** from the ToolPak) for the sampled
 *    inputs of a Monte Carlo run, drawn in a fixed order on the UI thread;
 *  - a keyed draw (`keyedUniform`) for RISK.* functions inside the formula
 *    worker, where the order in which cells calculate is the engine's business:
 *    each draw depends only on (seed, trial, cell, call number), so a run is
 *    reproducible whatever that order is.
 * Pure; loaded by the formula worker too.
 */
export { createRandom } from '../analysis/stats/random'

/** 32-bit FNV-1a of a string. */
export function hashString(text: string): number {
  let h = 0x811c9dc5
  for (let i = 0; i < text.length; i++) {
    h ^= text.charCodeAt(i)
    h = Math.imul(h, 0x01000193)
  }
  return h >>> 0
}

/** One round of the murmur3 finaliser over a mix of the inputs. */
function mix(h: number, k: number): number {
  let x = (h ^ Math.imul(k >>> 0, 0x9e3779b1)) >>> 0
  x = Math.imul(x ^ (x >>> 16), 0x85ebca6b) >>> 0
  x = Math.imul(x ^ (x >>> 13), 0xc2b2ae35) >>> 0
  return (x ^ (x >>> 16)) >>> 0
}

/** A uniform in (0, 1) that is a function of its arguments only (53 bits from two hashes). */
export function keyedUniform(seed: number, trial: number, key: number): number {
  const a = mix(mix(mix(0x2545f491, seed), trial), key)
  const b = mix(mix(a, key ^ 0x5bd1e995), trial + 0x68e31da4)
  const bits = (a >>> 5) * 67108864 + (b >>> 6) // 27 + 26 bits
  return (bits + 0.5) / 9007199254740992
}

/** A seed from the clock, for a run that asks for none. */
export function randomSeed(): number {
  return Math.floor(Math.random() * 2 ** 31)
}
