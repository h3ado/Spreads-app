import { describe, expect, it } from 'vitest'
import { findRoot } from '../../src/whatif/rootfinder'

const solve = (f: (x: number) => number | null, start: number, tolerance = 1e-9, maxEvaluations?: number) =>
  findRoot(f, { start, tolerance, maxEvaluations })

describe('findRoot', () => {
  it('solves a linear function in a handful of evaluations', async () => {
    const result = await solve((x) => 3 * x - 12, 0)
    expect(result.solved).toBe(true)
    expect(result.x).toBeCloseTo(4, 9)
    expect(result.evaluations).toBeLessThan(40)
  })

  it('reports the start value when it already solves the equation', async () => {
    const result = await solve((x) => x - 5, 5)
    expect(result).toMatchObject({ solved: true, x: 5, evaluations: 1, method: 'start' })
  })

  it('solves smooth nonlinear functions', async () => {
    expect((await solve((x) => Math.exp(x) - 20, 1)).x).toBeCloseTo(Math.log(20), 8)
    expect((await solve((x) => Math.cos(x) - x, 0)).x).toBeCloseTo(0.7390851332151607, 8)
    expect((await solve((x) => x ** 3 - 2 * x - 5, 1)).x).toBeCloseTo(2.0945514815423265, 8)
  })

  it('finds the root nearest the start when there are two', async () => {
    const parabola = (x: number) => x * x - 4
    expect((await solve(parabola, 1)).x).toBeCloseTo(2, 8)
    expect((await solve(parabola, -1)).x).toBeCloseTo(-2, 8)
    expect((await solve(parabola, 10)).x).toBeCloseTo(2, 8)
    expect((await solve(parabola, -0.5)).x).toBeCloseTo(-2, 8)
    // Roots at 1 and 6: from 3 the nearer one is 1, from 4 it is 6.
    const two = (x: number) => (x - 1) * (x - 6)
    expect((await solve(two, 3)).x).toBeCloseTo(1, 8)
    expect((await solve(two, 4)).x).toBeCloseTo(6, 8)
  })

  it('reports the closest point when there is no root', async () => {
    const result = await solve((x) => x * x + 1, 3)
    expect(result.solved).toBe(false)
    expect(result.x).toBeCloseTo(0, 2)
    expect(result.residual).toBeCloseTo(1, 3)
  })

  it('reports failure for a bounded function that never reaches the target', async () => {
    const result = await solve((x) => Math.tanh(x) - 2, 0)
    expect(result.solved).toBe(false)
    expect(result.residual).toBeGreaterThanOrEqual(-3)
    expect(result.residual).toBeLessThan(-0.99)
  })

  it('finds a root that only touches zero', async () => {
    const result = await solve((x) => (x - 3) ** 2, 1, 1e-9)
    expect(result.solved).toBe(true)
    expect(result.x).toBeCloseTo(3, 3)
  })

  it('crosses a jump to reach a root beyond it', async () => {
    const tiered = (x: number) => (x < 10 ? 2 * x : 2 * x + 50) - 100
    const result = await solve(tiered, 1)
    expect(result.solved).toBe(true)
    expect(result.x).toBeCloseTo(25, 8)
  })

  it('does not mistake a jump over the target for a root', async () => {
    // Jumps from 20 to 70 at x = 10; 40 is never produced.
    const result = await solve((x) => (x < 10 ? 2 * x : 2 * x + 50) - 40, 1)
    expect(result.solved).toBe(false)
    expect(result.x).toBeCloseTo(10, 6)
  })

  it('does not mistake a pole for a root, and finds the real one', async () => {
    // 1/x - 0.5 changes sign at the pole x = 0 and has its root at 2.
    const result = await solve((x) => (x === 0 ? null : 1 / x - 0.5), -1)
    expect(result.solved).toBe(true)
    expect(result.x).toBeCloseTo(2, 8)
  })

  it('walks out of a flat region', async () => {
    const result = await solve((x) => Math.max(x, 0) - 50, -30)
    expect(result.solved).toBe(true)
    expect(result.x).toBeCloseTo(50, 8)
  })

  it('gives up on a function that is flat everywhere', async () => {
    const result = await solve(() => 7, 2)
    expect(result.solved).toBe(false)
    expect(result.residual).toBe(7)
    expect(result.x).toBe(2)
  })

  it('handles huge and tiny scales', async () => {
    const big = await solve((x) => x - 3.5e12, 1, 1e-3)
    expect(big.solved).toBe(true)
    expect(big.x / 3.5e12).toBeCloseTo(1, 12)
    const small = await solve((x) => x * 1e9 - 4.2, 0, 1e-9)
    expect(small.solved).toBe(true)
    expect(small.x * 1e9).toBeCloseTo(4.2, 8)
    const tinyRoot = await solve((x) => Math.expm1(x) - 1e-12, 1, 1e-21)
    expect(tinyRoot.solved).toBe(true)
    expect(tinyRoot.x / 1e-12).toBeCloseTo(1, 6)
  })

  it('skips places where the function is undefined', async () => {
    // Defined only for x > 0, like LN or a rate that must be positive.
    const result = await solve((x) => (x > 0 ? Math.log(x) - 3 : null), -5)
    expect(result.solved).toBe(true)
    expect(result.x).toBeCloseTo(Math.exp(3), 6)
  })

  it('returns the start when nothing can be evaluated', async () => {
    const result = await solve(() => null, 4)
    expect(result).toMatchObject({ solved: false, x: 4, residual: null, method: 'none' })
  })

  it('respects the evaluation budget', async () => {
    let calls = 0
    const result = await solve((x) => { calls++; return Math.atan(x) - 10 }, 0, 1e-9, 50)
    expect(result.solved).toBe(false)
    expect(calls).toBeLessThanOrEqual(50)
    expect(result.evaluations).toBe(calls)
  })

  it('lets the caller cancel from the progress callback', async () => {
    const run = findRoot((x) => x - 1e6, {
      start: 0,
      tolerance: 1e-9,
      onEvaluation: ({ evaluations }) => { if (evaluations === 5) throw new Error('cancelled') },
    })
    await expect(run).rejects.toThrow('cancelled')
  })

  it('awaits asynchronous functions', async () => {
    const result = await findRoot(async (x) => { await Promise.resolve(); return x * 2 - 9 }, { start: 0, tolerance: 1e-9 })
    expect(result.x).toBeCloseTo(4.5, 9)
  })
})
