import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { FileReport } from '../../src/io/xlsx/report'
import { formulaFilter } from '../../src/io/xlsx/whatif'
import { FINANCE_CALL } from '../../src/functions/finance/names'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

/**
 * Performance and risk measures (src/functions/finance/performance.ts) on the real engine,
 * headless. Expected values were computed outside the app by a separate plain-Python script
 * (statistics.stdev / NormalDist, PERCENTILE.INC written out) from the definitions, not by the
 * code under test, and pasted here.
 */

let engine: HeadlessEngine
beforeAll(() => {
  engine = createHeadlessEngine()
})
afterAll(() => engine.dispose())

const run = (...formulas: string[]) => engine.evaluateAll(formulas)
const one = async (formula: string) => (await run(formula))[0]
const close = (actual: unknown, expected: number) => {
  expect(typeof actual).toBe('number')
  expect(Math.abs((actual as number) - expected), `${actual} vs ${expected}`).toBeLessThanOrEqual(1e-10 * Math.max(1, Math.abs(expected)))
}

const column = (xs: number[]) => `{${xs.join(';')}}`
const R = column([0.012, -0.008, 0.005, 0.021, -0.015, 0.003, -0.022, 0.017, 0.009, -0.004, 0.011, -0.013])
const M = column([0.010, -0.005, 0.004, 0.015, -0.012, 0.002, -0.018, 0.012, 0.006, -0.002, 0.008, -0.010])
const V = column([100, 120, 90, 110, 130, 80, 95, 140])

describe('PERF.VOL, SHARPE, SORTINO', () => {
  it('match the reference values', async () => {
    const [vol, vol12, sharpe, sharpe0, sortino, sortino0, sortino12] = await run(
      `=PERF.VOL(${R})`, `=PERF.VOL(${R},12)`, `=PERF.SHARPE(${R},0.02)`, `=PERF.SHARPE(${R})`,
      `=PERF.SORTINO(${R},0.01)`, `=PERF.SORTINO(${R})`, `=PERF.SORTINO(${R},0,12)`,
    )
    close(vol, 0.21653469174077566)
    close(vol12, 0.04725174359457302)
    close(sharpe, 1.4593504507734918)
    close(sharpe0, 1.551714403354093)
    close(sortino, 2.29250837228299)
    close(sortino0, 2.3689008047962905)
    close(sortino12, 0.5169365358009909)
  })

  it('VOL = STDEV.S * SQRT(252); SHARPE with no risk-free = AVERAGE / STDEV.S * SQRT(252)', async () => {
    const [vol, stdev, sharpe, ratio] = await run(`=PERF.VOL(${R})`, `=STDEV.S(${R})*SQRT(252)`, `=PERF.SHARPE(${R})`, `=AVERAGE(${R})/STDEV.S(${R})*SQRT(252)`) as number[]
    expect(Math.abs(vol - stdev)).toBeLessThanOrEqual(1e-14)
    expect(Math.abs(sharpe - ratio)).toBeLessThanOrEqual(1e-12)
  })

  it('too short, flat, all blank, text and per_year <= 0', async () => {
    expect(await run(
      '=PERF.VOL({0.01})', '=PERF.SHARPE({0.01;0.01;0.01})', '=PERF.SORTINO({0.01;0.02})', '=PERF.VOL(Z1:Z5)', '=PERF.SORTINO(Z1:Z5)',
      '=PERF.VOL({0.01;"x"})', '=PERF.SHARPE({0.01;TRUE})', `=PERF.VOL(${R},0)`, `=PERF.SHARPE(${R},0,-12)`, '=PERF.VOL({0.01;0.02}/{1;0})',
    )).toEqual(['#DIV/0!', '#DIV/0!', '#DIV/0!', '#DIV/0!', '#DIV/0!', '#VALUE!', '#VALUE!', '#NUM!', '#NUM!', '#DIV/0!'])
  })

  it('skips blank cells', async () => {
    await engine.set({ A1: 0.01, A3: -0.02, A4: 0.03, A6: 0 })
    const [blanks, dense] = await run('=PERF.VOL(A1:A6)', '=PERF.VOL({0.01;-0.02;0.03;0})') as number[]
    close(blanks, 0.33045423283716613)
    close(dense, blanks)
    close(await one('=PERF.SHARPE(A1:A6,0,12)'), 0.8320502943378436)
    close(await one('=PERF.SORTINO(A1:A6,0,12)'), 1.7320508075688767)
  })
})

describe('drawdowns', () => {
  it('MAXDRAWDOWN is the largest fall from a running peak, negative', async () => {
    close(await one(`=PERF.MAXDRAWDOWN(${V})`), -0.3846153846153846)
    expect(await run('=PERF.MAXDRAWDOWN({100,120,90,110})', '=PERF.MAXDRAWDOWN({1;2;3})', '=PERF.MAXDRAWDOWN({5})')).toEqual([-0.25, 0, 0])
  })

  it('DRAWDOWN spills one row per value, blanks kept', async () => {
    const dd = await engine.evaluateArray(`=PERF.DRAWDOWN(${V})`)
    const expected = [0.0, 0.0, -0.25, -0.08333333333333337, 0.0, -0.3846153846153846, -0.2692307692307693, 0.0]
    expect(dd).toHaveLength(8)
    dd.forEach((row, i) => close(row[0], expected[i]))
    await engine.set({ C1: 100, C3: 50, C4: 75 })
    expect(await engine.evaluateArray('=PERF.DRAWDOWN(C1:C4)')).toEqual([[0], [null], [-0.5], [-0.25]])
    expect(await one(`=MIN(PERF.DRAWDOWN(${V}))=PERF.MAXDRAWDOWN(${V})`)).toBe(true)
  })

  it('no values is #N/A; a non-positive peak #NUM!; text #VALUE!', async () => {
    expect(await run('=PERF.MAXDRAWDOWN(Z1:Z3)', '=PERF.DRAWDOWN(Z1:Z3)', '=PERF.MAXDRAWDOWN({0;1})', '=PERF.MAXDRAWDOWN({1;"a"})'))
      .toEqual(['#N/A', '#N/A', '#NUM!', '#VALUE!'])
    expect(await engine.evaluateArray('=PERF.DRAWDOWN({-1;2;1})')).toEqual([['#NUM!'], [0], [-0.5]])
  })
})

describe('PERF.BETA', () => {
  it('sample covariance / sample variance, same as SLOPE', async () => {
    const [beta, slope] = await run(`=PERF.BETA(${R},${M})`, `=SLOPE(${R},${M})`) as number[]
    close(beta, 1.3141805830738749)
    close(slope, beta)
    close(await one('=PERF.BETA({0.02;-0.01;0.03;0.01},{0.01;-0.01;0.02;0})'), 1.3)
  })

  it('skips pairs with a blank; different sizes #VALUE!; too short or flat market #DIV/0!', async () => {
    await engine.set({ E1: 0.02, E2: -0.01, E3: 0.5, E4: 0.03, E5: 0.01, F1: 0.01, F2: -0.01, F4: 0.02, F5: 0, F6: 0.7 })
    close(await one('=PERF.BETA(E1:E6,F1:F6)'), 1.3)
    expect(await run('=PERF.BETA({1;2;3},{1;2})', '=PERF.BETA({1},{2})', '=PERF.BETA({1;2;3},{1;1;1})', '=PERF.BETA({1;"x"},{1;2})'))
      .toEqual(['#VALUE!', '#DIV/0!', '#DIV/0!', '#VALUE!'])
  })
})

describe('PERF.VAR and PERF.CVAR', () => {
  it('historical and normal methods, as positive losses', async () => {
    const [h95, h90, n95, n99, c95, c80, cn95, defaults] = await run(
      `=PERF.VAR(${R})`, `=PERF.VAR(${R},0.9,"hist")`, `=PERF.VAR(${R},0.95,"normal")`, `=PERF.VAR(${R},0.99,"NORMAL")`,
      `=PERF.CVAR(${R})`, `=PERF.CVAR(${R},0.8)`, `=PERF.CVAR(${R},0.95,"normal")`, `=PERF.VAR(${R},,)`,
    )
    close(h95, 0.018149999999999996)
    close(h90, 0.0148)
    close(n95, 0.021103133741326566)
    close(n99, 0.030398990215029613)
    close(c95, 0.022)
    close(c80, 0.016666666666666666)
    close(cn95, 0.026802901546054577)
    close(defaults, 0.018149999999999996)
  })

  it('hist VaR = -PERCENTILE.INC; normal VaR uses NORM.S.INV; CVaR >= VaR', async () => {
    const [hist, percentile, normal, formula, cvar, cvarNormal] = await run(
      `=PERF.VAR(${R},0.9)`, `=-PERCENTILE.INC(${R},0.1)`,
      `=PERF.VAR(${R},0.95,"normal")`, `=-(AVERAGE(${R})+NORM.S.INV(0.05)*STDEV.S(${R}))`,
      `=PERF.CVAR(${R},0.9)-PERF.VAR(${R},0.9)`, `=PERF.CVAR(${R},0.95,"normal")-PERF.VAR(${R},0.95,"normal")`,
    ) as number[]
    close(hist, percentile)
    close(normal, formula)
    expect(cvar).toBeGreaterThanOrEqual(0)
    expect(cvarNormal).toBeGreaterThan(0)
  })

  it('bad confidence #NUM!, unknown method #VALUE!, empty #N/A, one value for normal #DIV/0!', async () => {
    expect(await run(
      `=PERF.VAR(${R},1)`, `=PERF.CVAR(${R},0)`, `=PERF.VAR(${R},0.95,"monte")`, `=PERF.CVAR(${R},0.95,"x")`,
      '=PERF.VAR(Z1:Z4)', '=PERF.CVAR(Z1:Z4)', '=PERF.VAR({0.01},0.95,"normal")', '=PERF.VAR({0.01;"x"})',
    )).toEqual(['#NUM!', '#NUM!', '#VALUE!', '#VALUE!', '#N/A', '#N/A', '#DIV/0!', '#VALUE!'])
    expect(await one('=PERF.VAR({-0.05})')).toBe(0.05)
  })
})

describe('export and names', () => {
  it('FINANCE_CALL matches dotted TA/PERF names, every dot literal', () => {
    for (const text of ['=TA.SMA(A1:A9,3)', '=1+perf.var(A1:A9)', '=PERF.MAXDRAWDOWN (A1:A9)', '=INDEX(TA.MACD(A1:A50),50,3)']) expect(FINANCE_CALL.test(text), text).toBe(true)
    // A dot in a name must not match any character.
    for (const text of ['=TAXSMA(A1:A9,3)', '=PERFXVAR(A1:A9)', '=XTA.SMA(A1)', '=BSXPRICE(1)', '=YEARFRACXCONV(1,2)']) expect(FINANCE_CALL.test(text), text).toBe(false)
  })

  it('.xlsx export writes TA/PERF cells as values', () => {
    const report = new FileReport()
    const filter = formulaFilter(report)
    expect(filter('=TA.SMA(A1:A20,5)')).toBeNull()
    expect(filter('=INDEX(TA.MACD(A1:A50),50,3)')).toBeNull()
    expect(filter('=PERF.VAR(B2:B253,0.99,"normal")*1000000')).toBeNull()
    expect(filter('=perf.drawdown(B2:B9)')).toBeNull()
    expect(filter('=VAR(B2:B9)')).toBe('=VAR(B2:B9)')
    expect(filter('="TA.SMA(1,2)"')).toBe('="TA.SMA(1,2)"')
  })
})
