import type { Injector } from '@univerjs/presets'
import { FunctionType, IFunctionService } from '@univerjs/engine-formula'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { customFunctionDescriptions } from '../../src/functions'
import { couponSchedule } from '../../src/functions/coupons'
import { financeFunctions } from '../../src/functions/finance'
import { FINANCE_FUNCTION_NAMES } from '../../src/functions/finance/names'
import { FileReport } from '../../src/io/xlsx/report'
import { knownFunctions } from '../../src/lint/context'
import { lintFormula } from '../../src/lint/engine'
import { formulaFilter } from '../../src/io/xlsx/whatif'
import { createHeadlessEngine, type CellValue, type HeadlessEngine } from '../parity/engine'
import { serial } from '../parity/cases/types'

/**
 * The app's own finance functions (src/functions/finance) on the real engine, headless.
 * Expected values are textbook figures or closed forms computed here, not by the code under test.
 */

let engine: HeadlessEngine
beforeAll(() => {
  engine = createHeadlessEngine()
})
afterAll(() => engine.dispose())

/** Evaluates formulas in one recalculation. */
async function run(...formulas: string[]): Promise<CellValue[]> {
  return engine.evaluateAll(formulas)
}
async function one(formula: string): Promise<CellValue> {
  return (await run(formula))[0]
}
const D = (y: number, m: number, d: number) => `DATE(${y},${m},${d})`

describe('registration', () => {
  it('registers every finance function with the engine, so linting and the AI tools know them', () => {
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    const executors = injector.get(IFunctionService).getExecutors()
    for (const name of FINANCE_FUNCTION_NAMES) expect(executors.has(name), name).toBe(true)
  })

  it('passes the formula linter\'s unknown-function rule, which reads the engine\'s registry', () => {
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    const functions = knownFunctions(injector)
    const context = { row: 0, column: 5, sheet: 'Sheet1', cell: () => null, cellOn: () => null, functions, names: new Set<string>() }
    const text = '=BS.PRICE("call",A1,100,1,0.2,0.05)+XIRR.ROBUST(A1:A3,B1:B3)+cagr.range(C1:C9)+YEARFRAC.CONV(A1,A2,"ACT/360")'
    expect(lintFormula(text, context).filter((p) => p.rule === 'unknown-function')).toEqual([])
    expect(lintFormula('=BS.PRICEX(1)', context).filter((p) => p.rule === 'unknown-function')).toHaveLength(1)
  })

  it('keeps the export name list in step with the registry, each with Financial help', () => {
    expect([...FINANCE_FUNCTION_NAMES].sort()).toEqual(financeFunctions.map(([, name]) => String(name)).sort())
    const described = new Map(customFunctionDescriptions.map((d) => [d.functionName, d]))
    for (const name of FINANCE_FUNCTION_NAMES) expect(described.get(name)?.functionType, name).toBe(FunctionType.Financial)
  })

  it('exports their cells to .xlsx as values, and leaves Excel functions with similar names alone', () => {
    const report = new FileReport()
    const filter = formulaFilter(report)
    expect(filter('=BS.PRICE("call",100,100,1,0.2,0.05)*2')).toBeNull()
    expect(filter('=1+xirr.robust(A1:A3,B1:B3)')).toBeNull()
    expect(filter('=XIRR(A1:A3,B1:B3)')).toBe('=XIRR(A1:A3,B1:B3)')
    expect(filter('=PRICE(A1,A2,0.05,0.06,100,2)')).toBe('=PRICE(A1,A2,0.05,0.06,100,2)')
    expect(filter('="CAGR(1,2,3)"')).toBe('="CAGR(1,2,3)"')
    expect(report.items[0].message).toMatch(/finance functions/)
  })
})

describe('Black-Scholes', () => {
  // Hull's standard example: S = K = 100, T = 1, sigma = 20%, r = 5%.
  const args = '100,100,1,0.2,0.05'

  it('prices and Greeks match the textbook figures', async () => {
    const [call, put, delta, gamma, vega, theta, rho, putDelta] = await run(
      `=BS.PRICE("call",${args})`, `=BS.PRICE("put",${args})`, `=BS.DELTA("call",${args})`, `=BS.GAMMA("call",${args})`,
      `=BS.VEGA("call",${args})`, `=BS.THETA("call",${args})`, `=BS.RHO("call",${args})`, `=BS.DELTA("put",${args})`,
    )
    expect(call).toBeCloseTo(10.4506, 4)
    expect(put).toBeCloseTo(5.5735, 4)
    expect(delta).toBeCloseTo(0.6368, 4)
    expect(gamma).toBeCloseTo(0.018762, 6)
    expect(vega).toBeCloseTo(0.37524, 4) // per vol point
    expect(theta).toBeCloseTo(-6.4140, 4) // per year
    expect(rho).toBeCloseTo(0.53232, 4) // per 1%
    expect(putDelta).toBeCloseTo(0.6368 - 1, 4)
  })

  it('satisfies put-call parity, with and without a dividend yield', async () => {
    for (const [s, k, t, v, r, q] of [[100, 100, 1, 0.2, 0.05, 0], [120, 100, 0.5, 0.35, 0.03, 0.02], [80, 95, 2, 0.15, -0.01, 0.04]]) {
      const a = `${s},${k},${t},${v},${r},${q}`
      const [c, p, dc, dp, gc, gp, vc, vp, tc, tp, rc, rp] = (await run(
        `=BS.PRICE("call",${a})`, `=BS.PRICE("put",${a})`, `=BS.DELTA("c",${a})`, `=BS.DELTA("p",${a})`,
        `=BS.GAMMA("call",${a})`, `=BS.GAMMA("put",${a})`, `=BS.VEGA("call",${a})`, `=BS.VEGA("put",${a})`,
        `=BS.THETA("CALL",${a})`, `=BS.THETA("Put",${a})`, `=BS.RHO("call",${a})`, `=BS.RHO("put",${a})`,
      )) as number[]
      const spotPv = s * Math.exp(-q * t)
      const strikePv = k * Math.exp(-r * t)
      expect(c - p).toBeCloseTo(spotPv - strikePv, 10)
      expect(dc - dp).toBeCloseTo(Math.exp(-q * t), 10)
      expect(gc).toBeCloseTo(gp, 12)
      expect(vc).toBeCloseTo(vp, 12)
      expect(tc - tp).toBeCloseTo(-r * strikePv + q * spotPv, 10)
      expect(rc - rp).toBeCloseTo((t * strikePv) / 100, 10)
    }
  })

  it('Greeks are the derivatives of the price (finite differences)', async () => {
    const h = 1e-4
    const p = (s: number, t: number, v: number, r: number) => `=BS.PRICE("put",${s},105,${t},${v},${r},0.01)`
    const base = [100, 0.75, 0.25, 0.04]
    const [delta, gamma, vega, theta, rho, ...prices] = (await run(
      '=BS.DELTA("put",100,105,0.75,0.25,0.04,0.01)', '=BS.GAMMA("put",100,105,0.75,0.25,0.04,0.01)',
      '=BS.VEGA("put",100,105,0.75,0.25,0.04,0.01)', '=BS.THETA("put",100,105,0.75,0.25,0.04,0.01)',
      '=BS.RHO("put",100,105,0.75,0.25,0.04,0.01)',
      p(100 + h, 0.75, 0.25, 0.04), p(100 - h, 0.75, 0.25, 0.04), p(100, 0.75, 0.25, 0.04),
      p(100, 0.75, 0.25 + h, 0.04), p(100, 0.75, 0.25 - h, 0.04),
      p(100, 0.75 + h, 0.25, 0.04), p(100, 0.75 - h, 0.25, 0.04),
      p(100, 0.75, 0.25, 0.04 + h), p(100, 0.75, 0.25, 0.04 - h),
    )) as number[]
    const [sUp, sDown, mid, vUp, vDown, tUp, tDown, rUp, rDown] = prices
    expect(base.length).toBe(4)
    expect(delta).toBeCloseTo((sUp - sDown) / (2 * h), 6)
    expect(gamma).toBeCloseTo((sUp - 2 * mid + sDown) / (h * h), 4)
    expect(vega).toBeCloseTo((vUp - vDown) / (2 * h) / 100, 7)
    expect(theta).toBeCloseTo(-(tUp - tDown) / (2 * h), 5) // time passing shortens the expiry
    expect(rho).toBeCloseTo((rUp - rDown) / (2 * h) / 100, 7)
  })

  it('gives theta per day with days_per_year', async () => {
    const [year, day] = (await run(`=BS.THETA("call",${args})`, `=BS.THETA("call",${args},0,365)`)) as number[]
    expect(day).toBeCloseTo(year / 365, 14)
  })

  it('implied volatility round-trips the price', async () => {
    const cases: Array<[string, number, number, number, number, number, number]> = [
      ['call', 100, 100, 1, 0.2, 0.05, 0], ['put', 100, 100, 1, 0.2, 0.05, 0], ['call', 100, 130, 0.25, 0.45, 0.02, 0.01],
      ['put', 100, 70, 2, 0.6, 0.03, 0.02], ['call', 50, 45, 0.1, 0.3, 0.05, 0],
    ]
    for (const [type, s, k, t, v, r, q] of cases) {
      const price = await one(`=BS.PRICE("${type}",${s},${k},${t},${v},${r},${q})`)
      expect(await one(`=BS.IMPLIEDVOL("${type}",${price},${s},${k},${t},${r},${q})`)).toBeCloseTo(v, 8)
    }
  })

  it('reports bad arguments and impossible prices', async () => {
    expect(await run(
      `=BS.PRICE("straddle",${args})`, '=BS.PRICE("call",0,100,1,0.2,0.05)', '=BS.PRICE("call",100,100,0,0.2,0.05)',
      '=BS.PRICE("call",100,100,1,0,0.05)', '=BS.PRICE("call",100,"x",1,0.2,0.05)', `=BS.THETA("call",${args},0,0)`,
      '=BS.IMPLIEDVOL("call",101,100,100,1,0.05)', '=BS.IMPLIEDVOL("call",4.8,100,100,1,0.05)', '=BS.IMPLIEDVOL("put",0,100,100,1,0.05)',
    )).toEqual(['#VALUE!', '#NUM!', '#NUM!', '#NUM!', '#VALUE!', '#NUM!', '#NUM!', '#NUM!', '#NUM!'])
  })
})

describe('DAYCOUNT and YEARFRAC.CONV', () => {
  it('30/360 US applies the February month-end rules', async () => {
    const conv = '"30/360 US"'
    expect(await run(
      `=DAYCOUNT(${D(2007, 1, 31)},${D(2007, 2, 28)},${conv})`,
      `=DAYCOUNT(${D(2007, 2, 28)},${D(2007, 3, 31)},${conv})`,
      `=DAYCOUNT(${D(2007, 2, 28)},${D(2008, 2, 29)},${conv})`,
      `=DAYCOUNT(${D(2008, 2, 29)},${D(2009, 2, 28)},${conv})`,
      `=DAYCOUNT(${D(2007, 1, 30)},${D(2007, 3, 31)},${conv})`,
      `=DAYCOUNT(${D(2007, 1, 15)},${D(2007, 3, 31)},${conv})`,
    )).toEqual([28, 30, 360, 360, 60, 76])
    // Same as Excel's YEARFRAC basis 0.
    const [a, b] = await run(`=YEARFRAC.CONV(${D(2007, 2, 28)},${D(2008, 3, 31)},${conv})`, `=YEARFRAC(${D(2007, 2, 28)},${D(2008, 3, 31)},0)`)
    expect(a).toBe(b)
  })

  it('30E/360 and 30E/360 ISDA differ at month ends', async () => {
    expect(await run(
      `=DAYCOUNT(${D(2007, 2, 28)},${D(2007, 3, 31)},"30E/360")`,
      `=DAYCOUNT(${D(2007, 1, 31)},${D(2007, 3, 31)},"30E/360")`,
      `=DAYCOUNT(${D(2007, 2, 28)},${D(2007, 3, 31)},"30E/360 ISDA")`,
      `=DAYCOUNT(${D(2007, 8, 31)},${D(2008, 2, 29)},"30E/360 ISDA")`,
      `=DAYCOUNT(${D(2007, 8, 31)},${D(2008, 2, 29)},"30E/360 ISDA",,TRUE)`,
    )).toEqual([32, 60, 30, 180, 179])
  })

  it('ACT conventions over a leap year match the ISDA examples', async () => {
    // ISDA's 2003-11-01 to 2004-05-01 example: ISDA 61/365 + 121/366, ICMA 182/(2*182).
    const span = `${D(2003, 11, 1)},${D(2004, 5, 1)}`
    const [isda, icma, act360, act365, days] = (await run(
      `=YEARFRAC.CONV(${span},"ACT/ACT ISDA")`, `=YEARFRAC.CONV(${span},"ACT/ACT ICMA",2)`,
      `=YEARFRAC.CONV(${span},"ACT/360")`, `=YEARFRAC.CONV(${span},"act/365f")`, `=DAYCOUNT(${span},"ACT/ACT ISDA")`,
    )) as number[]
    expect(isda).toBeCloseTo(61 / 365 + 121 / 366, 14)
    expect(isda).toBeCloseTo(0.49772, 5)
    expect(icma).toBeCloseTo(0.5, 14)
    expect(act360).toBeCloseTo(182 / 360, 14)
    expect(act365).toBeCloseTo(182 / 365, 14)
    expect(days).toBe(182)
    // Short and long first periods (ISDA examples 2 and 3, annual): 150/365 and 334/365 under both.
    const [short, long] = (await run(
      `=YEARFRAC.CONV(${D(1999, 2, 1)},${D(1999, 7, 1)},"ACT/ACT ICMA",1)`,
      `=YEARFRAC.CONV(${D(2002, 8, 15)},${D(2003, 7, 15)},"ACT/ACT ICMA",1)`,
    )) as number[]
    expect(short).toBeCloseTo(150 / 365, 14)
    expect(long).toBeCloseTo(334 / 365, 14)
    // A period across a whole leap year: ISDA counts it at 366.
    expect(await one(`=YEARFRAC.CONV(${D(2008, 1, 1)},${D(2009, 1, 1)},"ACT/ACT ISDA")`)).toBeCloseTo(1, 14)
  })

  it('BUS/252 counts weekdays from start (counted) to end (not), less holidays', async () => {
    // BD3 stays empty: blank cells in the holiday range are skipped.
    await engine.set({ BD1: serial(2024, 1, 1), BD2: serial(2024, 1, 6) })
    expect(await run(
      `=DAYCOUNT(${D(2024, 1, 1)},${D(2024, 1, 15)},"BUS/252")`,
      `=DAYCOUNT(${D(2024, 1, 1)},${D(2024, 1, 15)},"BUS/252",BD1:BD3)`,
      `=DAYCOUNT(${D(2024, 1, 15)},${D(2024, 1, 1)},"BUS/252")`,
    )).toEqual([10, 9, -10])
    expect(await one(`=YEARFRAC.CONV(${D(2024, 1, 1)},${D(2024, 1, 15)},"BUS/252",,BD1:BD3)`)).toBeCloseTo(9 / 252, 14)
  })

  it('negative spans, text dates and errors', async () => {
    expect(await run(
      `=YEARFRAC.CONV(${D(2004, 5, 1)},${D(2003, 11, 1)},"ACT/360")`,
      '=DAYCOUNT("2024-01-31","2024-03-31","30E/360")',
      `=DAYCOUNT(${D(2024, 1, 1)},${D(2024, 2, 1)},"ACT/366")`,
      `=YEARFRAC.CONV(${D(2024, 1, 1)},${D(2024, 2, 1)},"ACT/ACT ICMA",5)`,
      `=DAYCOUNT(-1,${D(2024, 2, 1)},"ACT/360")`,
    )).toEqual([-182 / 360, 60, '#VALUE!', '#NUM!', '#NUM!'])
  })
})

describe('BOND.CONVEXITY', () => {
  it('matches the textbook figure for a bond on a coupon date', async () => {
    // 3-year 10% annual bond at a 10% yield: sum t(t+1) CF / 1.1^(t+2) / P with P = 100.
    const expected = ((2 * 10) / 1.1 ** 3 + (6 * 10) / 1.1 ** 4 + (12 * 110) / 1.1 ** 5) / 100
    expect(await one(`=BOND.CONVEXITY(${D(2020, 1, 1)},${D(2023, 1, 1)},0.1,0.1,1,1)`)).toBeCloseTo(expected, 12)
  })

  it('is the second derivative of PRICE, as MDURATION is the first (same coupon times)', async () => {
    const h = 1e-4
    for (const [basis, f] of [[0, 2], [1, 2], [3, 4], [1, 1]]) {
      const dates = `${D(2011, 3, 15)},${D(2019, 8, 30)}`
      const price = (y: number) => `=PRICE(${dates},0.06,${y},100,${f},${basis})`
      const [convexity, mduration, up, mid, down, e, a] = (await run(
        `=BOND.CONVEXITY(${dates},0.06,0.07,${f},${basis})`, `=MDURATION(${dates},0.06,0.07,${f},${basis})`,
        price(0.07 + h), price(0.07), price(0.07 - h), `=COUPDAYS(${dates},${f},${basis})`, `=COUPDAYBS(${dates},${f},${basis})`,
      )) as number[]
      const dirty = mid + ((100 * 0.06) / f) * (a / e) // PRICE is clean; the accrued interest does not depend on the yield
      expect(mduration).toBeCloseTo(-(up - down) / (2 * h) / dirty, 5)
      expect(convexity).toBeCloseTo((up - 2 * mid + down) / (h * h) / dirty, 2)
    }
  })

  it('checks its arguments as DURATION does', async () => {
    expect(await run(
      `=BOND.CONVEXITY(${D(2020, 1, 1)},${D(2023, 1, 1)},0.1,0.1,3)`,
      `=BOND.CONVEXITY(${D(2023, 1, 1)},${D(2020, 1, 1)},0.1,0.1,1)`,
      `=BOND.CONVEXITY(${D(2020, 1, 1)},${D(2023, 1, 1)},-0.1,0.1,1)`,
      `=BOND.CONVEXITY(${D(2020, 1, 1)},${D(2023, 1, 1)},0.1,0.1,1,5)`,
      `=BOND.CONVEXITY(${D(2020, 1, 1)},${D(2023, 1, 1)},"a",0.1,1)`,
    )).toEqual(['#NUM!', '#NUM!', '#NUM!', '#NUM!', '#VALUE!'])
  })
})

describe('CAGR, payback, WACC, CAPM', () => {
  it('CAGR and CAGR.RANGE', async () => {
    const [cagr, rri, range, dated, skip] = (await run(
      '=CAGR(100,150,3)', '=RRI(3,100,150)', '=CAGR.RANGE({100,110,121})',
      `=CAGR.RANGE({100,105,121},{${serial(2008, 1, 1)},${serial(2008, 6, 1)},${serial(2009, 12, 31)}})`,
      '=CAGR.RANGE({"",100,"n/a",121,""})',
    )) as number[]
    expect(cagr).toBeCloseTo(1.5 ** (1 / 3) - 1, 14)
    expect(cagr).toBeCloseTo(rri, 14)
    expect(range).toBeCloseTo(0.1, 14)
    expect(dated).toBeCloseTo(0.1, 14) // 730 days = 2 years of 365
    expect(skip).toBeCloseTo(0.21, 14) // two values one period apart
    expect(await run('=CAGR(0,150,3)', '=CAGR(100,-1,3)', '=CAGR(100,150,0)', '=CAGR.RANGE({100})', '=CAGR.RANGE({100,121},{1,2,3})'))
      .toEqual(['#NUM!', '#NUM!', '#NUM!', '#NUM!', '#NUM!'])
  })

  it('PAYBACK and DISCOUNTED.PAYBACK interpolate within the period', async () => {
    const [simple, exact, discounted, same, zero] = (await run(
      '=PAYBACK({-100,60,60})', '=PAYBACK({-100,50,50,50})', '=DISCOUNTED.PAYBACK({-100,60,60},0.1)',
      '=PAYBACK({-100,60,60},0.1)', '=PAYBACK({100,-50})',
    )) as number[]
    expect(simple).toBeCloseTo(1 + 40 / 60, 14)
    expect(exact).toBe(2)
    // Discounted flows 54.545 and 49.587: 1 + 45.4545 / 49.5868.
    expect(discounted).toBeCloseTo(1 + (100 - 60 / 1.1) / (60 / 1.21), 12)
    expect(same).toBe(discounted)
    expect(zero).toBe(0)
    expect(await run('=PAYBACK({-100,10,10})', '=DISCOUNTED.PAYBACK({-100,60,50},0.2)', '=PAYBACK({-100,"x"})', '=PAYBACK({-100,60},-1)'))
      .toEqual(['#N/A', '#N/A', '#VALUE!', '#NUM!'])
  })

  it('WACC and CAPM', async () => {
    const [w, capm] = (await run('=WACC(600,400,0.1,0.05,0.25)', '=CAPM(0.04,1.2,0.055)')) as number[]
    expect(w).toBeCloseTo(0.6 * 0.1 + 0.4 * 0.05 * 0.75, 15)
    expect(capm).toBeCloseTo(0.04 + 1.2 * 0.055, 15)
    expect(await run('=WACC(0,0,0.1,0.05,0.25)', '=WACC(-1,400,0.1,0.05,0.25)', '=CAPM("a",1,0.05)')).toEqual(['#DIV/0!', '#NUM!', '#VALUE!'])
  })
})

describe('XIRR.ROBUST', () => {
  // 365 days apart (2009-2012), so yearly flows discount by whole years.
  const dates = (n: number) => [serial(2009, 1, 1), serial(2010, 1, 1), serial(2011, 1, 1), serial(2012, 1, 1), serial(2013, 1, 1)].slice(0, n).join(',')

  it('equals XIRR wherever XIRR converges', async () => {
    const flows = ['-10000,2750,4250,3250,2750', '-1000,500,600', '100,-300,205', '-1000,0,0,0,1', '-100,240,-143.5', '-1,0,0,0,1000000']
    for (const f of flows) {
      const n = f.split(',').length
      const [xirr, robust] = (await run(`=XIRR({${f}},{${dates(n)}})`, `=XIRR.ROBUST({${f}},{${dates(n)}})`)) as number[]
      expect(typeof xirr).toBe('number')
      expect(Math.abs(robust - xirr)).toBeLessThan(1e-7 * Math.max(1, Math.abs(xirr)))
    }
  })

  it('finds the rate where Newton\'s method fails (large negative final flow)', async () => {
    const f = '-100,103,27,161,-183'
    const [xirr, robust] = await run(`=XIRR({${f}},{${dates(5)}},2)`, `=XIRR.ROBUST({${f}},{${dates(5)}},2)`)
    expect(xirr).toBe('#NUM!')
    expect(typeof robust).toBe('number')
    const npv = await one(`=XNPV(${robust},{${f}},{${dates(5)}})`)
    expect(Math.abs(npv as number)).toBeLessThan(1e-8)
  })

  it('returns the root nearest the guess when there are two', async () => {
    // -100 + 230/(1+r) - 132/(1+r)^2 = 0 at r = 10% and r = 20%.
    const f = '-100,230,-132'
    const [low, high, nearHigh] = (await run(
      `=XIRR.ROBUST({${f}},{${dates(3)}},0.05)`, `=XIRR.ROBUST({${f}},{${dates(3)}},0.25)`, `=XIRR.ROBUST({${f}},{${dates(3)}},5)`,
    )) as number[]
    expect(low).toBeCloseTo(0.1, 9)
    expect(high).toBeCloseTo(0.2, 9)
    expect(nearHigh).toBeCloseTo(0.2, 9)
  })

  it('checks its arguments as XIRR does', async () => {
    expect(await run(
      `=XIRR.ROBUST({-100,50,50,50,-60},{${dates(5)}})`, // never changes sign
      `=XIRR.ROBUST({100,50},{${dates(2)}})`,
      `=XIRR.ROBUST({-100,110},{${dates(3)}})`,
      `=XIRR.ROBUST({-100,110},{${serial(2009, 1, 1)},${serial(2008, 1, 1)}})`,
      `=XIRR.ROBUST({-100,"x"},{${dates(2)}})`,
      `=XIRR.ROBUST({-100,110},{${dates(2)}},-1)`,
    )).toEqual(['#NUM!', '#NUM!', '#NUM!', '#NUM!', '#VALUE!', '#NUM!'])
  })
})

describe('coupon schedule', () => {
  it('lays coupons back from maturity by EDATE, on month ends when maturity is one', () => {
    expect(couponSchedule(serial(2011, 3, 15), serial(2013, 8, 30), 2)).toEqual({ pcd: serial(2011, 2, 28), ncd: serial(2011, 8, 30), count: 5 })
    expect(couponSchedule(serial(2011, 2, 28), serial(2016, 2, 29), 2)).toEqual({ pcd: serial(2011, 2, 28), ncd: serial(2011, 8, 31), count: 10 })
    expect(couponSchedule(serial(2011, 5, 30), serial(2015, 11, 30), 2)).toEqual({ pcd: serial(2010, 11, 30), ncd: serial(2011, 5, 31), count: 10 })
    expect(couponSchedule(serial(2011, 11, 14), serial(2011, 11, 15), 4)).toEqual({ pcd: serial(2011, 8, 15), ncd: serial(2011, 11, 15), count: 1 })
    // A long bond: the estimate of the period count lands on the right coupon.
    expect(couponSchedule(serial(2000, 6, 30), serial(2100, 6, 30), 4).count).toBe(400)
  })
})
