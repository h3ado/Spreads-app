import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Average } from '../../src/functions/average'
import { builtin, isBuiltin } from '../../src/functions/builtin'
import { Db, finalPartialPeriod } from '../../src/functions/db'
import { Dollar } from '../../src/functions/dollar'
import { Gamma, TDist } from '../../src/functions/gamma'
import { Linest } from '../../src/functions/linest'
import { gamma, logGamma } from '../../src/functions/numeric'
import { Power } from '../../src/functions/power'
import { ValueToText } from '../../src/functions/valuetotext'
import { actualActualOverYears, YearFrac } from '../../src/functions/yearfrac'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { array, bool, column, empty, err, ErrorType, num, plain, str } from './support'

/**
 * Corrections to Univer functions. Each class extends Univer's own, so calling it
 * directly exercises both the correction and the behaviour it must leave alone.
 */

describe('builtin()', () => {
  it('finds Univer classes and fails loudly for a name Univer lacks', () => {
    expect(isBuiltin('SUM')).toBe(true)
    expect(isBuiltin('NOT.A.FUNCTION')).toBe(false)
    expect(plain(new (builtin('SUM'))('SUM').calculate(num(1), num(2)))).toBe(3)
    expect(() => builtin('NOT.A.FUNCTION')).toThrow(/does not implement/)
  })
})

describe('AVERAGE', () => {
  const average = new Average('AVERAGE')

  it('returns the error found inside a range, not #VALUE!', () => {
    expect(plain(average.calculate(column([5, 15, err(ErrorType.DIV_BY_ZERO), 25])))).toBe(ErrorType.DIV_BY_ZERO)
    expect(plain(average.calculate(num(1), array([[err(ErrorType.NA), err(ErrorType.REF)]])))).toBe(ErrorType.NA)
  })

  it('still averages, skipping text and blanks in ranges', () => {
    expect(plain(average.calculate(column([5, 15, 25, 35])))).toBe(20)
    expect(plain(average.calculate(column([10, 'text', null, 20])))).toBe(15)
    expect(plain(average.calculate(num(1), num(2), num(6)))).toBe(3)
    expect(plain(average.calculate(column(['a', 'b'])))).toBe(ErrorType.DIV_BY_ZERO)
  })
})

describe('DOLLAR', () => {
  const dollar = new Dollar('DOLLAR')

  it('has no trailing space', () => {
    expect(plain(dollar.calculate(num(1234.567), num(2)))).toBe('$1,234.57')
    expect(plain(dollar.calculate(num(99.888)))).toBe('$99.89')
    expect(plain(dollar.calculate(num(-1234.567), num(-2)))).toBe('($1,200)')
    expect(plain(dollar.calculate(array([[1, -2]]), num(0)))).toEqual([['$1', '($2)']])
  })

  it('keeps Univer\'s errors', () => {
    expect(plain(dollar.calculate(str('abc')))).toBe(ErrorType.VALUE)
    expect(plain(dollar.calculate(err(ErrorType.NA)))).toBe(ErrorType.NA)
  })
})

describe('DB', () => {
  const db = new Db('DB')

  it('depreciates the remaining months in period life + 1', () => {
    expect(finalPartialPeriod(1_000_000, 100_000, 6, 7)).toBeCloseTo(15845.098473848071, 6)
    expect(plain(db.calculate(num(1_000_000), num(100_000), num(6), num(7), num(7)))).toBeCloseTo(15845.098473848071, 6)
  })

  it('leaves every other period to Univer, including its errors', () => {
    expect(plain(db.calculate(num(1_000_000), num(100_000), num(6), num(1), num(7)))).toBeCloseTo(186083.33333333334, 6)
    expect(plain(db.calculate(num(1_000_000), num(100_000), num(6), num(6), num(7)))).toBeCloseTo(55841.75673602846, 6)
    expect(plain(db.calculate(num(10_000), num(1000), num(5), num(1)))).toBe(3690)
    // With a full first year there is no extra period.
    expect(plain(db.calculate(num(10_000), num(1000), num(5), num(6)))).toBe(ErrorType.NUM)
    expect(plain(db.calculate(num(10_000), num(1000), num(5), num(8), num(6)))).toBe(ErrorType.NUM)
    expect(plain(db.calculate(str('x'), num(1000), num(5), num(1)))).toBe(ErrorType.VALUE)
  })
})

describe('VALUETOTEXT', () => {
  const valueToText = new ValueToText('VALUETOTEXT')

  it('always returns text', () => {
    expect(plain(valueToText.calculate(num(12)))).toBe('12')
    expect(plain(valueToText.calculate(num(0.1 + 0.2)))).toBe('0.3')
    expect(plain(valueToText.calculate(bool(true)))).toBe('TRUE')
    expect(plain(valueToText.calculate(str('a "b"')))).toBe('a "b"')
    expect(plain(valueToText.calculate(empty()))).toBe('')
    expect(plain(valueToText.calculate(err(ErrorType.NA)))).toBe('#N/A')
    expect(valueToText.calculate(num(12)).isString()).toBe(true)
  })

  it('quotes text in strict format and rejects other formats', () => {
    expect(plain(valueToText.calculate(str('a "b"'), num(1)))).toBe('"a ""b"""')
    expect(plain(valueToText.calculate(num(12), num(1)))).toBe('12')
    expect(plain(valueToText.calculate(num(12), num(2)))).toBe(ErrorType.VALUE)
    expect(plain(valueToText.calculate(array([[1, 'x']]), num(1)))).toEqual([['1', '"x"']])
  })
})

describe('POWER', () => {
  const power = new Power('POWER')

  it('takes odd roots of negative numbers', () => {
    expect(plain(power.calculate(num(-8), num(1 / 3)))).toBeCloseTo(-2, 12)
    expect(plain(power.calculate(num(-32), num(0.2)))).toBeCloseTo(-2, 12)
    expect(plain(power.calculate(num(-8), num(-1 / 3)))).toBeCloseTo(-0.5, 12)
  })

  it('still rejects even roots and other fractions of negatives, and leaves the rest alone', () => {
    expect(plain(power.calculate(num(-8), num(0.5)))).toBe(ErrorType.NUM)
    expect(plain(power.calculate(num(-8), num(2 / 3)))).toBe(ErrorType.NUM)
    expect(plain(power.calculate(num(2), num(10)))).toBe(1024)
    expect(plain(power.calculate(num(-2), num(3)))).toBe(-8)
    expect(plain(power.calculate(num(4), num(0.5)))).toBe(2)
    expect(plain(power.calculate(num(0), num(0)))).toBe(ErrorType.NUM)
    expect(plain(power.calculate(array([[1, 2, 3]]), num(2)))).toEqual([[1, 4, 9]])
    expect(plain(power.calculate(err(ErrorType.NA), num(2)))).toBe(ErrorType.NA)
  })
})

describe('GAMMA and T.DIST', () => {
  it('computes gamma to double precision', () => {
    expect(gamma(2.5)).toBeCloseTo(1.329340388179137, 14)
    expect(gamma(0.5)).toBeCloseTo(Math.sqrt(Math.PI), 14)
    expect(gamma(5)).toBe(24)
    expect(gamma(-1.5)).toBeCloseTo(2.3632718012073544, 13)
    expect(gamma(10.5) / 1133278.3889487855).toBeCloseTo(1, 13)
    expect(Number.isNaN(gamma(0))).toBe(true)
    expect(Number.isNaN(gamma(-3))).toBe(true)
    expect(logGamma(4)).toBeCloseTo(Math.log(6), 14)
    expect(logGamma(100)).toBeCloseTo(359.1342053695754, 10)
    expect(logGamma(0.5)).toBeCloseTo(Math.log(Math.sqrt(Math.PI)), 14)
  })

  it('GAMMA keeps Univer\'s domain errors', () => {
    const fn = new Gamma('GAMMA')
    expect(plain(fn.calculate(num(2.5)))).toBeCloseTo(1.329340388179137, 14)
    expect(plain(fn.calculate(num(0)))).toBe(ErrorType.NUM)
    expect(plain(fn.calculate(num(-2)))).toBe(ErrorType.NUM)
    expect(plain(fn.calculate(str('x')))).toBe(ErrorType.VALUE)
  })

  it('T.DIST density is exact; the cumulative branch is Univer\'s', () => {
    const fn = new TDist('T.DIST')
    expect((plain(fn.calculate(num(8), num(3), bool(false))) as number) / 0.0007369065209469267).toBeCloseTo(1, 12)
    // One degree of freedom is the Cauchy density 1 / (pi (1 + t^2)).
    expect(plain(fn.calculate(num(2), num(1), bool(false)))).toBeCloseTo(1 / (Math.PI * 5), 14)
    expect(plain(fn.calculate(num(60), num(1), bool(true)))).toBeCloseTo(0.9946953263673768, 10)
    expect(plain(fn.calculate(num(1), num(0), bool(false)))).toBe(ErrorType.NUM)
  })
})

describe('YEARFRAC', () => {
  const yearFrac = new YearFrac('YEARFRAC')
  const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86_400_000)

  it('uses the average year length for actual/actual over more than a year', () => {
    expect(actualActualOverYears(serial(2010, 1, 1), serial(2013, 1, 1))).toBeCloseTo(1096 / 365.25, 14)
    expect(actualActualOverYears(serial(2013, 1, 1), serial(2010, 1, 1))).toBeCloseTo(1096 / 365.25, 14)
    // 2011 and 2012 and 2013: (365 + 366 + 365) / 3.
    expect(actualActualOverYears(serial(2011, 3, 1), serial(2013, 9, 1))).toBeCloseTo((serial(2013, 9, 1) - serial(2011, 3, 1)) / (1096 / 3), 14)
    expect(actualActualOverYears(serial(2012, 1, 1), serial(2012, 7, 30))).toBeNull()
    expect(actualActualOverYears(serial(2011, 6, 1), serial(2012, 6, 1))).toBeNull()
    expect(actualActualOverYears(serial(2011, 6, 1), serial(2012, 6, 2))).not.toBeNull()
  })

  it('changes only that case', () => {
    const a = num(serial(2010, 1, 1))
    const b = num(serial(2013, 1, 1))
    expect(plain(yearFrac.calculate(a, b, num(1)))).toBeCloseTo(3.0006844626967832, 12)
    expect(plain(yearFrac.calculate(a, b))).toBe(3)
    expect(plain(yearFrac.calculate(a, b, num(3)))).toBeCloseTo(1096 / 365, 12)
    expect(plain(yearFrac.calculate(num(serial(2012, 1, 1)), num(serial(2012, 7, 30)), num(1)))).toBeCloseTo(0.5765027322404371, 12)
    expect(plain(yearFrac.calculate(a, b, num(5)))).toBe(ErrorType.NUM)
    expect(plain(yearFrac.calculate(a, err(ErrorType.NA), num(1)))).toBe(ErrorType.NA)
  })
})

describe('LINEST', () => {
  it('is no longer collapsed to its first value', () => {
    expect(new Linest('LINEST').returnsLegacyArrayAsScalar).toBe(false)
    expect(new (builtin('LINEST'))('LINEST').returnsLegacyArrayAsScalar).toBe(true)
  })
})

describe('corrections in the engine', () => {
  let engine: HeadlessEngine
  beforeAll(async () => {
    engine = createHeadlessEngine()
    await engine.set({ A1: 5, A2: 15, A3: '=1/0', A4: 25, B1: 1, B2: 2, B3: 3, C1: 10, C2: 20, C3: 30 })
  })
  afterAll(() => engine.dispose())

  it('applies to typed formulas, including the ^ operator', async () => {
    expect(await engine.evaluate('=AVERAGE(A1:A4)')).toBe(ErrorType.DIV_BY_ZERO)
    expect(await engine.evaluate('=(-8)^(1/3)')).toBeCloseTo(-2, 12)
    expect(await engine.evaluate('=(-8)^0.5')).toBe(ErrorType.NUM)
    expect(await engine.evaluate('=LEN(DOLLAR(5))')).toBe(5)
    expect(await engine.evaluate('=ISTEXT(VALUETOTEXT(12))')).toBe(true)
    expect(await engine.evaluateArray('=LINEST(C1:C3,B1:B3)')).toEqual([[expect.closeTo(10, 9), expect.closeTo(0, 9)]])
  })

  it('accepts a bare function name in the LAMBDA helpers, and still accepts a LAMBDA', async () => {
    expect(await engine.evaluateArray('=BYROW(B1:C3,SUM)')).toEqual([[11], [22], [33]])
    expect(await engine.evaluateArray('=BYCOL(B1:C3,AVERAGE)')).toEqual([[2, 20]])
    expect(await engine.evaluateArray('=BYROW(B1:C3,LAMBDA(r,SUM(r)))')).toEqual([[11], [22], [33]])
    expect(await engine.evaluateArray('=MAP(B1:B3,C1:C3,SUM)')).toEqual([[11], [22], [33]])
    expect(await engine.evaluateArray('=MAP(B1:B3,LAMBDA(v,v*2))')).toEqual([[2], [4], [6]])
    expect(await engine.evaluate('=REDUCE(100,B1:B3,SUM)')).toBe(106)
    expect(await engine.evaluate('=REDUCE(0,B1:B3,LAMBDA(a,v,a+v*v))')).toBe(14)
    expect(await engine.evaluateArray('=SCAN(0,B1:B3,MAX)')).toEqual([[1], [2], [3]])
    expect(await engine.evaluateArray('=SCAN(0,B1:B3,LAMBDA(a,v,a+v))')).toEqual([[1], [3], [6]])
    expect(await engine.evaluate('=BYROW(B1:C3,NOSUCHNAME)')).toBe(ErrorType.NAME)
    expect(await engine.evaluate('=MAP(B1:B3,C1:C2,SUM)')).toBe(ErrorType.VALUE)
  })
})

describe('XMATCH search mode -2 (binary search, descending)', () => {
  for (const fast of [true, false]) {
    it(`finds values in a descending array (fast lookups ${fast ? 'on' : 'off'})`, async () => {
      const engine = createHeadlessEngine({ fast })
      try {
        await engine.set({ A1: 50, A2: 40, A3: 30, A4: 20, A5: 10 })
        expect(await engine.evaluate('=XMATCH(30,{50,40,30,20,10},0,-2)')).toBe(3)
        expect(await engine.evaluate('=XMATCH(30,A1:A5,0,-2)')).toBe(3)
        expect(await engine.evaluate('=XMATCH(35,A1:A5,-1,-2)')).toBe(3) // next smaller: 30
        expect(await engine.evaluate('=XMATCH(35,A1:A5,1,-2)')).toBe(2) // next larger: 40
        expect(await engine.evaluate('=XMATCH(35,A1:A5,0,-2)')).toBe(ErrorType.NA)
        expect(await engine.evaluate('=XMATCH(30,A1:A5,3,-2)')).toBe(ErrorType.VALUE)
        expect(await engine.evaluate('=XMATCH(30,A1:A5,0,-3)')).toBe(ErrorType.VALUE)
      } finally {
        engine.dispose()
      }
    })
  }
})
