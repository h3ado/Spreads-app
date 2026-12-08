import { describe, expect, it } from 'vitest'
import { customFunctionDescriptions, customFunctions } from '../../src/functions'
import { isBuiltin } from '../../src/functions/builtin'
import { describeEnvironment, Info } from '../../src/functions/info'
import { IsOmitted } from '../../src/functions/isomitted'
import { Jis, toFullWidth } from '../../src/functions/jis'
import { Phonetic } from '../../src/functions/phonetic'
import { TrimRange } from '../../src/functions/trimrange'
import { formatUsDollar, UsDollar } from '../../src/functions/usdollar'
import { array, column, empty, err, ErrorType, num, plain, str } from './support'

describe('registry', () => {
  it('describes every function Univer lacks, for autocomplete (corrections keep Univer\'s help)', () => {
    const described = new Set(customFunctionDescriptions.map((d) => d.functionName))
    for (const [, name] of customFunctions) {
      if (!isBuiltin(String(name))) expect(described.has(String(name)), `${name} has no description`).toBe(true)
    }
    for (const d of customFunctionDescriptions) {
      expect(d.abstract.length).toBeGreaterThan(10)
      for (const p of d.functionParameter) expect(p.name && p.detail && p.example, `${d.functionName}.${p.name}`).toBeTruthy()
    }
  })

  it('registers each name once', () => {
    const names = customFunctions.map(([, name]) => String(name))
    expect(new Set(names).size).toBe(names.length)
  })
})

describe('INFO', () => {
  const info = new Info('INFO')
  info.setSheetsInfo({ sheetOrder: ['a', 'b', 'c'], sheetNameMap: { a: 'A', b: 'B', c: 'C' } })

  it('answers the types that make sense in a browser', () => {
    expect(plain(info.calculate(str('numfile')))).toBe(3)
    expect(plain(info.calculate(str('RECALC')))).toBe('Automatic')
    expect(plain(info.calculate(str(' release ')))).toBe('16.0')
    expect(['mac', 'pcdos']).toContain(plain(info.calculate(str('system'))))
    expect(typeof plain(info.calculate(str('osversion')))).toBe('string')
  })

  it('returns #N/A where a browser has no answer and #VALUE! for unknown types', () => {
    for (const type of ['directory', 'origin', 'memavail', 'memused', 'totmem']) expect(plain(info.calculate(str(type)))).toBe(ErrorType.NA)
    expect(plain(info.calculate(str('nonsense')))).toBe(ErrorType.VALUE)
    expect(plain(info.calculate(num(1)))).toBe(ErrorType.VALUE)
  })

  it('propagates errors and maps over arrays', () => {
    expect(plain(info.calculate(err(ErrorType.DIV_BY_ZERO)))).toBe(ErrorType.DIV_BY_ZERO)
    expect(plain(info.calculate(array([['recalc', 'release']])))).toEqual([['Automatic', '16.0']])
  })

  it('reads the operating system from the user agent', () => {
    expect(describeEnvironment('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36')).toEqual({ system: 'pcdos', osVersion: 'Windows NT 10.0' })
    expect(describeEnvironment('Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15')).toEqual({ system: 'mac', osVersion: 'Macintosh Version 10.15.7' })
    expect(describeEnvironment('Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36')).toEqual({ system: 'pcdos', osVersion: 'Linux' })
    expect(describeEnvironment('Mozilla/5.0 (iPhone; CPU iPhone OS 17_2 like Mac OS X)')).toEqual({ system: 'mac', osVersion: 'iOS 17.2' })
    expect(describeEnvironment('')).toEqual({ system: 'pcdos', osVersion: 'Unknown' })
  })
})

describe('ISOMITTED', () => {
  const isOmitted = new IsOmitted('ISOMITTED')

  it('is TRUE only for an argument passed empty', () => {
    expect(plain(isOmitted.calculate(empty()))).toBe(true)
    expect(plain(isOmitted.calculate(num(0)))).toBe(false)
    expect(plain(isOmitted.calculate(str('')))).toBe(false)
    expect(plain(isOmitted.calculate(err(ErrorType.NA)))).toBe(false)
    expect(plain(isOmitted.calculate(array([[1, 2]])))).toBe(false)
  })
})

describe('PHONETIC', () => {
  const phonetic = new Phonetic('PHONETIC')

  it('returns text unchanged, as Excel does for text without furigana', () => {
    expect(plain(phonetic.calculate(str('Tokyo')))).toBe('Tokyo')
    expect(plain(phonetic.calculate(str('東京都')))).toBe('東京都')
  })

  it('reads the upper-left cell of a range, and has nothing for non-text', () => {
    expect(plain(phonetic.calculate(array([['a', 'b'], ['c', 'd']])))).toBe('a')
    expect(plain(phonetic.calculate(num(42)))).toBe('')
    expect(plain(phonetic.calculate(empty()))).toBe('')
    expect(plain(phonetic.calculate(err(ErrorType.REF)))).toBe(ErrorType.REF)
  })
})

describe('JIS', () => {
  const jis = new Jis('JIS')

  it('widens ASCII, spaces and half-width katakana, combining voicing marks', () => {
    expect(toFullWidth('Excel 2024!')).toBe('Ｅｘｃｅｌ　２０２４！')
    expect(toFullWidth('ｴｸｾﾙ')).toBe('エクセル')
    expect(toFullWidth('ｶﾞｷﾞﾊﾟﾎﾟｳﾞ')).toBe('ガギパポヴ')
    expect(toFullWidth('ｱﾞ')).toBe('ア゛')
    expect(toFullWidth('漢字かな')).toBe('漢字かな')
  })

  it('coerces, maps arrays and propagates errors', () => {
    expect(plain(jis.calculate(num(12)))).toBe('１２')
    expect(plain(jis.calculate(column(['a', err(ErrorType.NA)])))).toEqual([['ａ'], [ErrorType.NA]])
  })
})

describe('USDOLLAR', () => {
  const usDollar = new UsDollar('USDOLLAR')

  it('formats like $#,##0.00_);($#,##0.00)', () => {
    expect(formatUsDollar(1234.567, 2)).toBe('$1,234.57')
    expect(formatUsDollar(-1234.567, 2)).toBe('($1,234.57)')
    expect(formatUsDollar(0.5, 0)).toBe('$1')
    expect(formatUsDollar(1234567.891, 1)).toBe('$1,234,567.9')
    expect(formatUsDollar(1250, -2)).toBe('$1,300')
    expect(formatUsDollar(-0.001, 2)).toBe('$0.00')
  })

  it('rounds half away from zero despite binary noise', () => {
    expect(formatUsDollar(1.005, 2)).toBe('$1.01')
    expect(formatUsDollar(-2.675, 2)).toBe('($2.68)')
  })

  it('defaults to two decimals and validates arguments', () => {
    expect(plain(usDollar.calculate(num(99.999)))).toBe('$100.00')
    expect(plain(usDollar.calculate(str('12.5'), num(1)))).toBe('$12.5')
    expect(plain(usDollar.calculate(str('abc')))).toBe(ErrorType.VALUE)
    expect(plain(usDollar.calculate(num(1), num(128)))).toBe(ErrorType.VALUE)
    expect(plain(usDollar.calculate(err(ErrorType.NUM)))).toBe(ErrorType.NUM)
    expect(plain(usDollar.calculate(array([[1, 2]]), num(0)))).toEqual([['$1', '$2']])
  })
})

describe('TRIMRANGE', () => {
  const trimRange = new TrimRange('TRIMRANGE')
  const sparse = array([
    [null, null, null, null],
    [null, 'a', null, null],
    [null, null, 2, null],
    [null, null, null, null],
  ])

  it('trims blank edges on both axes by default', () => {
    expect(plain(trimRange.calculate(sparse))).toEqual([['a', null], [null, 2]])
  })

  it('honours the trim modes', () => {
    expect(plain(trimRange.calculate(sparse, num(1), num(0)))).toEqual([
      [null, 'a', null, null],
      [null, null, 2, null],
      [null, null, null, null],
    ])
    expect(plain(trimRange.calculate(sparse, num(2), num(2)))).toEqual([
      [null, null, null],
      [null, 'a', null],
      [null, null, 2],
    ])
    expect(plain(trimRange.calculate(sparse, num(0), num(0)))).toHaveLength(4)
  })

  it('keeps cells holding empty text, which are not blank', () => {
    expect(plain(trimRange.calculate(array([[''], ['x'], [null]])))).toEqual([[''], ['x']])
  })

  it('reports errors', () => {
    expect(plain(trimRange.calculate(array([[null, null]])))).toBe(ErrorType.REF)
    expect(plain(trimRange.calculate(sparse, num(4)))).toBe(ErrorType.VALUE)
    expect(plain(trimRange.calculate(sparse, str('x')))).toBe(ErrorType.VALUE)
    expect(plain(trimRange.calculate(err(ErrorType.NAME)))).toBe(ErrorType.NAME)
  })

  it('collapses to a single value', () => {
    expect(plain(trimRange.calculate(array([[null, 7], [null, null]])))).toBe(7)
  })
})
