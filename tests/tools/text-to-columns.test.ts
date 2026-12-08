import { describe, expect, it } from 'vitest'
import { dateSerial } from '../../src/tools/shared/cells'
import { convertField, fieldCount, guessBreaks, guessDelimiter, splitDelimited, splitFixed, textToColumns } from '../../src/tools/text-to-columns/logic'

describe('splitDelimited', () => {
  it('splits on any of the chosen delimiters', () => {
    expect(splitDelimited('a,b;c', { delimiters: [',', ';'] })).toEqual(['a', 'b', 'c'])
    expect(splitDelimited('a\tb c', { delimiters: ['\t'] })).toEqual(['a', 'b c'])
    expect(splitDelimited('a::b::c', { delimiters: ['::'] })).toEqual(['a', 'b', 'c'])
  })

  it('keeps empty fields unless consecutive delimiters count as one', () => {
    expect(splitDelimited('a,,b,', { delimiters: [','] })).toEqual(['a', '', 'b', ''])
    expect(splitDelimited('a,,b', { delimiters: [','], consecutiveAsOne: true })).toEqual(['a', 'b'])
    expect(splitDelimited('a ,  b', { delimiters: [',', ' '], consecutiveAsOne: true })).toEqual(['a', 'b'])
    expect(splitDelimited('John   Smith', { delimiters: [' '], consecutiveAsOne: true })).toEqual(['John', 'Smith'])
  })

  it('honours the text qualifier', () => {
    expect(splitDelimited('"Smith, John",42', { delimiters: [','], qualifier: '"' })).toEqual(['Smith, John', '42'])
    expect(splitDelimited('"say ""hi""",x', { delimiters: [','], qualifier: '"' })).toEqual(['say "hi"', 'x'])
    expect(splitDelimited("'a,b',c", { delimiters: [','], qualifier: "'" })).toEqual(['a,b', 'c'])
    expect(splitDelimited('"",x', { delimiters: [','], qualifier: '"' })).toEqual(['', 'x'])
    // A qualifier in the middle of a field is an ordinary character, and without a qualifier quotes are kept.
    expect(splitDelimited('5" pipe,x', { delimiters: [','], qualifier: '"' })).toEqual(['5" pipe', 'x'])
    expect(splitDelimited('"a,b"', { delimiters: [','], qualifier: null })).toEqual(['"a', 'b"'])
  })

  it('returns the text itself when nothing splits it', () => {
    expect(splitDelimited('plain', { delimiters: [','] })).toEqual(['plain'])
    expect(splitDelimited('a,b', { delimiters: [] })).toEqual(['a,b'])
    expect(splitDelimited('', { delimiters: [','] })).toEqual([''])
  })
})

describe('splitFixed', () => {
  it('cuts at the break positions and trims the pieces', () => {
    expect(splitFixed('AB123  2024', [2, 7])).toEqual(['AB', '123', '2024'])
    expect(splitFixed('abc', [10])).toEqual(['abc', ''])
    expect(splitFixed('abcdef', [4, 2, 2, 0])).toEqual(['ab', 'cd', 'ef'])
    expect(splitFixed('abc', [])).toEqual(['abc'])
  })
})

describe('convertField', () => {
  it('recognises numbers, percentages, booleans and dates as General', () => {
    expect(convertField('1,234.5')).toEqual({ value: 1234.5 })
    expect(convertField(' 42 ')).toEqual({ value: 42 })
    expect(convertField('007')).toEqual({ value: 7 })
    expect(convertField('15%')).toEqual({ value: 0.15, format: '0%' })
    expect(convertField('TRUE')).toEqual({ value: true })
    expect(convertField('1/31/2024')).toEqual({ value: dateSerial(2024, 1, 31), format: 'm/d/yyyy' })
    expect(convertField('hello')).toEqual({ value: 'hello' })
    expect(convertField('')).toEqual({ value: null })
  })

  it('keeps Text columns as typed', () => {
    expect(convertField('007', { kind: 'text' })).toEqual({ value: '007', text: true })
    expect(convertField('1/2/2024', { kind: 'text' })).toEqual({ value: '1/2/2024', text: true })
    expect(convertField('', { kind: 'text' })).toEqual({ value: null })
  })

  it('reads Date columns in the chosen order', () => {
    expect(convertField('03/04/2024', { kind: 'date', order: 'MDY' })).toEqual({ value: dateSerial(2024, 3, 4), format: 'm/d/yyyy' })
    expect(convertField('03/04/2024', { kind: 'date', order: 'DMY' })).toEqual({ value: dateSerial(2024, 4, 3), format: 'd/m/yyyy' })
    expect(convertField('24/03/04', { kind: 'date', order: 'YMD' })).toEqual({ value: dateSerial(2024, 3, 4), format: 'yyyy-mm-dd' })
    // Not a date in that order: left as text.
    expect(convertField('31/12/2024', { kind: 'date', order: 'MDY' })).toEqual({ value: '31/12/2024' })
  })
})

describe('textToColumns', () => {
  it('splits a column and types each field', () => {
    const result = textToColumns(['Ann,34,1/5/2024', 'Bob,7', null, 'solo'], { mode: 'delimited', delimiters: [','] })
    expect(result.width).toBe(3)
    expect(result.rows[0]).toEqual([{ value: 'Ann' }, { value: 34 }, { value: dateSerial(2024, 1, 5), format: 'm/d/yyyy' }])
    expect(result.rows[1]).toEqual([{ value: 'Bob' }, { value: 7 }])
    expect(result.rows[2]).toEqual([])
    expect(result.rows[3]).toEqual([{ value: 'solo' }])
  })

  it('applies per-column types and skips columns', () => {
    const result = textToColumns(['00123;x;2024-03-04', '00456;y;2025-01-02'], {
      mode: 'delimited',
      delimiters: [';'],
      types: [{ kind: 'text' }, { kind: 'skip' }, { kind: 'date', order: 'YMD' }],
    })
    expect(result.width).toBe(2)
    expect(result.rows[0]).toEqual([{ value: '00123', text: true }, { value: dateSerial(2024, 3, 4), format: 'yyyy-mm-dd' }])
  })

  it('passes numbers and booleans through untouched', () => {
    const result = textToColumns([12.5, true, 'a b'], { mode: 'delimited', delimiters: [' '] })
    expect(result.rows).toEqual([[{ value: 12.5 }], [{ value: true }], [{ value: 'a' }, { value: 'b' }]])
  })

  it('splits fixed-width text', () => {
    const result = textToColumns(['AB  0012 x', 'CDE 0345 yy'], { mode: 'fixed', breaks: [4, 9], types: [{ kind: 'general' }, { kind: 'text' }] })
    expect(result.rows[0]).toEqual([{ value: 'AB' }, { value: '0012', text: true }, { value: 'x' }])
    expect(result.rows[1]).toEqual([{ value: 'CDE' }, { value: '0345', text: true }, { value: 'yy' }])
  })

  it('counts fields before skipping, for the preview', () => {
    expect(fieldCount(['a,b,c', 'd', 5, null], { mode: 'delimited', delimiters: [','], types: [{ kind: 'skip' }] })).toBe(3)
    expect(fieldCount([], { mode: 'delimited', delimiters: [','] })).toBe(0)
  })

  it('handles an empty column and a very wide row', () => {
    expect(textToColumns([], { mode: 'delimited', delimiters: [','] })).toEqual({ rows: [], width: 0 })
    const wide = Array.from({ length: 5000 }, (_, i) => i).join(',')
    const result = textToColumns([wide], { mode: 'delimited', delimiters: [','] })
    expect(result.width).toBe(5000)
    expect(result.rows[0][4999]).toEqual({ value: 4999 })
  })
})

describe('guesses', () => {
  it('picks the most consistent delimiter', () => {
    expect(guessDelimiter(['a,b,c', 'd,e,f'])).toBe(',')
    expect(guessDelimiter(['a\tb', 'c\td'])).toBe('\t')
    expect(guessDelimiter(['a;b c', 'd;e f g'])).toBe(';')
    expect(guessDelimiter(['John Smith', 'Jane Doe'])).toBe(' ')
    expect(guessDelimiter([null, 5])).toBe(',')
  })

  it('finds fixed-width column starts', () => {
    expect(guessBreaks(['AB   12  x', 'CDE  345 yy', 'F    6   zzz'])).toEqual([5, 9])
    expect(guessBreaks(['nospaces', 'either'])).toEqual([])
    expect(guessBreaks([])).toEqual([])
  })
})
