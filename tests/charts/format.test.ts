import { describe, expect, it } from 'vitest'
import { axisFormatter, dateToSerial, formatCompact, formatGeneral, formatValue, isDatePattern, serialToDate } from '../../src/charts/format'

describe('formatValue: numbers', () => {
  it.each([
    [1234.5, '#,##0.00', '1,234.50'],
    [1234.5, '0', '1235'],
    [0.256, '0%', '26%'],
    [0.256, '0.0%', '25.6%'],
    [1234.567, '$#,##0.00', '$1,234.57'],
    [-1234.567, '$#,##0.00', '-$1,234.57'],
    [-5, '#,##0;(#,##0)', '(5)'],
    [5, '#,##0;(#,##0)', '5'],
    [1500000, '#,##0,,"M"', '2M'],
    [12345, '0.00E+00', '1.23E+04'],
    [0.000123, '0.0E+00', '1.2E-04'],
    [3.14159, '0.##', '3.14'],
    [3, '0.##', '3'],
    [7, '000', '007'],
    [12.5, '0.0" kg"', '12.5 kg'],
    [42, '[$€-407]#,##0', '€42'],
    [0.5, '.00', '.50'],
  ])('%s as %s is %s', (value, pattern, expected) => {
    expect(formatValue(value, pattern)).toBe(expected)
  })

  it('falls back to a plain grouped number without a pattern', () => {
    expect(formatValue(1234567.891)).toBe('1,234,567.891')
    expect(formatValue(1234567.891, 'General')).toBe('1,234,567.891')
    expect(formatValue(0.1 + 0.2, null)).toBe('0.3')
    expect(formatValue(-42, null)).toBe('-42')
  })

  it('returns an empty string for missing values', () => {
    expect(formatValue(null, '0.00')).toBe('')
    expect(formatValue(Number.NaN, '0.00')).toBe('')
  })
})

describe('formatValue: dates', () => {
  it.each([
    [45000, 'yyyy-mm-dd', '2023-03-15'],
    [45000, 'm/d/yyyy', '3/15/2023'],
    [45000, 'mmm d, yyyy', 'Mar 15, 2023'],
    [45000, 'mmmm yy', 'March 23'],
    [45000, 'ddd dd', 'Wed 15'],
    [45000, '[$-409]d-mmm-yy', '15-Mar-23'],
    [45000.5, 'h:mm AM/PM', '12:00 PM'],
    [45000.75, 'hh:mm:ss', '18:00:00'],
    [45000.25, 'yyyy-mm-dd hh:mm', '2023-03-15 06:00'],
  ])('%s as %s is %s', (serial, pattern, expected) => {
    expect(formatValue(serial, pattern)).toBe(expected)
  })

  it('converts between serials and dates', () => {
    expect(serialToDate(45000).toISOString()).toBe('2023-03-15T00:00:00.000Z')
    expect(dateToSerial(new Date(Date.UTC(2023, 2, 15)))).toBe(45000)
    // Serial 1 is 1899-12-31 in the 1900 date system as Excel exports it.
    expect(serialToDate(61).toISOString().slice(0, 10)).toBe('1900-03-01')
  })
})

describe('isDatePattern', () => {
  it.each(['yyyy-mm-dd', 'm/d/yy', 'mmm-yy', 'h:mm', '[$-409]d-mmm-yy', 'dddd'])('%s is a date pattern', (pattern) => {
    expect(isDatePattern(pattern)).toBe(true)
  })

  it.each(['0.00', '#,##0', 'General', '0%', '"days" 0', '', '@'])('%s is not a date pattern', (pattern) => {
    expect(isDatePattern(pattern)).toBe(false)
  })

  it('treats a missing pattern as a number', () => {
    expect(isDatePattern(null)).toBe(false)
    expect(isDatePattern(undefined)).toBe(false)
  })
})

describe('compact and axis formatting', () => {
  it('abbreviates thousands, millions and billions', () => {
    expect(formatCompact(12900)).toBe('12.9K')
    expect(formatCompact(4200000)).toBe('4.2M')
    expect(formatCompact(-2500000000)).toBe('-2.5B')
    expect(formatCompact(950)).toBe('950')
  })

  it('writes ticks in full below 10,000 and compact once the axis reaches it', () => {
    expect(axisFormatter(null, 5000)(1500)).toBe('1,500')
    expect(axisFormatter(null, 20000)(15000)).toBe('15K')
    expect(axisFormatter(null, 20000)(0)).toBe('0')
  })

  it('follows an explicit pattern whatever the size', () => {
    expect(axisFormatter('$#,##0', 2000000)(1500000)).toBe('$1,500,000')
    expect(axisFormatter('0%', 1)(0.5)).toBe('50%')
  })

  it('avoids float noise and uses exponents only at the extremes', () => {
    expect(formatGeneral(0.30000000000000004)).toBe('0.3')
    expect(formatGeneral(1e16)).toBe('1.00E+16')
  })
})
