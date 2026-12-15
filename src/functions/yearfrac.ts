import type { BaseValueObject } from '@univerjs/engine-formula'
import { builtin, value } from './builtin'
import { blank, broadcast, isError, number, toNumber } from './helpers'

/**
 * YEARFRAC, corrected for basis 1 (actual/actual).
 * Over more than a year Univer returns whole years (2010-01-01 to 2013-01-01 is 3). Excel
 * divides the days by the average length of the calendar years the period touches (365.25
 * for 2010-2013, giving 3.000684...).
 * Up to a year that crosses New Year, Univer divides by the average of the two years'
 * lengths (365.5 for 2011-2012). Excel uses 366 when a 29 February falls in the period
 * (the end date may be that day) and 365 otherwise: 2011-07-01 to 2012-03-01 is 244/366,
 * 2011-12-31 to 2012-01-01 is 1/365. Within one calendar year it is that year's length.
 * This is the algorithm D. A. Wheeler recovered from Excel for OpenFormula. Other bases are Univer's.
 */

const MS_PER_DAY = 86_400_000
const EPOCH = Date.UTC(1899, 11, 30)
const toDate = (serial: number) => new Date(EPOCH + serial * MS_PER_DAY)
const toSerial = (year: number, month: number, day: number) => Math.round((Date.UTC(year, month, day) - EPOCH) / MS_PER_DAY)

/** Exported for tests. Serial numbers in, year fraction out; null when the span is within a year. */
export function actualActualOverYears(start: number, end: number): number | null {
  const [from, to] = start <= end ? [start, end] : [end, start]
  const a = toDate(from)
  const b = toDate(to)
  const years = b.getUTCFullYear() - a.getUTCFullYear()
  const withinAYear = years === 0 || (years === 1 && (a.getUTCMonth() > b.getUTCMonth() || (a.getUTCMonth() === b.getUTCMonth() && a.getUTCDate() >= b.getUTCDate())))
  if (withinAYear) return null
  const span = toSerial(b.getUTCFullYear() + 1, 0, 1) - toSerial(a.getUTCFullYear(), 0, 1)
  return (to - from) / (span / (years + 1))
}

const isLeap = (year: number) => (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0

/** Exported for tests. Basis 1 for a span of at most a year (whole-day serials, either order). */
export function actualActualWithinYear(start: number, end: number): number {
  const [from, to] = start <= end ? [start, end] : [end, start]
  if (from === to) return 0
  const a = toDate(from)
  const b = toDate(to)
  const y1 = a.getUTCFullYear()
  const y2 = b.getUTCFullYear()
  let length = 365
  if (y1 === y2) length = isLeap(y1) ? 366 : 365
  else {
    const march1First = toSerial(y1, 2, 1)
    const march1Second = toSerial(y2, 2, 1)
    const feb29 = (isLeap(y1) && from < march1First && to >= march1First)
      || (isLeap(y2) && to >= march1Second && from < march1Second)
      || (b.getUTCMonth() === 1 && b.getUTCDate() === 29)
    if (feb29) length = 366
  }
  return (to - from) / length
}

export class YearFrac extends builtin('YEARFRAC') {
  override calculate(startDate: BaseValueObject, endDate: BaseValueObject, basis?: BaseValueObject) {
    return broadcast([startDate, endDate, basis ?? blank()], (start, end, mode) => {
      const fallback = () => value(super.calculate(start, end, ...(mode.isNull() ? [] : [mode])))
      const kind = toNumber(mode)
      if (isError(kind) || Math.trunc(kind) !== 1 || !start.isNumber() || !end.isNumber()) return fallback()
      // Excel ignores any time of day.
      const from = Math.trunc(start.getValue() as number)
      const to = Math.trunc(end.getValue() as number)
      if (from < 0 || to < 0) return fallback()
      return number(actualActualOverYears(from, to) ?? actualActualWithinYear(from, to))
    })
  }
}
