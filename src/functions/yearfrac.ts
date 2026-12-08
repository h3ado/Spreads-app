import type { BaseValueObject } from '@univerjs/engine-formula'
import { builtin, value } from './builtin'
import { blank, broadcast, isError, number, toNumber } from './helpers'

/**
 * YEARFRAC, corrected for basis 1 (actual/actual) over more than a year.
 * Univer returns whole years there (2010-01-01 to 2013-01-01 is 3). Excel divides the
 * days by the average length of the calendar years the period touches (365.25 for
 * 2010-2013, giving 3.000684...). Other bases, and spans up to a year, are Univer's.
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

export class YearFrac extends builtin('YEARFRAC') {
  override calculate(startDate: BaseValueObject, endDate: BaseValueObject, basis?: BaseValueObject) {
    return broadcast([startDate, endDate, basis ?? blank()], (start, end, mode) => {
      const fallback = () => value(super.calculate(start, end, ...(mode.isNull() ? [] : [mode])))
      const kind = toNumber(mode)
      if (isError(kind) || Math.trunc(kind) !== 1 || !start.isNumber() || !end.isNumber()) return fallback()
      // Excel ignores any time of day.
      const fraction = actualActualOverYears(Math.trunc(start.getValue() as number), Math.trunc(end.getValue() as number))
      return fraction === null ? fallback() : number(fraction)
    })
  }
}
