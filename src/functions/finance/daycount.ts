import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { addMonths, daysInMonth, days360Eu, days360Us } from '../coupons'
import { error, ErrorType, isError, number, omitted, scalar, toBoolean } from '../helpers'
import { firstError, readDate, readHolidays, readOptional, readText } from './args'

/**
 * DAYCOUNT(start, end, convention, [holidays], [end_is_maturity]) and
 * YEARFRAC.CONV(start, end, convention, [frequency], [holidays], [end_is_maturity]):
 * day counts and year fractions under the market conventions (ISDA 2006 section 4.16,
 * ICMA Rule 251, the Brazilian BUS/252).
 *
 * Conventions (case and spaces ignored; aliases in brackets):
 *  - "30/360 US" ["30U/360", "30/360"]: Excel's YEARFRAC basis 0 / SIA rules: if both dates are
 *    the last day of February the end becomes 30; a start on the last day of February or the 31st
 *    becomes 30; an end on the 31st becomes 30 when the start is (now) 30.
 *  - "30E/360" ["EUROBOND"]: a 31st becomes 30 at either end (YEARFRAC basis 4).
 *  - "30E/360 ISDA": the last day of any month becomes 30 at either end, except an end date in
 *    February that is the maturity date (end_is_maturity TRUE).
 *  - "ACT/360", "ACT/365F" ["ACT/365", "ACT/365 FIXED"]: actual days over 360 or 365.
 *  - "ACT/ACT ISDA" ["ACT/ACT"]: days falling in leap years / 366 plus the others / 365.
 *  - "ACT/ACT ICMA" ["ACT/ACT ISMA"]: notional coupon periods of 12/frequency months are laid
 *    back from the end date (on month ends when it is one); each period contributes its days in
 *    the range / (frequency * its length). frequency defaults to 1.
 *  - "BUS/252": business days (Monday-Friday, not in holidays) from start, counted, to end, not
 *    counted, over 252.
 * DAYCOUNT returns the 30/360 day count for the 30-day conventions, business days for BUS/252
 * and actual days otherwise. An end before the start gives the negative of the reversed count.
 * Unknown convention: #VALUE!. Not Excel functions.
 */

export type Convention = '30/360 US' | '30E/360' | '30E/360 ISDA' | 'ACT/360' | 'ACT/365F' | 'ACT/ACT ISDA' | 'ACT/ACT ICMA' | 'BUS/252'

const ALIASES: Record<string, Convention> = {
  '30/360US': '30/360 US',
  '30U/360': '30/360 US',
  '30/360': '30/360 US',
  '30E/360': '30E/360',
  'EUROBOND': '30E/360',
  '30E/360ISDA': '30E/360 ISDA',
  'ACT/360': 'ACT/360',
  'ACT/365F': 'ACT/365F',
  'ACT/365': 'ACT/365F',
  'ACT/365FIXED': 'ACT/365F',
  'ACT/ACTISDA': 'ACT/ACT ISDA',
  'ACT/ACT': 'ACT/ACT ISDA',
  'ACT/ACTICMA': 'ACT/ACT ICMA',
  'ACT/ACTISMA': 'ACT/ACT ICMA',
  'BUS/252': 'BUS/252',
}

export function parseConvention(text: string): Convention | null {
  const key = text.toUpperCase().replace(/ACTUAL/g, 'ACT').replace(/\s+/g, '')
  return ALIASES[key] ?? null
}

const MS_PER_DAY = 86_400_000
const EPOCH = Date.UTC(1899, 11, 30)
const toDate = (serial: number) => new Date(EPOCH + serial * MS_PER_DAY)
const serialOf = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - EPOCH) / MS_PER_DAY)
const isLeap = (y: number) => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0

function days30EIsda(start: number, end: number, endIsMaturity: boolean): number {
  const a = toDate(start)
  const b = toDate(end)
  const [y1, m1] = [a.getUTCFullYear(), a.getUTCMonth() + 1]
  const [y2, m2] = [b.getUTCFullYear(), b.getUTCMonth() + 1]
  let d1 = a.getUTCDate()
  let d2 = b.getUTCDate()
  if (d1 === daysInMonth(y1, m1)) d1 = 30
  if (d2 === daysInMonth(y2, m2) && !(endIsMaturity && m2 === 2)) d2 = 30
  return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)
}

/** Weekdays in [start, end) that are not holidays. */
export function businessDays(start: number, end: number, holidays: ReadonlySet<number>): number {
  const weekday = (serial: number) => toDate(serial).getUTCDay() // 0 Sunday
  const span = end - start
  const weeks = Math.floor(span / 7)
  let count = weeks * 5
  for (let d = start + weeks * 7; d < end; d++) {
    const w = weekday(d)
    if (w !== 0 && w !== 6) count++
  }
  for (const h of holidays) {
    const w = weekday(h)
    if (h >= start && h < end && w !== 0 && w !== 6) count--
  }
  return count
}

function actActIsda(start: number, end: number): number {
  const y1 = toDate(start).getUTCFullYear()
  const y2 = toDate(end).getUTCFullYear()
  let fraction = 0
  for (let y = y1; y <= y2; y++) {
    const from = Math.max(start, serialOf(y, 1, 1))
    const to = Math.min(end, serialOf(y + 1, 1, 1))
    if (to > from) fraction += (to - from) / (isLeap(y) ? 366 : 365)
  }
  return fraction
}

function actActIcma(start: number, end: number, frequency: number): number {
  const step = 12 / frequency
  const endDate = toDate(end)
  const endOfMonth = endDate.getUTCDate() === daysInMonth(endDate.getUTCFullYear(), endDate.getUTCMonth() + 1)
  let fraction = 0
  let periodEnd = end
  for (let k = 1; periodEnd > start; k++) {
    const periodStart = addMonths(end, -k * step, endOfMonth)
    const overlap = periodEnd - Math.max(start, periodStart)
    fraction += overlap / (frequency * (periodEnd - periodStart))
    periodEnd = periodStart
  }
  return fraction
}

export interface DayCountOptions {
  frequency?: number
  holidays?: ReadonlySet<number>
  endIsMaturity?: boolean
}

/** Day count under a convention, for start <= end. */
function countForward(start: number, end: number, convention: Convention, options: DayCountOptions): number {
  switch (convention) {
    case '30/360 US': return days360Us(start, end)
    case '30E/360': return days360Eu(start, end)
    case '30E/360 ISDA': return days30EIsda(start, end, options.endIsMaturity ?? false)
    case 'BUS/252': return businessDays(start, end, options.holidays ?? new Set())
    default: return end - start
  }
}

function fractionForward(start: number, end: number, convention: Convention, options: DayCountOptions): number {
  switch (convention) {
    case '30/360 US':
    case '30E/360':
    case '30E/360 ISDA':
      return countForward(start, end, convention, options) / 360
    case 'ACT/360': return (end - start) / 360
    case 'ACT/365F': return (end - start) / 365
    case 'ACT/ACT ISDA': return actActIsda(start, end)
    case 'ACT/ACT ICMA': return actActIcma(start, end, options.frequency ?? 1)
    case 'BUS/252': return businessDays(start, end, options.holidays ?? new Set()) / 252
  }
}

export function dayCount(start: number, end: number, convention: Convention, options: DayCountOptions = {}): number {
  return start <= end ? countForward(start, end, convention, options) : -countForward(end, start, convention, options)
}

export function yearFraction(start: number, end: number, convention: Convention, options: DayCountOptions = {}): number {
  return start <= end ? fractionForward(start, end, convention, options) : -fractionForward(end, start, convention, options)
}

function readFlag(arg: FunctionVariantType | undefined): boolean | BaseValueObject {
  return omitted(arg) ? false : toBoolean(scalar(arg))
}

function readCommon(start: FunctionVariantType, end: FunctionVariantType, convention: FunctionVariantType) {
  const from = readDate(start)
  const to = readDate(end)
  const name = readText(convention)
  const problem = firstError(from, to, name)
  if (problem) return problem
  const parsed = parseConvention(name as string)
  if (!parsed) return error(ErrorType.VALUE)
  return { from: from as number, to: to as number, convention: parsed }
}

export class DayCount extends BaseFunction {
  override minParams = 3
  override maxParams = 5

  override calculate(start: BaseValueObject, end: BaseValueObject, convention: BaseValueObject, holidays?: BaseValueObject, endIsMaturity?: BaseValueObject): BaseValueObject {
    const common = readCommon(start, end, convention)
    if (isError(common)) return common
    const days = readHolidays(holidays)
    if (isError(days)) return days
    const flag = readFlag(endIsMaturity)
    if (typeof flag !== 'boolean') return flag
    return number(dayCount(common.from, common.to, common.convention, { holidays: days, endIsMaturity: flag }))
  }
}

export class YearFracConv extends BaseFunction {
  override minParams = 3
  override maxParams = 6

  override calculate(start: BaseValueObject, end: BaseValueObject, convention: BaseValueObject, frequency?: BaseValueObject, holidays?: BaseValueObject, endIsMaturity?: BaseValueObject): BaseValueObject {
    const common = readCommon(start, end, convention)
    if (isError(common)) return common
    const freq = readOptional(frequency, 1)
    if (isError(freq)) return freq
    const f = Math.trunc(freq)
    if (![1, 2, 3, 4, 6, 12].includes(f)) return error(ErrorType.NUM)
    const days = readHolidays(holidays)
    if (isError(days)) return days
    const flag = readFlag(endIsMaturity)
    if (typeof flag !== 'boolean') return flag
    return number(yearFraction(common.from, common.to, common.convention, { frequency: f, holidays: days, endIsMaturity: flag }))
  }
}
