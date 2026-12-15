/**
 * Period maths for timelines, on whole days (no clock, no time zone, so no DST).
 *
 * Rules:
 *  - Days are counted from 1970-01-01; an Excel date serial is that count + 25,569 (1900 date
 *    system; every date here is after 1900-03-01, so Excel's 1900 leap-year bug never matters).
 *  - Regular period i starts `i × months` after the first period's start, on the same day of
 *    the month (the last day when the month is shorter: Jan 31 → Feb 28/29 → Mar 31), and ends
 *    the day before period i + 1 starts. Months per period: month 1, quarter 3, half 6, year 12.
 *  - A start stub moves the first period's start later (inside it); an end stub moves the last
 *    period's end earlier (inside it). Days = end − start + 1.
 *  - Fiscal year: named by the calendar year it ends in. With the year ending in month F, a day
 *    in month m ≤ F belongs to FY(year), later months to FY(year + 1) (FYE June: 2025-03-31 is
 *    FY2025, 2025-07-01 is FY2026; FYE December: the calendar year).
 *  - Fiscal quarter: Q1 is the three months after the year end (FYE June: Jul–Sep).
 *  - A period's fiscal year/quarter and calendar year/quarter/month are those of its END day.
 *  - Actual: the period ends on or before `actualsThrough`; otherwise Forecast.
 *  - First of fiscal year: the day before the period starts is in another fiscal year than the
 *    period's end (the fiscal year begins in or at the start of this period). Last of fiscal
 *    year: the day after it ends is in another fiscal year. A short (stub) first or last period
 *    that starts or ends mid-year is therefore not first/last of its year.
 *
 * Pure; loaded on both threads.
 */

export interface Period {
  /** 1-based, as shown in the "Period #" row and returned by PERIOD.INDEX. */
  index: number
  /** Days since 1970-01-01 (stub-adjusted). */
  start: number
  end: number
  days: number
  fiscalYear: number
  fiscalQuarter: number
  calendarYear: number
  calendarQuarter: number
  calendarMonth: number
  actual: boolean
  firstOfFiscalYear: boolean
  lastOfFiscalYear: boolean
  stub: boolean
}

/** What the maths needs from a timeline (./model.ts). */
export interface PeriodSpec {
  firstPeriodStart: string
  periodicity: 'month' | 'quarter' | 'half' | 'year'
  count: number
  fiscalYearEndMonth: number
  stubStart?: string
  stubEnd?: string
  actualsThrough?: string
}

const MONTHS = { month: 1, quarter: 3, half: 6, year: 12 } as const
const MS_PER_DAY = 86_400_000
/** Excel serial of 1970-01-01. */
export const SERIAL_EPOCH = 25_569
const ISO = /^(\d{4})-(\d{2})-(\d{2})$/

/** Days since 1970-01-01 for a calendar date (month 1–12; months outside that roll over). */
export const fromYmd = (year: number, month: number, day: number): number => Math.round(Date.UTC(year, month - 1, day) / MS_PER_DAY)

export function ymd(day: number): { year: number; month: number; day: number } {
  const date = new Date(day * MS_PER_DAY)
  return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate() }
}

/** `YYYY-MM-DD` → days, or null when it is not a real date between 1901 and 9999. */
export function dayOf(iso: string): number | null {
  const m = ISO.exec(iso)
  if (!m) return null
  const [year, month, day] = [Number(m[1]), Number(m[2]), Number(m[3])]
  if (year < 1901 || year > 9999 || month < 1 || month > 12 || day < 1) return null
  const value = fromYmd(year, month, day)
  const back = ymd(value)
  return back.year === year && back.month === month && back.day === day ? value : null
}

export function isoOf(day: number): string {
  const { year, month, day: d } = ymd(day)
  return `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(d).padStart(2, '0')}`
}

export const serialOf = (day: number): number => day + SERIAL_EPOCH
/** An Excel serial (any time of day ignored) → days. */
export const dayOfSerial = (serial: number): number => Math.floor(serial) - SERIAL_EPOCH

export const daysInMonth = (year: number, month: number): number => ymd(fromYmd(year, month + 1, 1) - 1).day

/** `months` after `start`, on the same day of the month or the month's last day when it is shorter. */
export function addMonths(start: number, months: number): number {
  const { year, month, day } = ymd(start)
  const total = (year * 12 + (month - 1)) + months
  const y = Math.floor(total / 12)
  const m = total - y * 12 + 1
  return fromYmd(y, m, Math.min(day, daysInMonth(y, m)))
}

export function fiscalYearOf(day: number, fiscalYearEndMonth: number): number {
  const { year, month } = ymd(day)
  return month <= fiscalYearEndMonth ? year : year + 1
}

export function fiscalQuarterOf(day: number, fiscalYearEndMonth: number): number {
  const { month } = ymd(day)
  return Math.floor(((month - fiscalYearEndMonth - 1 + 24) % 12) / 3) + 1
}

/** Why the spec cannot make periods, or null. */
export function periodProblem(spec: PeriodSpec): string | null {
  const first = dayOf(spec.firstPeriodStart)
  if (first === null) return 'The first period start is not a date (use YYYY-MM-DD).'
  if (!(spec.periodicity in MONTHS)) return 'Choose months, quarters, half years or years.'
  if (!Number.isInteger(spec.count) || spec.count < 1) return 'The number of periods must be a whole number of at least 1.'
  if (!Number.isInteger(spec.fiscalYearEndMonth) || spec.fiscalYearEndMonth < 1 || spec.fiscalYearEndMonth > 12) return 'The fiscal year end month must be 1 to 12.'
  const months = MONTHS[spec.periodicity]
  if (spec.stubStart !== undefined) {
    const stub = dayOf(spec.stubStart)
    if (stub === null) return 'The stub start is not a date (use YYYY-MM-DD).'
    const firstEnd = addMonths(first, months) - 1
    if (stub <= first || stub > firstEnd) return `The stub start must fall inside the first period, after ${spec.firstPeriodStart} and no later than ${isoOf(firstEnd)}.`
  }
  if (spec.stubEnd !== undefined) {
    const stub = dayOf(spec.stubEnd)
    if (stub === null) return 'The stub end is not a date (use YYYY-MM-DD).'
    const lastStart = addMonths(first, months * (spec.count - 1))
    const lastEnd = addMonths(first, months * spec.count) - 1
    if (stub < lastStart || stub >= lastEnd) return `The stub end must fall inside the last period, from ${isoOf(lastStart)} and before ${isoOf(lastEnd)}.`
    if (spec.stubStart !== undefined && spec.count === 1 && stub < dayOf(spec.stubStart)!) return 'The stub end is before the stub start.'
  }
  if (spec.actualsThrough !== undefined && dayOf(spec.actualsThrough) === null) return 'Actuals through is not a date (use YYYY-MM-DD).'
  return null
}

/** Every period of a timeline. Throws when the spec is not valid (check `periodProblem` first). */
export function computePeriods(spec: PeriodSpec): Period[] {
  const problem = periodProblem(spec)
  if (problem) throw new Error(problem)
  const first = dayOf(spec.firstPeriodStart)!
  const months = MONTHS[spec.periodicity]
  const fye = spec.fiscalYearEndMonth
  const actualsThrough = spec.actualsThrough !== undefined ? dayOf(spec.actualsThrough)! : null
  const out: Period[] = []
  let next = first
  for (let i = 0; i < spec.count; i++) {
    let start = next
    next = addMonths(first, months * (i + 1))
    let end = next - 1
    let stub = false
    if (i === 0 && spec.stubStart !== undefined) {
      start = dayOf(spec.stubStart)!
      stub = true
    }
    if (i === spec.count - 1 && spec.stubEnd !== undefined) {
      end = dayOf(spec.stubEnd)!
      stub = true
    }
    const fiscalYear = fiscalYearOf(end, fye)
    const { year, month } = ymd(end)
    out.push({
      index: i + 1,
      start,
      end,
      days: end - start + 1,
      fiscalYear,
      fiscalQuarter: fiscalQuarterOf(end, fye),
      calendarYear: year,
      calendarQuarter: Math.floor((month - 1) / 3) + 1,
      calendarMonth: month,
      actual: actualsThrough !== null && end <= actualsThrough,
      firstOfFiscalYear: fiscalYearOf(start - 1, fye) !== fiscalYear,
      lastOfFiscalYear: fiscalYearOf(end + 1, fye) !== fiscalYear,
      stub,
    })
  }
  return out
}

/** Zero-based period containing the day, or null when it is outside the timeline. */
export function periodIndexAt(periods: readonly Period[], day: number): number | null {
  let lo = 0
  let hi = periods.length - 1
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    const p = periods[mid]
    if (day < p.start) hi = mid - 1
    else if (day > p.end) lo = mid + 1
    else return mid
  }
  return null
}

/**
 * How many periods of another length cover the same span: changing quarterly × 8 to monthly
 * gives 24, monthly × 7 to quarterly gives 3 (rounded up, so the span is never cut short).
 */
export function equivalentCount(count: number, from: PeriodSpec['periodicity'], to: PeriodSpec['periodicity']): number {
  return Math.max(1, Math.ceil((count * MONTHS[from]) / MONTHS[to]))
}

/** The first day of the fiscal year a day belongs to. */
export function fiscalYearStart(day: number, fiscalYearEndMonth: number): number {
  const fy = fiscalYearOf(day, fiscalYearEndMonth)
  return fiscalYearEndMonth === 12 ? fromYmd(fy, 1, 1) : fromYmd(fy - 1, fiscalYearEndMonth + 1, 1)
}
