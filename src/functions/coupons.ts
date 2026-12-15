import type { BaseValueObject } from '@univerjs/engine-formula'
import { builtin, value } from './builtin'
import { number } from './helpers'

/**
 * The coupon schedule behind COUPPCD, COUPNCD, COUPNUM, COUPDAYS, COUPDAYBS, COUPDAYSNC,
 * PRICE, YIELD, DURATION and MDURATION, corrected.
 *
 * Excel's coupon dates are the maturity date moved back by whole coupon periods
 * (EDATE(maturity, -k*12/frequency)), and all fall on the last day of the month when the
 * maturity does. The previous coupon date is the last one on or before settlement, so a
 * settlement on a coupon date starts a period (COUPDAYBS 0).
 *
 * Univer 1.6.3 steps back one period at a time from a date it has already clamped, so a
 * maturity on the 29th or 30th drifts after the first February: COUPNCD(2011-03-15,
 * 2013-08-30, 2) gave 2011-08-28 instead of 2011-08-30 (and COUPDAYS 181 instead of 183).
 * It also compared a settlement of 2011-02-28 with "2011-02-29" for a 2016-02-29 maturity
 * and put the settlement in the period before. The functions here let Univer validate the
 * arguments and return its errors, then recalculate with the corrected schedule using
 * Univer's own formulas (day counts, E - A for DSC in PRICE, the DURATION offset, the YIELD
 * iteration), so nothing else changes.
 */

const MS_PER_DAY = 86_400_000
const EPOCH = Date.UTC(1899, 11, 30)

interface Ymd { year: number, month: number, day: number }

function toYmd(serial: number): Ymd {
  const date = new Date(EPOCH + serial * MS_PER_DAY)
  return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate() }
}

const fromYmd = (year: number, month: number, day: number) => Math.round((Date.UTC(year, month - 1, day) - EPOCH) / MS_PER_DAY)
export const daysInMonth = (year: number, month: number) => new Date(Date.UTC(year, month, 0)).getUTCDate()
const isLastDayOfMonth = ({ year, month, day }: Ymd) => day === daysInMonth(year, month)

/** EDATE: the same day `months` later, clamped to the end of a shorter month. */
export function addMonths(serial: number, months: number, endOfMonth = false): number {
  const { year, month, day } = toYmd(serial)
  const index = year * 12 + (month - 1) + months
  const y = Math.floor(index / 12)
  const m = index - y * 12 + 1
  const last = daysInMonth(y, m)
  return fromYmd(y, m, endOfMonth ? last : Math.min(day, last))
}

export interface CouponSchedule {
  /** Previous coupon date: the last one on or before settlement. */
  pcd: number
  /** Next coupon date: the first one after settlement. */
  ncd: number
  /** Coupons payable between settlement and maturity. */
  count: number
}

/** Serial numbers in (whole days), settlement before maturity, frequency 1, 2 or 4. */
export function couponSchedule(settlement: number, maturity: number, frequency: number): CouponSchedule {
  const step = 12 / frequency
  const endOfMonth = isLastDayOfMonth(toYmd(maturity))
  const at = (k: number) => addMonths(maturity, -k * step, endOfMonth)
  const s = toYmd(settlement)
  const m = toYmd(maturity)
  // Start from an estimate of the number of periods, then settle on the exact one.
  let k = Math.max(0, Math.floor(((m.year - s.year) * 12 + (m.month - s.month)) / step) - 1)
  while (k > 0 && at(k - 1) <= settlement) k--
  while (at(k) > settlement) k++
  return { pcd: at(k), ncd: at(k - 1), count: k }
}

// ---------------------------------------------------------------------------
// Day counts, as Univer counts them (getTwoDateDaysByBasis), for whole-day serials
// ---------------------------------------------------------------------------

/** 30/360 US (NASD) as Excel's YEARFRAC basis 0: last day of February counts as the 30th. */
export function days360Us(start: number, end: number): number {
  const a = toYmd(start)
  const b = toYmd(end)
  const startFebEnd = a.month === 2 && isLastDayOfMonth(a)
  const endFebEnd = b.month === 2 && isLastDayOfMonth(b)
  let d1 = a.day
  let d2 = b.day
  if (startFebEnd && endFebEnd) d2 = 30
  if (startFebEnd || d1 === 31) d1 = 30
  if (d2 === 31 && d1 >= 30) d2 = 30
  return (b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1)
}

/** 30E/360 (European): the 31st counts as the 30th at either end. */
export function days360Eu(start: number, end: number): number {
  const a = toYmd(start)
  const b = toYmd(end)
  return (b.year - a.year) * 360 + (b.month - a.month) * 30 + (Math.min(b.day, 30) - Math.min(a.day, 30))
}

/** Days between two dates under an Excel basis (0-4), never negative (as Univer's helper). */
export function basisDays(start: number, end: number, basis: number): number {
  const [from, to] = start <= end ? [start, end] : [end, start]
  if (basis === 0) return days360Us(from, to)
  if (basis === 4) return days360Eu(from, to)
  return to - from
}

export interface CouponDays extends CouponSchedule {
  /** COUPDAYS: days in the coupon period holding settlement. */
  e: number
  /** COUPDAYBS: days from the period's start to settlement. */
  a: number
}

export function couponDays(settlement: number, maturity: number, frequency: number, basis: number): CouponDays {
  const schedule = couponSchedule(settlement, maturity, frequency)
  const e = basis === 1 ? schedule.ncd - schedule.pcd : (basis === 3 ? 365 : 360) / frequency
  return { ...schedule, e, a: basisDays(schedule.pcd, settlement, basis) }
}

// ---------------------------------------------------------------------------
// Prices, yields and durations (Univer's formulas over the corrected schedule)
// ---------------------------------------------------------------------------

export function bondPrice(settlement: number, maturity: number, rate: number, yld: number, redemption: number, frequency: number, basis: number): number {
  const { count: n, e, a } = couponDays(settlement, maturity, frequency, basis)
  const coupon = (100 * rate) / frequency
  const dsc = e - a
  if (n === 1) return (coupon + redemption) / ((yld / frequency) * (dsc / e) + 1) - (coupon * a) / e
  let price = redemption / (1 + yld / frequency) ** (n - 1 + dsc / e)
  for (let k = 1; k <= n; k++) price += coupon / (1 + yld / frequency) ** (k - 1 + dsc / e)
  return price - (coupon * a) / e
}

export function bondYield(settlement: number, maturity: number, rate: number, price: number, redemption: number, frequency: number, basis: number): number {
  const { count: n, e, a } = couponDays(settlement, maturity, frequency, basis)
  if (n > 1) {
    // Univer's iteration (a secant step on a 1% change of the yield), kept so results match it.
    let yld = rate || 0.01
    let eps = bondPrice(settlement, maturity, rate, yld, redemption, frequency, basis) - price
    for (let i = 0; i < 100 && Math.abs(eps) > 1e-7; i++) {
      const shifted = bondPrice(settlement, maturity, rate, 1.01 * yld, redemption, frequency, basis)
      yld += (-eps / (shifted - price - eps)) * yld * 0.01
      eps = bondPrice(settlement, maturity, rate, yld, redemption, frequency, basis) - price
    }
    return yld
  }
  const dsr = basisDays(settlement, maturity, basis)
  const base = price / 100 + ((a / e) * rate) / frequency
  return ((redemption / 100 + rate / frequency - base) / base) * ((frequency * e) / dsr)
}

/** Periods from settlement to each coupon k = 1..count, as DURATION counts them. */
export function couponTimes(settlement: number, maturity: number, frequency: number, basis: number): number[] {
  const { count, e, a } = couponDays(settlement, maturity, frequency, basis)
  const offset = (e - a) / e - 1
  return Array.from({ length: count }, (_, i) => i + 1 + offset)
}

/** Macaulay duration in years (DURATION). */
export function bondDuration(settlement: number, maturity: number, coupon: number, yld: number, frequency: number, basis: number): number {
  const times = couponTimes(settlement, maturity, frequency, basis)
  const v = 1 + yld / frequency
  const c = (coupon * 100) / frequency
  let weighted = 0
  let price = 0
  times.forEach((t, i) => {
    const flow = (c + (i === times.length - 1 ? 100 : 0)) / v ** t
    weighted += t * flow
    price += flow
  })
  return weighted / price / frequency
}

// ---------------------------------------------------------------------------
// The functions
// ---------------------------------------------------------------------------

/** A date argument as a whole serial number, or null when it is not a plain number (Univer's value is kept then). */
function serialOf(arg: BaseValueObject | undefined): number | null {
  const cell = arg && arg.isArray() ? (arg as unknown as { get(r: number, c: number): BaseValueObject | null }).get(0, 0) : arg
  if (!cell || cell.isNull() || cell.isBoolean() || cell.isError()) return null
  const raw = cell.getValue()
  const n = typeof raw === 'number' ? raw : String(raw).trim() === '' ? Number.NaN : Number(raw)
  return Number.isFinite(n) ? Math.floor(n) : null
}

function numberOf(arg: BaseValueObject | undefined, fallback: number): number | null {
  if (!arg || arg.isNull()) return fallback
  const cell = arg.isArray() ? (arg as unknown as { get(r: number, c: number): BaseValueObject | null }).get(0, 0) : arg
  if (!cell || cell.isNull()) return fallback
  const n = Number(cell.getValue())
  return Number.isFinite(n) ? n : null
}

/**
 * Wraps a Univer coupon function: Univer checks the arguments and its errors stand; a number it
 * returns is replaced by `compute` over the corrected schedule. `compute` returns null to keep Univer's value.
 */
function corrected(name: string, compute: (args: BaseValueObject[]) => number | null) {
  return class extends builtin(name) {
    override calculate(...args: BaseValueObject[]) {
      const result = value(super.calculate(...args))
      if (!result.isNumber()) return result
      const fixed = compute(args)
      return fixed === null ? result : number(fixed)
    }
  }
}

/** Settlement, maturity, frequency and basis of a COUP* call, or null. */
function couponArgs(args: BaseValueObject[]) {
  const settlement = serialOf(args[0])
  const maturity = serialOf(args[1])
  const frequency = numberOf(args[2], Number.NaN)
  const basis = numberOf(args[3], 0)
  if (settlement === null || maturity === null || frequency === null || basis === null || settlement >= maturity) return null
  return { settlement, maturity, frequency: Math.floor(frequency), basis: Math.floor(basis) }
}

const coupon = (name: string, pick: (d: CouponDays, settlement: number, basis: number) => number) =>
  corrected(name, (args) => {
    const a = couponArgs(args)
    return a && pick(couponDays(a.settlement, a.maturity, a.frequency, a.basis), a.settlement, a.basis)
  })

export const CoupPcd = coupon('COUPPCD', (d) => d.pcd)
export const CoupNcd = coupon('COUPNCD', (d) => d.ncd)
export const CoupNum = coupon('COUPNUM', (d) => d.count)
export const CoupDays = coupon('COUPDAYS', (d) => d.e)
export const CoupDayBs = coupon('COUPDAYBS', (d) => d.a)
// Univer counts DSC directly from settlement to the next coupon date under the basis; kept.
export const CoupDaysNc = coupon('COUPDAYSNC', (d, settlement, basis) => basisDays(settlement, d.ncd, basis))

/** settlement, maturity, a, b, redemption?, frequency, basis for PRICE/YIELD (a, b = rate, yld or price). */
function bondArgs(args: BaseValueObject[], withRedemption: boolean) {
  const settlement = serialOf(args[0])
  const maturity = serialOf(args[1])
  const first = numberOf(args[2], Number.NaN)
  const second = numberOf(args[3], Number.NaN)
  const redemption = withRedemption ? numberOf(args[4], Number.NaN) : 100
  const offset = withRedemption ? 5 : 4
  const frequency = numberOf(args[offset], Number.NaN)
  const basis = numberOf(args[offset + 1], 0)
  if ([settlement, maturity, first, second, redemption, frequency, basis].some((v) => v === null || Number.isNaN(v))) return null
  return { settlement: settlement!, maturity: maturity!, first: first!, second: second!, redemption: redemption!, frequency: Math.floor(frequency!), basis: Math.floor(basis!) }
}

export const Price = corrected('PRICE', (args) => {
  const a = bondArgs(args, true)
  return a && bondPrice(a.settlement, a.maturity, a.first, a.second, a.redemption, a.frequency, a.basis)
})

export const Yield = corrected('YIELD', (args) => {
  const a = bondArgs(args, true)
  return a && bondYield(a.settlement, a.maturity, a.first, a.second, a.redemption, a.frequency, a.basis)
})

export const Duration = corrected('DURATION', (args) => {
  const a = bondArgs(args, false)
  return a && bondDuration(a.settlement, a.maturity, a.first, a.second, a.frequency, a.basis)
})

export const MDuration = corrected('MDURATION', (args) => {
  const a = bondArgs(args, false)
  return a && bondDuration(a.settlement, a.maturity, a.first, a.second, a.frequency, a.basis) / (1 + a.second / a.frequency)
})
