/**
 * Home › Fill › Series: the values of a linear, growth or date series. Pure.
 */
export type SeriesType = 'linear' | 'growth' | 'date'
export type DateUnit = 'day' | 'weekday' | 'month' | 'year'

export interface SeriesRequest {
  start: number
  step: number
  /** Stop once the next value would pass this (in the direction of the step). */
  stop?: number | null
  /** At most this many values (the cells there are to fill), the start included. */
  count: number
  type: SeriesType
  dateUnit?: DateUnit
}

/** Hard cap, for a stop value far away with one cell selected. */
export const SERIES_MAX = 10_000

const DAY = 86_400_000
/** Excel's serial date for a UTC time (1900 system, with its leap-year bug accounted for). */
const toSerial = (ms: number) => ms / DAY + 25569
const fromSerial = (serial: number) => Math.round((serial - 25569) * DAY)

function addMonths(serial: number, months: number): number {
  const whole = Math.floor(serial)
  const date = new Date(fromSerial(whole))
  const day = date.getUTCDate()
  const target = new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth() + months, 1))
  const last = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)).getUTCDate()
  target.setUTCDate(Math.min(day, last))
  return toSerial(target.getTime()) + (serial - whole)
}

function addWeekdays(serial: number, days: number): number {
  let out = serial
  const direction = days < 0 ? -1 : 1
  for (let left = Math.abs(Math.trunc(days)); left > 0;) {
    out += direction
    const weekday = new Date(fromSerial(Math.floor(out))).getUTCDay()
    if (weekday !== 0 && weekday !== 6) left--
  }
  return out
}

/** The series, start first. Empty when the step is 0 with a stop value that is never reached. */
export function seriesValues(request: SeriesRequest): number[] {
  const { start, step, type } = request
  const stop = request.stop ?? null
  const limit = Math.max(1, Math.min(SERIES_MAX, Math.floor(request.count)))
  if (!Number.isFinite(start) || !Number.isFinite(step)) return []
  const next = (value: number, index: number): number => {
    if (type === 'growth') return value * step
    if (type === 'date') {
      const unit = request.dateUnit ?? 'day'
      if (unit === 'month') return addMonths(start, step * index)
      if (unit === 'year') return addMonths(start, 12 * step * index)
      if (unit === 'weekday') return addWeekdays(value, step)
      return value + step
    }
    return start + step * index
  }
  // The direction the values move in decides which side of the stop value ends the series.
  const second = next(start, 1)
  const rising = second >= start
  const past = (value: number) => stop !== null && (rising ? value > stop + 1e-9 : value < stop - 1e-9)
  const out: number[] = []
  let value = start
  for (let i = 0; i < limit; i++) {
    if (i > 0) value = next(value, i)
    if (!Number.isFinite(value) || past(value)) break
    // Tidy binary noise of repeated additions (0.1 + 0.2).
    out.push(Number.parseFloat(value.toPrecision(15)))
  }
  return out
}
