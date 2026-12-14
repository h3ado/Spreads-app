/**
 * When a schedule runs next. Pure; times are epoch milliseconds, calendar times are the
 * computer's local time zone (built with the local `Date` constructor, so a daily 09:00 stays
 * 09:00 across a daylight-saving change).
 *
 * - interval: `minutes` after the last run (plain elapsed time; a DST change does not move it).
 * - daily / weekdays: the first HH:MM strictly after `after` (weekdays: Monday to Friday).
 *   A time that does not exist on a spring-forward day (02:30 when clocks jump 02:00 → 03:00)
 *   is the moment the clock jumps past it (03:30 local, as `Date` resolves it); a time that
 *   happens twice on a fall-back day runs once, at the first.
 * - open: never by the clock.
 */
import { parseTime, type Schedule } from './model'

const MINUTE = 60_000

/** The first local HH:MM strictly after `after`, on a day `allowed` accepts. */
function nextLocalTime(after: number, hour: number, minute: number, allowed: (weekday: number) => boolean): number {
  const start = new Date(after)
  for (let day = 0; day <= 8; day++) {
    const candidate = new Date(start.getFullYear(), start.getMonth(), start.getDate() + day, hour, minute, 0, 0)
    // The weekday of the calendar date itself (a candidate pushed past midnight keeps its date's weekday).
    const weekday = new Date(start.getFullYear(), start.getMonth(), start.getDate() + day, 12).getDay()
    if (candidate.getTime() > after && allowed(weekday)) return candidate.getTime()
  }
  return after + 24 * 60 * MINUTE
}

const everyDay = () => true
const weekday = (day: number) => day >= 1 && day <= 5

/** The next run after `after` (ms), or null for schedules the clock never runs. */
export function nextRunAfter(schedule: Schedule, after: number): number | null {
  switch (schedule.mode) {
    case 'interval': return after + Math.max(1, schedule.minutes ?? 60) * MINUTE
    case 'daily':
    case 'weekdays': {
      const time = parseTime(schedule.time)
      if (!time) return null
      return nextLocalTime(after, time.hour, time.minute, schedule.mode === 'daily' ? everyDay : weekday)
    }
    default: return null
  }
}

/**
 * Whether a run fell due while the app was closed: the first run after the last one (or
 * after `since`, when the item never ran) is at or before `now`. However many were missed,
 * this is one run.
 */
export function missedRun(schedule: Schedule, lastRun: number | null, now: number): boolean {
  if (lastRun === null || schedule.catchUp === false) return false
  const next = nextRunAfter(schedule, lastRun)
  return next !== null && next <= now
}

const MAX_BACKOFF_FACTOR = 8

/**
 * After a failed interval run the wait doubles for each failure in a row (at most 8 times the
 * interval, and never more than a day unless the interval itself is longer).
 */
export function backoffMinutes(minutes: number, failures: number): number {
  if (failures <= 0) return minutes
  return Math.min(minutes * Math.min(2 ** failures, MAX_BACKOFF_FACTOR), Math.max(minutes, 24 * 60))
}

/**
 * When an item runs next after a run that finished at `now`: interval schedules back off after
 * failures, calendar schedules simply wait for their next time.
 */
export function nextAfterRun(schedule: Schedule, now: number, failures: number): number | null {
  if (schedule.mode === 'interval') return now + backoffMinutes(Math.max(1, schedule.minutes ?? 60), failures) * MINUTE
  return nextRunAfter(schedule, now)
}
