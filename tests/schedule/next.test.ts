// Calendar schedules use the local time zone; pin one with a daylight-saving change.
process.env.TZ = 'America/New_York'

import { describe, expect, it } from 'vitest'
import { connectionSchedule, describeSchedule, parseKey, readSchedule, type Schedule, scheduleDefinition } from '../../src/schedule/model'
import { backoffMinutes, missedRun, nextAfterRun, nextRunAfter } from '../../src/schedule/next'

const local = (y: number, m: number, d: number, h = 0, min = 0) => new Date(y, m - 1, d, h, min).getTime()
const show = (ms: number | null) => (ms === null ? null : new Date(ms).toString().slice(0, 21))

describe('next run', () => {
  it('runs in the pinned time zone', () => {
    // 2026-03-08 is the US spring-forward day: noon is UTC-4, the day before UTC-5.
    expect(new Date(local(2026, 3, 7, 12)).getTimezoneOffset()).toBe(300)
    expect(new Date(local(2026, 3, 8, 12)).getTimezoneOffset()).toBe(240)
  })

  it('interval: minutes after the last run, in elapsed time (DST does not move it)', () => {
    const at = local(2026, 3, 8, 1, 30)
    expect(nextRunAfter({ mode: 'interval', minutes: 5 }, at)).toBe(at + 5 * 60_000)
    // 01:30 EST + 60 minutes is 03:30 EDT on the spring-forward day.
    expect(show(nextRunAfter({ mode: 'interval', minutes: 60 }, at))).toBe('Sun Mar 08 2026 03:30')
  })

  it('daily: the next HH:MM, today if still ahead, else tomorrow', () => {
    const daily: Schedule = { mode: 'daily', time: '09:00' }
    expect(show(nextRunAfter(daily, local(2026, 6, 10, 8, 59)))).toBe('Wed Jun 10 2026 09:00')
    expect(show(nextRunAfter(daily, local(2026, 6, 10, 9, 0)))).toBe('Thu Jun 11 2026 09:00')
    expect(show(nextRunAfter(daily, local(2026, 12, 31, 23, 0)))).toBe('Fri Jan 01 2027 09:00')
  })

  it('daily across a DST change stays at the same local time (23 and 25 hour days)', () => {
    const daily: Schedule = { mode: 'daily', time: '09:00' }
    const before = local(2026, 3, 7, 9, 0)
    const next = nextRunAfter(daily, before)!
    expect(show(next)).toBe('Sun Mar 08 2026 09:00')
    expect(next - before).toBe(23 * 3600_000)
    const fall = local(2026, 10, 31, 9, 0)
    const after = nextRunAfter(daily, fall)!
    expect(show(after)).toBe('Sun Nov 01 2026 09:00')
    expect(after - fall).toBe(25 * 3600_000)
  })

  it('a time skipped by spring-forward runs when the clock jumps past it; a repeated hour runs once', () => {
    const skipped: Schedule = { mode: 'daily', time: '02:30' }
    const next = nextRunAfter(skipped, local(2026, 3, 7, 12))!
    expect(show(next)).toBe('Sun Mar 08 2026 03:30')
    // Fall back: 01:30 happens twice on 2026-11-01. After the first, the next is the following day.
    const repeated: Schedule = { mode: 'daily', time: '01:30' }
    const first = nextRunAfter(repeated, local(2026, 10, 31, 12))!
    expect(show(first)).toBe('Sun Nov 01 2026 01:30')
    expect(show(nextRunAfter(repeated, first))).toBe('Mon Nov 02 2026 01:30')
    expect(nextRunAfter(repeated, first + 30 * 60_000)! - first).toBeGreaterThan(23 * 3600_000)
  })

  it('weekdays: Monday to Friday only', () => {
    const weekdays: Schedule = { mode: 'weekdays', time: '17:30' }
    // Friday 2026-06-12 after 17:30 → Monday 15th.
    expect(show(nextRunAfter(weekdays, local(2026, 6, 12, 18)))).toBe('Mon Jun 15 2026 17:30')
    expect(show(nextRunAfter(weekdays, local(2026, 6, 13, 9)))).toBe('Mon Jun 15 2026 17:30')
    expect(show(nextRunAfter(weekdays, local(2026, 6, 15, 9)))).toBe('Mon Jun 15 2026 17:30')
    expect(show(nextRunAfter(weekdays, local(2026, 6, 16, 17, 31)))).toBe('Wed Jun 17 2026 17:30')
  })

  it('on open never runs by the clock', () => {
    expect(nextRunAfter({ mode: 'open' }, Date.now())).toBeNull()
  })

  it('missed runs while closed: one catch-up, however many were missed; none when turned off', () => {
    const daily: Schedule = { mode: 'daily', time: '09:00' }
    const lastRun = local(2026, 6, 1, 9, 0)
    expect(missedRun(daily, lastRun, local(2026, 6, 1, 20))).toBe(false)
    expect(missedRun(daily, lastRun, local(2026, 6, 2, 9, 0))).toBe(true)
    expect(missedRun(daily, lastRun, local(2026, 6, 20, 9, 0))).toBe(true)
    expect(missedRun({ ...daily, catchUp: false }, lastRun, local(2026, 6, 20))).toBe(false)
    expect(missedRun(daily, null, local(2026, 6, 20))).toBe(false)
    // Weekend days are not missed runs of a weekdays schedule.
    expect(missedRun({ mode: 'weekdays', time: '09:00' }, local(2026, 6, 12, 9, 0), local(2026, 6, 15, 8))).toBe(false)
    expect(missedRun({ mode: 'weekdays', time: '09:00' }, local(2026, 6, 12, 9, 0), local(2026, 6, 15, 9, 1))).toBe(true)
    expect(missedRun({ mode: 'interval', minutes: 30 }, local(2026, 6, 1, 9), local(2026, 6, 1, 9, 29))).toBe(false)
    expect(missedRun({ mode: 'interval', minutes: 30 }, local(2026, 6, 1, 9), local(2026, 6, 1, 9, 31))).toBe(true)
  })

  it('backs off interval runs after failures, calendar runs just wait for their time', () => {
    expect(backoffMinutes(5, 0)).toBe(5)
    expect(backoffMinutes(5, 1)).toBe(10)
    expect(backoffMinutes(5, 5)).toBe(40)
    expect(backoffMinutes(600, 3)).toBe(1440)
    const now = local(2026, 6, 10, 10)
    expect(nextAfterRun({ mode: 'interval', minutes: 5 }, now, 2)).toBe(now + 20 * 60_000)
    expect(show(nextAfterRun({ mode: 'daily', time: '09:00' }, now, 3))).toBe('Thu Jun 11 2026 09:00')
  })
})

describe('schedule model', () => {
  it('reads only usable schedules', () => {
    expect(readSchedule({ mode: 'interval', minutes: 5 })).toEqual({ mode: 'interval', minutes: 5 })
    expect(readSchedule({ mode: 'interval', minutes: 0 })).toBeNull()
    expect(readSchedule({ mode: 'interval', minutes: 1e9 })).toBeNull()
    expect(readSchedule({ mode: 'daily', time: '24:00' })).toBeNull()
    expect(readSchedule({ mode: 'weekdays', time: '07:05', paused: true, catchUp: false, lastRun: '2026-01-01T00:00:00Z', lastResult: 'ok', extra: 1 })).toEqual({ mode: 'weekdays', time: '07:05', paused: true, catchUp: false, lastRun: '2026-01-01T00:00:00Z', lastResult: 'ok' })
    expect(readSchedule({ mode: 'cron', time: '* * * * *' })).toBeNull()
    expect(readSchedule({ mode: 'open', lastRun: 'not a date' })).toEqual({ mode: 'open' })
  })

  it('status is not part of the definition (a collaborator recording a run is no change)', () => {
    expect(scheduleDefinition({ mode: 'interval', minutes: 5 })).toBe(scheduleDefinition({ mode: 'interval', minutes: 5, lastRun: '2026-01-01T00:00:00Z', lastResult: 'ok' }))
    expect(scheduleDefinition({ mode: 'interval', minutes: 5 })).not.toBe(scheduleDefinition({ mode: 'interval', minutes: 5, paused: true }))
  })

  it('describes schedules and reads connection settings and keys', () => {
    expect(describeSchedule({ mode: 'interval', minutes: 5 })).toBe('Every 5 minutes')
    expect(describeSchedule({ mode: 'interval', minutes: 120 })).toBe('Every 2 hours')
    expect(describeSchedule({ mode: 'weekdays', time: '08:15' })).toBe('Weekdays at 08:15')
    expect(connectionSchedule({ mode: 'interval', minutes: 5 })).toEqual({ mode: 'interval', minutes: 5 })
    expect(connectionSchedule({ mode: 'open' })).toEqual({ mode: 'open' })
    expect(connectionSchedule({ mode: 'manual' })).toBeNull()
    expect(parseKey('query:q:1')).toEqual({ kind: 'query', id: 'q:1' })
    expect(parseKey('sheet:x')).toBeNull()
  })
})
