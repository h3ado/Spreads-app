/**
 * Scheduled refresh: when a data connection, a query or a pivot table refreshes by itself.
 *
 * Kept in the `SHEET_SCHEDULES_PLUGIN` resource (src/util/keyed-resource.ts), one entry per
 * item keyed `connection:<id>`, `query:<id>` or `pivot:<id>`. A connection without an entry
 * keeps using its own refresh setting (on open / every N minutes, src/connections/model.ts):
 * that is read as a schedule here, so there is one scheduler for everything. Pure: no engine.
 */

export const SCHEDULES_RESOURCE = 'SHEET_SCHEDULES_PLUGIN' as const
export const SET_SCHEDULE_MUTATION = 'schedules.mutation.set'

export type ItemKind = 'connection' | 'query' | 'pivot'
export const ITEM_KINDS: ItemKind[] = ['connection', 'query', 'pivot']
export const KIND_LABEL: Record<ItemKind, string> = { connection: 'Connection', query: 'Query', pivot: 'PivotTable' }

export type ScheduleMode = 'interval' | 'daily' | 'weekdays' | 'open'

export interface Schedule {
  mode: ScheduleMode
  /** `interval`: minutes between runs (1 to 1,440). */
  minutes?: number
  /** `daily` / `weekdays`: local time "HH:MM" (24-hour). */
  time?: string
  /** Kept but not run by the timer (Run now still works). */
  paused?: boolean
  /** A run missed while the app was closed runs once when the workbook opens (default true). */
  catchUp?: boolean
  /** Status: when the last run finished (ISO) and how it went. */
  lastRun?: string
  lastResult?: 'ok' | 'error'
}

export const STATUS_FIELDS = ['lastRun', 'lastResult'] as const

export const MIN_MINUTES = 1
export const MAX_MINUTES = 24 * 60

export const keyOf = (kind: ItemKind, id: string): string => `${kind}:${id}`

export function parseKey(key: string): { kind: ItemKind; id: string } | null {
  const at = key.indexOf(':')
  const kind = key.slice(0, at) as ItemKind
  return at > 0 && ITEM_KINDS.includes(kind) && key.length > at + 1 ? { kind, id: key.slice(at + 1) } : null
}

const TIME = /^([01]\d|2[0-3]):([0-5]\d)$/

export function parseTime(time: string | undefined): { hour: number; minute: number } | null {
  const match = TIME.exec(time ?? '')
  return match ? { hour: Number(match[1]), minute: Number(match[2]) } : null
}

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)

/** A stored schedule, cleaned; null when it cannot be used. */
export function readSchedule(raw: unknown): Schedule | null {
  if (!isObject(raw)) return null
  const mode = raw.mode
  let out: Schedule
  if (mode === 'interval') {
    const minutes = typeof raw.minutes === 'number' && Number.isFinite(raw.minutes) ? Math.round(raw.minutes) : NaN
    if (!(minutes >= MIN_MINUTES && minutes <= MAX_MINUTES)) return null
    out = { mode, minutes }
  } else if (mode === 'daily' || mode === 'weekdays') {
    if (typeof raw.time !== 'string' || !parseTime(raw.time)) return null
    out = { mode, time: raw.time }
  } else if (mode === 'open') out = { mode }
  else return null
  if (raw.paused === true) out.paused = true
  if (raw.catchUp === false) out.catchUp = false
  if (typeof raw.lastRun === 'string' && raw.lastRun.length <= 40 && Number.isFinite(Date.parse(raw.lastRun))) out.lastRun = raw.lastRun
  if (raw.lastResult === 'ok' || raw.lastResult === 'error') out.lastResult = raw.lastResult
  return out
}

/** What a schedule does, without its status: a collaborator changing this pauses automatic refresh. */
export function scheduleDefinition(schedule: Schedule | null): string {
  if (!schedule) return ''
  const { mode, minutes, time, paused, catchUp } = schedule
  return JSON.stringify([mode, minutes ?? null, time ?? null, !!paused, catchUp !== false])
}

/** "Every 5 minutes", "Daily at 09:00", "Weekdays at 17:30", "When the workbook opens". */
export function describeSchedule(schedule: Schedule): string {
  switch (schedule.mode) {
    case 'interval': {
      const minutes = schedule.minutes ?? 60
      if (minutes % 60 === 0 && minutes >= 60) return minutes === 60 ? 'Every hour' : `Every ${minutes / 60} hours`
      return minutes === 1 ? 'Every minute' : `Every ${minutes} minutes`
    }
    case 'daily': return `Daily at ${schedule.time}`
    case 'weekdays': return `Weekdays at ${schedule.time}`
    case 'open': return 'When the workbook opens'
  }
}

/** A connection's own refresh setting as a schedule (null for manual). */
export function connectionSchedule(refresh: { mode: string; minutes?: number } | undefined): Schedule | null {
  if (refresh?.mode === 'interval') return { mode: 'interval', minutes: Math.min(MAX_MINUTES, Math.max(MIN_MINUTES, Math.round(refresh.minutes ?? 60))) }
  if (refresh?.mode === 'open') return { mode: 'open' }
  return null
}
