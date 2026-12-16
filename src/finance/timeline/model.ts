/**
 * Timelines: the period columns of a financial model (months, quarters, half years or years,
 * on a fiscal calendar, with optional stub periods and an actuals cut-off).
 *
 * Kept in the `SHEET_TIMELINE_PLUGIN` resource (src/util/keyed-resource.ts: `{ version: 1,
 * items: { [id]: Timeline } }`), one entry per timeline, changed only by
 * `timeline.mutation.set` (keyed `timeline.` in src/collab/ot/keyed.ts). Dates are stored as
 * ISO `YYYY-MM-DD` text and calculated as whole days (./periods.ts): no time zones, no DST.
 *
 * Pure: no engine, no DOM. Loaded on both threads (the functions read it in the worker).
 */
import { dayOf } from './periods'

export const TIMELINE_RESOURCE = 'SHEET_TIMELINE_PLUGIN' as const
export const SET_TIMELINE_MUTATION = 'timeline.mutation.set'

export type Periodicity = 'month' | 'quarter' | 'half' | 'year'
export const PERIODICITIES: readonly Periodicity[] = ['month', 'quarter', 'half', 'year']
export const MONTHS_PER_PERIOD: Record<Periodicity, number> = { month: 1, quarter: 3, half: 6, year: 12 }
export const PERIODICITY_LABEL: Record<Periodicity, string> = { month: 'Monthly', quarter: 'Quarterly', half: 'Half-yearly', year: 'Yearly' }

/** Most periods one timeline has (50 years of months). */
export const MAX_PERIODS = 600
/** Rows in a timeline's header block (./header.ts). */
export const TIMELINE_HEADER_HEIGHT = 7
/** Excel's last column index. */
export const MAX_COLUMN = 16_383

export interface Timeline {
  id: string
  /** Letters, digits and `_`, starting with a letter; used in the defined names `TL_<name>_…` and as the functions' timeline argument. */
  name: string
  sheetId: string
  /** Top-left cell of the header block: the row labels sit in this column, the periods start one column to the right. */
  anchor: { row: number; column: number }
  /** First day of the first (regular) period. */
  firstPeriodStart: string
  periodicity: Periodicity
  count: number
  /** Month (1–12) the fiscal year ends in: 6 for a June year end, 12 for calendar years. */
  fiscalYearEndMonth: number
  /** The first period starts later than its regular start (a short first period). */
  stubStart?: string
  /** The last period ends before its regular end (a short last period). */
  stubEnd?: string
  /** Periods ending on or before this day are Actuals; the rest are Forecast. */
  actualsThrough?: string
  /** Always 1 for now (two columns per period is a later extension). */
  columnsPerPeriod: 1
  /**
   * Registered over a header the workbook already had (Finance › Model › Recognise Model
   * Structure): the anchor row is that header row; no header block or TL_ names are written,
   * edited or cleared, and line items may start on the next row.
   */
  adopted?: true
}

/** What a caller supplies to create or change a timeline (id and anchor sheet aside). */
export type TimelineInput = Omit<Timeline, 'id' | 'columnsPerPeriod'> & { columnsPerPeriod?: 1 }

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const ID = /^[A-Za-z0-9_-]{1,64}$/
export const TIMELINE_NAME = /^[A-Za-z][A-Za-z0-9_]{0,30}$/

const isDate = (value: unknown): value is string => typeof value === 'string' && dayOf(value) !== null
const isIndex = (value: unknown, max: number): value is number => Number.isInteger(value) && (value as number) >= 0 && (value as number) <= max

/** A stored timeline, checked; null when it cannot be used (a file, a collaborator or undo may hand anything). */
export function readTimeline(raw: unknown, id?: string): Timeline | null {
  if (!isObject(raw)) return null
  const timelineId = id ?? raw.id
  if (typeof timelineId !== 'string' || !ID.test(timelineId)) return null
  if (typeof raw.name !== 'string' || !TIMELINE_NAME.test(raw.name)) return null
  if (typeof raw.sheetId !== 'string' || !raw.sheetId || raw.sheetId.length > 200) return null
  const anchor = isObject(raw.anchor) ? raw.anchor : null
  if (!anchor || !isIndex(anchor.row, 10_000_000) || !isIndex(anchor.column, MAX_COLUMN)) return null
  if (!isDate(raw.firstPeriodStart)) return null
  if (typeof raw.periodicity !== 'string' || !(PERIODICITIES as readonly string[]).includes(raw.periodicity)) return null
  if (!Number.isInteger(raw.count) || (raw.count as number) < 1 || (raw.count as number) > MAX_PERIODS) return null
  if (!Number.isInteger(raw.fiscalYearEndMonth) || (raw.fiscalYearEndMonth as number) < 1 || (raw.fiscalYearEndMonth as number) > 12) return null
  const timeline: Timeline = {
    id: timelineId,
    name: raw.name,
    sheetId: raw.sheetId,
    anchor: { row: anchor.row as number, column: anchor.column as number },
    firstPeriodStart: raw.firstPeriodStart,
    periodicity: raw.periodicity as Periodicity,
    count: raw.count as number,
    fiscalYearEndMonth: raw.fiscalYearEndMonth as number,
    columnsPerPeriod: 1,
  }
  if (isDate(raw.stubStart)) timeline.stubStart = raw.stubStart
  if (isDate(raw.stubEnd)) timeline.stubEnd = raw.stubEnd
  if (isDate(raw.actualsThrough)) timeline.actualsThrough = raw.actualsThrough
  if (raw.adopted === true) timeline.adopted = true
  return timeline
}

/** Rows the timeline's header takes: the 7-row block, or the one adopted header row. */
export const headerHeightOf = (timeline: Pick<Timeline, 'adopted'>): number => (timeline.adopted ? 1 : TIMELINE_HEADER_HEIGHT)

export const timelineDefinition = (timeline: Timeline | null): string => (timeline ? JSON.stringify(timeline) : '')

export const newTimelineId = (): string => `tl-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`

/** Column of the first period. */
export const firstColumn = (timeline: Pick<Timeline, 'anchor'>): number => timeline.anchor.column + 1
/** Column of the last period. */
export const lastColumn = (timeline: Pick<Timeline, 'anchor' | 'count' | 'columnsPerPeriod'>): number => timeline.anchor.column + timeline.count * timeline.columnsPerPeriod

/** Zero-based period at a column, or null when the column is not one of the timeline's. */
export function periodAtColumn(timeline: Pick<Timeline, 'anchor' | 'count' | 'columnsPerPeriod'>, column: number): number | null {
  const offset = column - firstColumn(timeline)
  if (offset < 0) return null
  const index = Math.floor(offset / timeline.columnsPerPeriod)
  return index < timeline.count ? index : null
}

/** Column of a zero-based period. */
export const columnOfPeriod = (timeline: Pick<Timeline, 'anchor' | 'columnsPerPeriod'>, index: number): number => firstColumn(timeline) + index * timeline.columnsPerPeriod

/** Finds a timeline by name, case-insensitively. */
export const byName = <T extends Pick<Timeline, 'name'>>(timelines: readonly T[], name: string): T | undefined =>
  timelines.find((t) => t.name.toUpperCase() === name.trim().toUpperCase())

/**
 * The timeline a formula on `sheetId` at `row`, `column` means when it names none: one on that
 * sheet whose columns contain the cell (the nearest header block above it when several do),
 * else the workbook's only timeline. Undefined when that is not clear.
 */
export function timelineForCell<T extends Pick<Timeline, 'sheetId' | 'anchor' | 'count' | 'columnsPerPeriod'>>(timelines: readonly T[], sheetId: string, row: number, column: number): T | undefined {
  const here = timelines.filter((t) => t.sheetId === sheetId && periodAtColumn(t, column) !== null)
  if (here.length === 1) return here[0]
  if (here.length > 1) {
    const above = here.filter((t) => t.anchor.row <= row).sort((a, b) => b.anchor.row - a.anchor.row)
    return above[0] ?? here.sort((a, b) => a.anchor.row - b.anchor.row)[0]
  }
  return timelines.length === 1 ? timelines[0] : undefined
}
