/**
 * The timeline API for other features (three-statement, debt and valuation builders, the
 * linter): read a workbook's timelines with their periods worked out and their columns, and
 * insert or regenerate them. Documented in ./README.md.
 *
 * `installTimeline` (./index.ts) registers the live service here; tests may call
 * `setTimelineService` themselves.
 */
import { columnLabel } from '../../audit/formula/parse'
import { HEADER_HEIGHT, headerName, type HeaderKey } from './header'
import { columnOfPeriod, firstColumn, headerHeightOf, lastColumn, periodAtColumn, type Timeline, type TimelineInput, timelineForCell } from './model'
import { computePeriods, isoOf, type Period } from './periods'
import type { TimelineService, UpdateOptions } from './service'

let service: TimelineService | null = null

export function setTimelineService(next: TimelineService | null): void {
  service = next
}

export function timelineService(): TimelineService | null {
  return service
}

/** A timeline with everything a builder lays out by. */
export interface ResolvedTimeline {
  timeline: Timeline
  periods: Period[]
  /** Sheet column (0-based) of each period, same order as `periods`. */
  columns: number[]
  firstColumn: number
  lastColumn: number
  /** First sheet row (0-based) below the header block: where a model's rows can start. */
  firstFreeRow: number
  /** Period columns that are Forecast / Actual. */
  forecastColumns: number[]
  actualColumns: number[]
  /** Column letter of a period (0-based index): `letter(0)` → "C". */
  letter(index: number): string
  /** Zero-based period at a sheet column, or null. */
  periodAt(column: number): number | null
  /** `TL_<name>_<key>`, for formulas such as `=INDEX(TL_Main_Days, …)`. */
  name(key: HeaderKey): string
  /** A period's start and end as `YYYY-MM-DD`. */
  dates(index: number): { start: string; end: string }
}

export function resolveTimeline(timeline: Timeline): ResolvedTimeline {
  const periods = computePeriods(timeline)
  const columns = periods.map((_, i) => columnOfPeriod(timeline, i))
  return {
    timeline,
    periods,
    columns,
    firstColumn: firstColumn(timeline),
    lastColumn: lastColumn(timeline),
    firstFreeRow: timeline.anchor.row + (timeline.adopted ? headerHeightOf(timeline) : HEADER_HEIGHT),
    forecastColumns: columns.filter((_, i) => !periods[i].actual),
    actualColumns: columns.filter((_, i) => periods[i].actual),
    letter: (index) => columnLabel(columns[index]),
    periodAt: (column) => periodAtColumn(timeline, column),
    name: (key) => headerName(timeline.name, key),
    dates: (index) => ({ start: isoOf(periods[index].start), end: isoOf(periods[index].end) }),
  }
}

/** All timelines of a workbook (empty before the feature is installed). */
export function listTimelines(unitId: string): Timeline[] {
  return service?.list(unitId) ?? []
}

/**
 * A workbook's timeline by name (case-insensitive) or id; with no name, the workbook's only
 * timeline. Null when there is no such timeline.
 */
export function getTimeline(unitId: string, name?: string): ResolvedTimeline | null {
  const timeline = service?.find(unitId, name)
  return timeline ? resolveTimeline(timeline) : null
}

/** The timeline the formulas in a cell use by default (./model.ts `timelineForCell`). */
export function timelineAt(unitId: string, sheetId: string, row: number, column: number): ResolvedTimeline | null {
  const timeline = timelineForCell(listTimelines(unitId), sheetId, row, column)
  return timeline ? resolveTimeline(timeline) : null
}

/** Inserts a timeline (header block, names, definition) as one undo step. */
export async function insertTimeline(unitId: string, input: TimelineInput): Promise<ResolvedTimeline> {
  if (!service) throw new Error('Timelines are not available.')
  return resolveTimeline(await service.insert(unitId, input))
}

/** Changes a timeline and regenerates its header block as one undo step. */
export async function updateTimeline(unitId: string, nameOrId: string, input: Partial<TimelineInput>, options?: UpdateOptions): Promise<ResolvedTimeline> {
  const found = service?.find(unitId, nameOrId)
  if (!service || !found) throw new Error(`There is no timeline called ${nameOrId}.`)
  return resolveTimeline(await service.update(unitId, found.id, input, options))
}
