/**
 * Timeline functions, evaluated for the COLUMN of the calling cell, so one formula filled right
 * gives each period's value:
 *
 *   PERIOD.START([timeline], [offset])   first day (date serial)
 *   PERIOD.END([timeline], [offset])     last day
 *   PERIOD.DAYS([timeline], [offset])    days in the period
 *   PERIOD.INDEX([timeline], [offset])   1-based period number
 *   PERIOD.FLAG(type, [timeline])        TRUE/FALSE: "actual", "forecast", "first_of_fy", "last_of_fy", "stub"
 *   FY([timeline]) / FQ([timeline])      fiscal year (2025, shown FY2025) / fiscal quarter (1–4)
 *   PERIOD.AT(date, [timeline])          1-based period containing the date (any cell)
 *
 * `timeline` is a timeline's name ("Main"); omitted or "", it is the timeline whose columns
 * contain the cell on its sheet, else the workbook's only timeline (./model.ts
 * `timelineForCell`). `offset` moves that many periods (−1: the previous period). A cell outside
 * the timeline's columns, or an offset past either end, gives #N/A; an unknown timeline #REF!;
 * a bad flag type #VALUE!.
 *
 * Loaded on both threads like every custom function (no DOM imports). The UI thread owns the
 * timelines (src/finance/timeline/service.ts) and posts a copy to the formula worker whenever
 * they change, then recalculates; this module keeps that copy.
 */
import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction, NumberValueObject } from '@univerjs/engine-formula'
import { describe, error, ErrorType, FunctionType, isError, logical, number, omitted, scalar, toNumber, toText } from '../../functions/helpers'
import { byName, periodAtColumn, readTimeline, type Timeline, timelineForCell } from './model'
import { computePeriods, dayOfSerial, type Period, periodIndexAt, serialOf } from './periods'

export const TIMELINE_CACHE_MESSAGE = 'spreadsheet-app.timeline.timelines'

/** Every open workbook's timelines, by unit id. */
const cache = new Map<string, Timeline[]>()
const periodCache = new Map<string, Period[]>()

/** Replaces the copy of the timelines (all open workbooks). Entries are re-checked. */
export function setTimelines(units: Record<string, readonly unknown[]>): void {
  cache.clear()
  for (const [unitId, list] of Object.entries(units)) {
    if (!Array.isArray(list)) continue
    const timelines = list.map((raw) => readTimeline(raw)).filter((t): t is Timeline => t !== null)
    if (timelines.length) cache.set(unitId, timelines)
  }
  if (periodCache.size > 200) periodCache.clear()
}

/** The copy (tests and the lint context on the UI thread read it too). */
export function timelinesOf(unitId: string): readonly Timeline[] {
  return cache.get(unitId) ?? []
}

/** Worker side: take the timelines the UI thread posts. */
export function installTimelineWorkerBridge(): void {
  const scope = globalThis as unknown as { addEventListener?: (type: 'message', listener: (event: MessageEvent) => void) => void; document?: unknown }
  if (scope.document) return
  scope.addEventListener?.('message', (event) => {
    const data = event.data as { type?: unknown; units?: Record<string, unknown[]> } | null
    if (data?.type === TIMELINE_CACHE_MESSAGE && data.units && typeof data.units === 'object') setTimelines(data.units)
  })
}

/** Periods of a timeline, computed once per definition. */
export function periodsOf(timeline: Timeline): Period[] {
  const key = JSON.stringify(timeline)
  let periods = periodCache.get(key)
  if (!periods) {
    try {
      periods = computePeriods(timeline)
    } catch {
      periods = []
    }
    periodCache.set(key, periods)
  }
  return periods
}

const DATE_PATTERN = 'yyyy-mm-dd'
const date = (day: number): BaseValueObject => NumberValueObject.create(serialOf(day), DATE_PATTERN)

abstract class TimelineFunction extends BaseFunction {
  /** The timeline the call means, or the error to return. */
  protected timeline(arg: FunctionVariantType | undefined): Timeline | BaseValueObject {
    const timelines = cache.get(this.unitId ?? '') ?? []
    if (!omitted(arg)) {
      const name = toText(scalar(arg))
      if (isError(name)) return name
      if (name.trim()) return byName(timelines, name) ?? error(ErrorType.REF)
    }
    return timelineForCell(timelines, this.subUnitId ?? '', this.row, this.column) ?? error(ErrorType.NA)
  }

  /** The period of the calling cell's column, moved by `offset`; or the error. */
  protected period(arg: FunctionVariantType | undefined, offsetArg?: FunctionVariantType): Period | BaseValueObject {
    const timeline = this.timeline(arg)
    if (!isTimeline(timeline)) return timeline
    let offset = 0
    if (!omitted(offsetArg)) {
      const value = toNumber(scalar(offsetArg))
      if (isError(value)) return value
      offset = Math.trunc(value)
    }
    const here = periodAtColumn(timeline, this.column)
    if (here === null) return error(ErrorType.NA)
    return periodsOf(timeline)[here + offset] ?? error(ErrorType.NA)
  }
}

const isTimeline = (value: Timeline | BaseValueObject): value is Timeline => typeof (value as Timeline).firstPeriodStart === 'string'
const isPeriod = (value: Period | BaseValueObject): value is Period => typeof (value as Period).days === 'number'

export class PeriodStart extends TimelineFunction {
  override minParams = 0
  override maxParams = 2
  override calculate(timeline?: FunctionVariantType, offset?: FunctionVariantType): BaseValueObject {
    const p = this.period(timeline, offset)
    return isPeriod(p) ? date(p.start) : p
  }
}

export class PeriodEnd extends TimelineFunction {
  override minParams = 0
  override maxParams = 2
  override calculate(timeline?: FunctionVariantType, offset?: FunctionVariantType): BaseValueObject {
    const p = this.period(timeline, offset)
    return isPeriod(p) ? date(p.end) : p
  }
}

export class PeriodDays extends TimelineFunction {
  override minParams = 0
  override maxParams = 2
  override calculate(timeline?: FunctionVariantType, offset?: FunctionVariantType): BaseValueObject {
    const p = this.period(timeline, offset)
    return isPeriod(p) ? number(p.days) : p
  }
}

export class PeriodIndex extends TimelineFunction {
  override minParams = 0
  override maxParams = 2
  override calculate(timeline?: FunctionVariantType, offset?: FunctionVariantType): BaseValueObject {
    const p = this.period(timeline, offset)
    return isPeriod(p) ? number(p.index) : p
  }
}

export const FLAG_TYPES = ['actual', 'forecast', 'first_of_fy', 'last_of_fy', 'stub'] as const

export class PeriodFlag extends TimelineFunction {
  override minParams = 1
  override maxParams = 2
  override calculate(type: FunctionVariantType, timeline?: FunctionVariantType): BaseValueObject {
    const kind = toText(scalar(type))
    if (isError(kind)) return kind
    const flag = kind.trim().toLowerCase()
    if (!(FLAG_TYPES as readonly string[]).includes(flag)) return error(ErrorType.VALUE)
    const p = this.period(timeline)
    if (!isPeriod(p)) return p
    switch (flag) {
      case 'actual': return logical(p.actual)
      case 'forecast': return logical(!p.actual)
      case 'first_of_fy': return logical(p.firstOfFiscalYear)
      case 'last_of_fy': return logical(p.lastOfFiscalYear)
      default: return logical(p.stub)
    }
  }
}

export class FiscalYear extends TimelineFunction {
  override minParams = 0
  override maxParams = 1
  override calculate(timeline?: FunctionVariantType): BaseValueObject {
    const p = this.period(timeline)
    return isPeriod(p) ? NumberValueObject.create(p.fiscalYear, '"FY"0') : p
  }
}

export class FiscalQuarter extends TimelineFunction {
  override minParams = 0
  override maxParams = 1
  override calculate(timeline?: FunctionVariantType): BaseValueObject {
    const p = this.period(timeline)
    return isPeriod(p) ? number(p.fiscalQuarter) : p
  }
}

export class PeriodAt extends TimelineFunction {
  override minParams = 1
  override maxParams = 2
  override calculate(when: FunctionVariantType, timeline?: FunctionVariantType): BaseValueObject {
    const serial = toNumber(scalar(when))
    if (isError(serial)) return serial
    const t = this.timeline(timeline)
    if (!isTimeline(t)) return t
    const index = periodIndexAt(periodsOf(t), dayOfSerial(serial))
    return index === null ? error(ErrorType.NA) : number(index + 1)
  }
}

export const timelineFunctions = [
  [PeriodStart, 'PERIOD.START'],
  [PeriodEnd, 'PERIOD.END'],
  [PeriodDays, 'PERIOD.DAYS'],
  [PeriodIndex, 'PERIOD.INDEX'],
  [PeriodFlag, 'PERIOD.FLAG'],
  [PeriodAt, 'PERIOD.AT'],
  [FiscalYear, 'FY'],
  [FiscalQuarter, 'FQ'],
] as const

const TIMELINE_ARG: [string, string, string, 'optional'] = ['timeline', 'Name of the timeline (Finance › Timeline); leave out for the timeline above this column', '"Main"', 'optional']
const OFFSET_ARG: [string, string, string, 'optional'] = ['offset', 'Periods to move: -1 is the previous period', '-1', 'optional']
const F = FunctionType.Financial

export const timelineDescriptions = [
  describe('PERIOD.START', F, 'First day of the timeline period in this column', [TIMELINE_ARG, OFFSET_ARG]),
  describe('PERIOD.END', F, 'Last day of the timeline period in this column', [TIMELINE_ARG, OFFSET_ARG]),
  describe('PERIOD.DAYS', F, 'Number of days in the timeline period in this column', [TIMELINE_ARG, OFFSET_ARG]),
  describe('PERIOD.INDEX', F, 'Number (1, 2, …) of the timeline period in this column', [TIMELINE_ARG, OFFSET_ARG]),
  describe('PERIOD.FLAG', F, 'TRUE when the period in this column is of the given type', [
    ['type', '"actual", "forecast", "first_of_fy", "last_of_fy" or "stub"', '"forecast"'],
    TIMELINE_ARG,
  ]),
  describe('PERIOD.AT', F, 'Number of the timeline period that contains a date', [
    ['date', 'A date', 'DATE(2025,3,15)'],
    TIMELINE_ARG,
  ]),
  describe('FY', F, 'Fiscal year of the timeline period in this column (the year it ends in)', [TIMELINE_ARG]),
  describe('FQ', F, 'Fiscal quarter (1–4) of the timeline period in this column', [TIMELINE_ARG]),
]
