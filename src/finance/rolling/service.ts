/**
 * Rolling forecast on the Univer side: roll a timeline model forward one period (ONE undo step),
 * the Forecast vs Actual report, and driver re-forecast proposals.
 *
 * Roll forward, for the first Forecast period P of the timeline:
 *  1. the closing actuals (label → number, from a range or pasted) are matched to the model's
 *     line labels (the variance tool's matching: exact, then case/punctuation-insensitive);
 *  2. what the model forecast for P (value and formula) and for the next periods (values) goes into
 *     the hidden "Forecast archive" sheet, with a live link to the actual;
 *  3. P's forecast cells of the matched lines become the actual values (blue, the input
 *     convention); shared formulas touching them are written out first so nothing else changes;
 *  4. the timeline's actuals cut-off moves to P's end;
 *  5. when the forecast horizon is kept (`keepForecast`), one period is added at the end and every
 *     model row's last column is copied into it (formulas moved one column, numbers copied).
 *
 * No UI imports: runs headless in tests (tests/finance/rolling.test.ts).
 */
import type { FUniver, ICellData, Injector, IStyleData, Workbook, Worksheet } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { columnLabel, parseRef } from '../../audit/formula/parse'
import { quoteSheet } from '../../refs/mover'
import { KeyedResourceStore } from '../../util/keyed-resource'
import { type CellGrid, oneStep, type OneStep } from '../budgets/steps'
import { freeSheetName } from '../blocks/common'
import { INPUT_FONT } from '../convention'
import { shiftFormula } from '../integrity/refs'
import { cellStyle } from '../templates/builder'
import { getTimeline, listTimelines, type ResolvedTimeline, updateTimeline } from '../timeline/api'
import { HEADER_HEIGHT } from '../timeline/header'
import { timelineForCell } from '../timeline/model'
import { inferType, matchLabels, profitSign } from '../variance/model'
import {
  accuracyPoints, ARCHIVE_COL, ARCHIVE_HEADER_ROW, ARCHIVE_HEADERS, ARCHIVE_SHEET, type ArchiveRow, growthPattern, MAX_ROLLS, readSettings,
  REPORT_SHEET, type RollingSettings, type RollRecord, ROLLING_RESOURCE, SET_ROLLING_MUTATION, trailingGrowth, VINTAGE_PERIODS,
} from './model'

const INSERT_COL = 'sheet.command.insert-col'
const RIGHT = 1

export interface Area {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/** Where the closing actuals come from. */
export type ActualsSource =
  /** A column of labels and a column of numbers, same rows (a range, a query's or bank import's output, an SEC import column). */
  | { kind: 'range'; sheetId: string; labels: Area; values: Area }
  /** Label → number pairs (pasted text, tests). */
  | { kind: 'pairs'; pairs: Array<{ label: string; value: number | null }>; description?: string }

export interface RollOptions {
  /** Timeline name; the workbook's only timeline when left out. */
  timeline?: string
  source: ActualsSource
  /** Keep this many forecast periods by adding one at the end; null = don't add; undefined = as last time (first time: keep). */
  keepForecast?: number | null
  /** Line keys (`sheetId:row`) not to replace even when matched. */
  skip?: string[]
}

export interface PreviewLine {
  key: string
  sheetId: string
  sheetName: string
  row: number
  label: string
  forecast: number | null
  formula: string
  actual: number | null
  how: 'exact' | 'normalised' | 'mapped'
}

export interface RollPreview {
  timeline: string
  period: number
  periodEnd: string
  column: number
  lines: PreviewLine[]
  /** Source labels no line matched. */
  unusedSource: string[]
  /** Forecast periods before / after. */
  forecastPeriods: number
  keepForecast: number | null
  extend: boolean
}

export interface RollResult extends RollPreview {
  replaced: number
  filled: number
  skippedFill: string[]
  archiveSheetId: string
}

export interface DriverProposal {
  key: string
  line: string
  sheetId: string
  row: number
  driverSheetId: string
  driverRow: number
  driverColumn: number
  /** `Sheet!E5` */
  driver: string
  current: number | null
  suggested: number
  periods: number
  basis: string
}

const isNum = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v)

function stamp(ms: number): string {
  const d = new Date(ms)
  const p = (n: number) => String(n).padStart(2, '0')
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`
}

export class RollingService {
  readonly store: KeyedResourceStore<RollingSettings>

  constructor(private readonly injector: Injector, private readonly api: FUniver, private readonly options: { now?: () => number } = {}) {
    this.store = new KeyedResourceStore<RollingSettings>(injector, {
      resource: ROLLING_RESOURCE,
      mutation: SET_ROLLING_MUTATION,
      read: (raw, key) => readSettings(raw, key),
      definition: (item) => JSON.stringify(item ? { keep: item.keepForecast } : null),
      max: 100,
    })
  }

  dispose(): void {
    this.store.dispose()
  }

  private now(): number {
    return this.options.now?.() ?? Date.now()
  }

  settings(unitId: string, timelineId: string): RollingSettings | null {
    return this.store.get(unitId, `timeline:${timelineId}`)
  }

  private workbook(unitId: string): Workbook {
    const workbook = this.injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
    if (!workbook) throw new Error('The workbook is not open.')
    return workbook
  }

  private formulaAt(unitId: string, sheetId: string, row: number, column: number): string {
    const range = this.api.getWorkbook(unitId)?.getSheetBySheetId(sheetId)?.getRange(row, column)
    const f = range?.getFormula() ?? ''
    if (f) return f
    const raw = this.workbook(unitId).getSheetBySheetId(sheetId)?.getCellRaw(row, column)
    return typeof raw?.f === 'string' ? raw.f : ''
  }

  // ------------------------------------------------------------------ the model's lines

  timeline(unitId: string, name?: string): ResolvedTimeline {
    const t = getTimeline(unitId, name)
    if (!t) throw new Error(name ? `There is no timeline called ${name}.` : listTimelines(unitId).length ? 'Choose a timeline: this workbook has several.' : 'This workbook has no timeline (Finance › Timeline › Insert Timeline).')
    return t
  }

  /** The first Forecast period, after an unbroken run of Actual ones. */
  closingPeriod(t: ResolvedTimeline): number {
    const k = t.periods.findIndex((p) => !p.actual)
    if (k < 0) throw new Error(`Every period of ${t.timeline.name} is already Actual.`)
    if (t.periods.slice(k).some((p) => p.actual)) throw new Error(`${t.timeline.name}'s Actual periods are not all before its Forecast ones.`)
    return k
  }

  /** Sheets whose period columns are this timeline's (its own sheet; others when it is the only timeline). */
  private scopeSheets(unitId: string, t: ResolvedTimeline): Worksheet[] {
    const all = listTimelines(unitId)
    const own = new Set<string>()
    for (const s of this.store.list(unitId)) {
      if (s[1].archiveSheetId) own.add(s[1].archiveSheetId)
      if (s[1].reportSheetId) own.add(s[1].reportSheetId)
    }
    return this.workbook(unitId).getSheets().filter((sheet) => {
      if (own.has(sheet.getSheetId())) return false
      const row = sheet.getSheetId() === t.timeline.sheetId ? t.firstFreeRow : 0
      return timelineForCell(all, sheet.getSheetId(), row, t.columns[0])?.id === t.timeline.id
    })
  }

  private firstRow(t: ResolvedTimeline, sheet: Worksheet): number {
    return sheet.getSheetId() === t.timeline.sheetId ? t.firstFreeRow : 0
  }

  /** Model lines: a text label in the timeline's label column and a number or formula in `column`. */
  private lines(unitId: string, t: ResolvedTimeline, column: number): Array<{ sheet: Worksheet; row: number; label: string }> {
    const out: Array<{ sheet: Worksheet; row: number; label: string }> = []
    const labelColumn = t.timeline.anchor.column
    for (const sheet of this.scopeSheets(unitId, t)) {
      const last = sheet.getLastRowWithContent()
      for (let row = this.firstRow(t, sheet); row <= last; row++) {
        if (sheet.getSheetId() === t.timeline.sheetId && row >= t.timeline.anchor.row && row < t.timeline.anchor.row + HEADER_HEIGHT) continue
        const label = sheet.getCellRaw(row, labelColumn)?.v
        if (typeof label !== 'string' || !label.trim()) continue
        const cell = sheet.getCellRaw(row, column)
        if (!cell || !(cell.f || cell.si || isNum(cell.v))) continue
        out.push({ sheet, row, label: label.trim() })
      }
    }
    return out
  }

  private sourcePairs(unitId: string, source: ActualsSource): Array<{ label: string; value: number | null }> {
    if (source.kind === 'pairs') return source.pairs.slice(0, 20_000)
    const sheet = this.workbook(unitId).getSheetBySheetId(source.sheetId)
    if (!sheet) throw new Error('The actuals sheet no longer exists.')
    const rows = source.labels.endRow - source.labels.startRow + 1
    if (source.labels.startColumn !== source.labels.endColumn || source.values.startColumn !== source.values.endColumn) throw new Error('Choose one column of labels and one column of numbers.')
    if (source.values.endRow - source.values.startRow + 1 !== rows) throw new Error('The labels and the numbers must have the same number of rows.')
    if (rows > 20_000) throw new Error('Choose at most 20,000 rows of actuals.')
    const out: Array<{ label: string; value: number | null }> = []
    for (let i = 0; i < rows; i++) {
      const label = sheet.getCellRaw(source.labels.startRow + i, source.labels.startColumn)?.v
      const value = sheet.getCellRaw(source.values.startRow + i, source.values.startColumn)?.v
      if (typeof label !== 'string' || !label.trim()) continue
      out.push({ label: label.trim(), value: isNum(value) ? value : null })
    }
    return out
  }

  private describe(unitId: string, source: ActualsSource): string {
    if (source.kind === 'pairs') return source.description ?? 'Pasted actuals'
    const sheet = this.workbook(unitId).getSheetBySheetId(source.sheetId)
    const a = (r: Area) => `${columnLabel(r.startColumn)}${r.startRow + 1}:${columnLabel(r.endColumn)}${r.endRow + 1}`
    return `${sheet ? quoteSheet(sheet.getName()) : '?'}!${a(source.labels)} / ${a(source.values)}`
  }

  /** What rolling forward would do (nothing changes). */
  preview(unitId: string, options: RollOptions): RollPreview {
    const t = this.timeline(unitId, options.timeline)
    const k = this.closingPeriod(t)
    const column = t.columns[k]
    const pairs = this.sourcePairs(unitId, options.source).filter((p) => p.value !== null)
    const lines = this.lines(unitId, t, column)
    const match = matchLabels(lines.map((l) => l.label), pairs.map((p) => p.label))
    const out: PreviewLine[] = []
    lines.forEach((line, i) => {
      const j = match.matches[i]
      if (j === null) return
      const cell = line.sheet.getCellRaw(line.row, column)
      out.push({
        key: `${line.sheet.getSheetId()}:${line.row}`,
        sheetId: line.sheet.getSheetId(),
        sheetName: line.sheet.getName(),
        row: line.row,
        label: line.label,
        forecast: isNum(cell?.v) ? cell.v : null,
        formula: this.formulaAt(unitId, line.sheet.getSheetId(), line.row, column),
        actual: pairs[j].value,
        how: match.how[i]!,
      })
    })
    const forecastPeriods = t.periods.length - k
    const stored = this.settings(unitId, t.timeline.id)
    const keepForecast = options.keepForecast !== undefined ? options.keepForecast : stored ? stored.keepForecast : forecastPeriods
    return {
      timeline: t.timeline.name,
      period: k,
      periodEnd: t.dates(k).end,
      column,
      lines: out,
      unusedSource: match.unused.map((j) => pairs[j].label),
      forecastPeriods,
      keepForecast,
      extend: keepForecast !== null && forecastPeriods - 1 < keepForecast,
    }
  }

  /** Rolls the model forward one period: ONE undo step ("Roll forecast forward: <period>"). */
  async rollForward(unitId: string, options: RollOptions): Promise<RollResult> {
    // The forecast values are archived: let a pending recalculation land first.
    await this.settled()
    const preview = this.preview(unitId, options)
    const skip = new Set(options.skip ?? [])
    const lines = preview.lines.filter((l) => !skip.has(l.key))
    if (!lines.length) throw new Error('None of the actuals match a line of the model: check the labels.')
    const t = this.timeline(unitId, options.timeline)
    const k = preview.period
    const workbook = this.workbook(unitId)
    const settingsKey = `timeline:${t.timeline.id}`
    const before = this.settings(unitId, t.timeline.id)
    const at = this.now()
    const rollNo = (before?.rolls.at(-1)?.n ?? 0) + 1
    const result: RollResult = { ...preview, replaced: 0, filled: 0, skippedFill: [], archiveSheetId: '' }
    await oneStep(this.injector, unitId, `Roll forecast forward: ${preview.periodEnd}`, async (step) => {
      // 1. The archive (hidden), what was forecast, and links to the actuals.
      const archive = this.ensureArchive(step, before)
      result.archiveSheetId = archive.id
      let next = archive.next
      const rows: CellGrid = {}
      const closed = preview.periodEnd
      const captured = stamp(at)
      for (const line of lines) {
        const sheet = workbook.getSheetBySheetId(line.sheetId)!
        for (let p = k; p < Math.min(t.periods.length, k + VINTAGE_PERIODS); p++) {
          const col = t.columns[p]
          const lead = p - k + 1
          const value = sheet.getCellRaw(line.row, col)?.v
          const row: ArchiveRow = {
            roll: rollNo, closed, captured, sheet: line.sheetName, line: line.label, period: p + 1, end: t.dates(p).end, lead,
            forecast: isNum(value) ? value : null,
            formula: lead === 1 ? line.formula : '',
            ...(lead === 1 ? { actualRef: `=${quoteSheet(line.sheetName)}!${columnLabel(col)}${line.row + 1}` } : {}),
          }
          rows[next++] = archiveCells(row)
        }
      }
      if (next > workbook.getSheetBySheetId(archive.id)!.getRowCount() - 5) this.growRows(step, archive.id, next + 200)
      step.setCells(archive.id, rows)

      // 2. Shared formulas that include a replaced cell are written out cell by cell first.
      this.unshare(step, t, lines.map((l) => ({ sheetId: l.sheetId, row: l.row, column: preview.column })))

      // 3. Actuals over the forecast.
      const bySheet = new Map<string, CellGrid>()
      for (const line of lines) {
        const grid = bySheet.get(line.sheetId) ?? {}
        const style = this.styleAt(unitId, line.sheetId, line.row, preview.column)
        ;(grid[line.row] ??= {})[preview.column] = { v: line.actual!, t: 2, f: null, si: null, s: { ...(style ?? {}), cl: { rgb: INPUT_FONT } } } as unknown as ICellData
        bySheet.set(line.sheetId, grid)
        result.replaced++
      }
      for (const [sheetId, grid] of bySheet) step.setCells(sheetId, grid)

      // 4 + 5. The A/F split moves; a period is added at the end when the horizon is kept.
      const lastColumn = t.lastColumn
      await updateTimeline(unitId, t.timeline.id, { actualsThrough: t.dates(k).end, ...(preview.extend ? { count: t.periods.length + 1 } : {}) }, { shiftColumns: true })
      if (preview.extend) await this.fillNewColumn(step, t, lastColumn, result)

      const record: RollRecord = { n: rollNo, at, period: k, periodEnd: preview.periodEnd, lines: lines.length, replaced: result.replaced, extended: preview.extend, source: this.describe(unitId, options.source) }
      this.store.set(unitId, settingsKey, {
        timelineId: t.timeline.id,
        keepForecast: preview.keepForecast,
        archiveSheetId: archive.id,
        ...(before?.reportSheetId ? { reportSheetId: before.reportSheetId } : {}),
        archiveNext: next,
        rolls: [...(before?.rolls ?? []), record].slice(-MAX_ROLLS),
      })
    })
    return result
  }

  private async settled(): Promise<void> {
    try {
      await this.api.getFormula().onCalculationResultApplied(10_000)
    } catch {
      // A calculation that does not finish in time: archive what is there.
    }
  }

  private styleAt(unitId: string, sheetId: string, row: number, column: number): IStyleData | null {
    const book = this.workbook(unitId)
    const cell = book.getSheetBySheetId(sheetId)?.getCellRaw(row, column)
    if (!cell?.s) return null
    return typeof cell.s === 'string' ? ((book.getStyles().get(cell.s) as IStyleData | undefined) ?? null) : (cell.s as IStyleData)
  }

  private ensureArchive(step: OneStep, before: RollingSettings | null): { id: string; next: number } {
    const workbook = step.workbook
    const existing = before?.archiveSheetId ? workbook.getSheetBySheetId(before.archiveSheetId) : null
    if (existing) return { id: existing.getSheetId(), next: Math.max(before?.archiveNext ?? 0, ARCHIVE_HEADER_ROW + 1, existing.getLastRowWithContent() + 1) }
    const id = `forecast-archive-${Math.random().toString(36).slice(2, 10)}`
    step.insertSheet({
      id,
      name: freeSheetName(workbook, ARCHIVE_SHEET),
      hidden: 1,
      rowCount: 1000,
      columnCount: ARCHIVE_HEADERS.length + 2,
      columnData: { 3: { w: 120 }, 4: { w: 180 }, 9: { w: 260 } },
    } as never)
    const cells: CellGrid = {
      0: { 0: { v: 'Forecast archive: what the model forecast before actuals replaced it (Finance › Rolling Forecast). Lead 1 is the forecast for the period just closed.', t: 1, s: cellStyle('note') } },
      [ARCHIVE_HEADER_ROW]: Object.fromEntries(ARCHIVE_HEADERS.map((h, c) => [c, { v: h, t: 1, s: cellStyle('header') }])),
    }
    step.setCells(id, cells)
    return { id, next: ARCHIVE_HEADER_ROW + 1 }
  }

  private growRows(step: OneStep, sheetId: string, rows: number): void {
    const sheet = step.workbook.getSheetBySheetId(sheetId)!
    const count = sheet.getRowCount()
    if (rows <= count) return
    step.push([{ id: 'sheet.mutation.set-worksheet-row-count', params: { unitId: step.unitId, subUnitId: sheetId, rowCount: rows } }], [{ id: 'sheet.mutation.set-worksheet-row-count', params: { unitId: step.unitId, subUnitId: sheetId, rowCount: count } }])
  }

  /** Writes out every shared-formula cell (on the model's sheets) that shares an id with a cell about to be replaced. */
  private unshare(step: OneStep, t: ResolvedTimeline, cells: Array<{ sheetId: string; row: number; column: number }>): void {
    const workbook = step.workbook
    const ids = new Map<string, Set<string>>()
    for (const c of cells) {
      const si = workbook.getSheetBySheetId(c.sheetId)?.getCellRaw(c.row, c.column)?.si
      if (si) ids.set(c.sheetId, (ids.get(c.sheetId) ?? new Set()).add(si))
    }
    for (const [sheetId, wanted] of ids) {
      const sheet = workbook.getSheetBySheetId(sheetId)!
      const grid: CellGrid = {}
      const last = sheet.getLastRowWithContent()
      for (let row = 0; row <= last; row++) {
        for (let column = t.firstColumn; column <= sheet.getLastColumnWithContent(); column++) {
          const cell = sheet.getCellRaw(row, column)
          if (!cell?.si || !wanted.has(cell.si)) continue
          const f = this.formulaAt(step.unitId, sheetId, row, column)
          if (f) (grid[row] ??= {})[column] = { f, si: null } as unknown as ICellData
        }
      }
      step.setCells(sheetId, grid)
    }
  }

  /** The column added at the end: each model row's previous last column, formulas moved one column right. */
  private async fillNewColumn(step: OneStep, t: ResolvedTimeline, oldLast: number, result: RollResult): Promise<void> {
    const unitId = step.unitId
    const target = oldLast + 1
    const commands = this.injector.get(ICommandService)
    for (const sheet of this.scopeSheets(unitId, t)) {
      const sheetId = sheet.getSheetId()
      const own = sheetId === t.timeline.sheetId
      const last = sheet.getLastRowWithContent()
      // Other sheets of the model get a column of their own when something sits right of the periods.
      if (!own) {
        let busy = false
        for (let row = 0; row <= last && !busy; row++) if (sheet.getCellRaw(row, target)) busy = true
        if (busy) {
          const ok = await commands.executeCommand(INSERT_COL, { unitId, subUnitId: sheetId, direction: RIGHT, range: { startRow: 0, endRow: sheet.getRowCount() - 1, startColumn: target, endColumn: target, rangeType: 2 } })
          if (!ok) {
            result.skippedFill.push(sheet.getName())
            continue
          }
        }
      }
      if (sheet.getColumnCount() <= target) {
        const count = sheet.getColumnCount()
        step.push([{ id: 'sheet.mutation.set-worksheet-column-count', params: { unitId, subUnitId: sheetId, columnCount: target + 6 } }], [{ id: 'sheet.mutation.set-worksheet-column-count', params: { unitId, subUnitId: sheetId, columnCount: count } }])
      }
      const grid: CellGrid = {}
      for (let row = this.firstRow(t, sheet); row <= last; row++) {
        if (own && row >= t.timeline.anchor.row && row < t.timeline.anchor.row + HEADER_HEIGHT) continue
        const cell = sheet.getCellRaw(row, oldLast)
        if (!cell) continue
        const formula = cell.f || cell.si ? this.formulaAt(unitId, sheetId, row, oldLast) : ''
        let next: ICellData | null = null
        if (formula) {
          const moved = shiftFormula(formula, 0, 1)
          if (moved) next = { f: moved }
        } else if (isNum(cell.v)) next = { v: cell.v, t: 2 }
        if (!next) continue
        if (cell.s) next.s = cell.s
        ;(grid[row] ??= {})[target] = next
        result.filled++
      }
      step.setCells(sheetId, grid)
    }
  }

  // ------------------------------------------------------------------ the archive and the report

  /** The archive's rows, read back from its sheet. */
  archiveRows(unitId: string, timelineId: string): Array<ArchiveRow & { sheetRow: number }> {
    const settings = this.settings(unitId, timelineId)
    const sheet = settings?.archiveSheetId ? this.workbook(unitId).getSheetBySheetId(settings.archiveSheetId) : null
    if (!sheet) return []
    const out: Array<ArchiveRow & { sheetRow: number }> = []
    const last = sheet.getLastRowWithContent()
    const get = (row: number, col: number) => sheet.getCellRaw(row, col)?.v
    for (let row = ARCHIVE_HEADER_ROW + 1; row <= last; row++) {
      const roll = get(row, ARCHIVE_COL.roll)
      const period = get(row, ARCHIVE_COL.period)
      const lead = get(row, ARCHIVE_COL.lead)
      if (!isNum(roll) || !isNum(period) || !isNum(lead)) continue
      const forecast = get(row, ARCHIVE_COL.forecast)
      out.push({
        sheetRow: row,
        roll,
        closed: String(get(row, ARCHIVE_COL.closed) ?? ''),
        captured: String(get(row, ARCHIVE_COL.captured) ?? ''),
        sheet: String(get(row, ARCHIVE_COL.sheet) ?? ''),
        line: String(get(row, ARCHIVE_COL.line) ?? ''),
        period,
        end: String(get(row, ARCHIVE_COL.end) ?? ''),
        lead,
        forecast: isNum(forecast) ? forecast : null,
        formula: String(get(row, ARCHIVE_COL.formula) ?? ''),
      })
    }
    return out
  }

  /**
   * Writes (or rewrites) the "Forecast vs Actual" sheet: per line its periods and MAPE / bias, per
   * line and closed period what was forecast one period ahead and first, the actual, the error and
   * the absolute % error, with favourable/unfavourable from the variance tool's line types. Live
   * formulas over the archive. ONE undo step.
   */
  async buildReport(unitId: string, timelineName?: string): Promise<{ sheetId: string; lines: number; points: number }> {
    const t = this.timeline(unitId, timelineName)
    const settings = this.settings(unitId, t.timeline.id)
    const archiveId = settings?.archiveSheetId
    const archive = archiveId ? this.workbook(unitId).getSheetBySheetId(archiveId) : null
    if (!settings || !archive) throw new Error(`Roll ${t.timeline.name} forward at least once first: the report compares archived forecasts with the actuals that replaced them.`)
    const points = accuracyPoints(this.archiveRows(unitId, t.timeline.id))
    const multiSheet = new Set(points.map((p) => p.sheet)).size > 1
    const lineName = (p: { sheet: string; line: string }) => (multiSheet ? `${p.sheet}: ${p.line}` : p.line)
    const order = [...new Set(points.map(lineName))]
    points.sort((a, b) => order.indexOf(lineName(a)) - order.indexOf(lineName(b)) || a.period - b.period)
    const lineNames = order
    const ref = (row: number, col: number) => `${quoteSheet(archive.getName())}!$${columnLabel(col)}$${row + 1}`
    let sheetId = ''
    await oneStep(this.injector, unitId, 'Forecast vs actual report', (step) => {
      const workbook = step.workbook
      let sheet = settings.reportSheetId ? workbook.getSheetBySheetId(settings.reportSheetId) : null
      if (!sheet) {
        const id = `forecast-report-${Math.random().toString(36).slice(2, 10)}`
        step.insertSheet({ id, name: freeSheetName(workbook, REPORT_SHEET), rowCount: Math.max(200, points.length + lineNames.length + 40), columnCount: 14, columnData: { 0: { w: 220 }, 2: { w: 100 }, 3: { w: 130 }, 6: { w: 130 } } })
        sheet = workbook.getSheetBySheetId(id)!
        this.store.set(unitId, `timeline:${t.timeline.id}`, { ...settings, reportSheetId: id })
      }
      sheetId = sheet.getSheetId()
      const cells: CellGrid = {}
      const put = (row: number, col: number, cell: ICellData) => {
        ;(cells[row] ??= {})[col] = cell
      }
      const text = (row: number, col: number, v: string, s?: IStyleData) => put(row, col, { v, t: 1, ...(s ? { s } : {}) })
      const money = '#,##0_);(#,##0)'
      const pct = '0.0%'
      text(0, 0, `Forecast vs actual: ${t.timeline.name}`, cellStyle('title'))
      text(1, 0, 'Forecast = the model’s value for a period just before its actuals replaced it (one period ahead); First forecast = the earliest value captured for it. Error = Actual − Forecast; APE = |Error| / |Actual|; MAPE = mean APE.', cellStyle('note'))
      const summaryHeader = 3
      ;['Line', 'Type', 'Periods', 'MAPE', 'Mean error (bias)'].forEach((h, c) => text(summaryHeader, c, h, cellStyle('header')))
      const detailHeader = summaryHeader + lineNames.length + 3
      const first = detailHeader + 1
      const lastRow = detailHeader + Math.max(points.length, 1)
      const col = (c: number) => `$${columnLabel(c)}$${first + 1}:$${columnLabel(c)}$${lastRow + 1}`
      lineNames.forEach((name, i) => {
        const row = summaryHeader + 1 + i
        const type = inferType(name.replace(/^.*?: /, '')).type
        text(row, 0, name)
        text(row, 1, type[0].toUpperCase() + type.slice(1))
        put(row, 2, { f: `=COUNTIFS(${col(0)},$A${row + 1})`, s: cellStyle('formula', '0') })
        put(row, 3, { f: `=IFERROR(AVERAGEIFS(${col(9)},${col(0)},$A${row + 1}),"n.m.")`, s: cellStyle('formula', pct) })
        put(row, 4, { f: `=IFERROR(AVERAGEIFS(${col(8)},${col(0)},$A${row + 1}),"n.m.")`, s: cellStyle('formula', money) })
      })
      ;['Line', 'Period #', 'Period end', 'Forecast as of', 'Forecast', 'First forecast', 'First as of', 'Actual', 'Error', 'APE', 'Favourable?'].forEach((h, c) => text(detailHeader, c, h, cellStyle('header')))
      points.forEach((p, i) => {
        const row = first + i
        const r = row + 1
        const sign = profitSign(inferType(p.line).type, 'positive')
        text(row, 0, lineName(p))
        put(row, 1, { v: p.period, t: 2 })
        text(row, 2, p.end)
        text(row, 3, p.forecastAsOf)
        put(row, 4, { f: `=${ref(p.forecastRow, ARCHIVE_COL.forecast)}`, s: cellStyle('link', money) })
        put(row, 5, { f: `=${ref(p.firstRow, ARCHIVE_COL.forecast)}`, s: cellStyle('link', money) })
        text(row, 6, p.firstAsOf)
        put(row, 7, { f: `=${ref(p.forecastRow, ARCHIVE_COL.actual)}`, s: cellStyle('link', money) })
        put(row, 8, { f: `=H${r}-E${r}`, s: cellStyle('formula', money) })
        put(row, 9, { f: `=IF(H${r}=0,"n.m.",ABS(I${r})/ABS(H${r}))`, s: cellStyle('formula', pct) })
        put(row, 10, { f: sign === 0 ? '="–"' : `=IF(I${r}=0,"● On forecast",IF(${sign}*I${r}>0,"▲ Favourable","▼ Unfavourable"))` })
      })
      // Clear what a longer earlier report left.
      const old = sheet.getLastRowWithContent()
      for (let row = 0; row <= old; row++) for (let c = 0; c <= 10; c++) if (!cells[row]?.[c]) (cells[row] ??= {})[c] = null as unknown as ICellData
      step.setCells(sheetId, cells)
    })
    return { sheetId, lines: lineNames.length, points: points.length }
  }

  // ------------------------------------------------------------------ driver re-forecast hints

  /**
   * Lines grown by a rate (`=prev*(1+rate)`) in the first Forecast period: the trailing `n`-period
   * actual growth as a proposed next value for their rate cell. Proposals only; nothing changes.
   */
  driverProposals(unitId: string, options: { timeline?: string; periods?: number } = {}): DriverProposal[] {
    const t = this.timeline(unitId, options.timeline)
    const n = Math.max(1, Math.min(24, options.periods ?? 3))
    const k = t.periods.findIndex((p) => !p.actual)
    if (k < 1) return []
    const column = t.columns[k]
    const workbook = this.workbook(unitId)
    const names = this.injector.get(IDefinedNamesService)
    const out: DriverProposal[] = []
    const seen = new Set<string>()
    for (const line of this.lines(unitId, t, column)) {
      const formula = this.formulaAt(unitId, line.sheet.getSheetId(), line.row, column)
      if (!formula) continue
      const pattern = growthPattern(formula, `${columnLabel(column - 1)}${line.row + 1}`)
      if (!pattern) continue
      let refText = pattern.driver
      if (pattern.kind === 'name') {
        const defined = names.getValueByName(unitId, pattern.driver) as { formulaOrRefString?: string } | null | undefined
        refText = (defined?.formulaOrRefString ?? '').replace(/^=/, '')
      }
      const ref = parseRef(refText)
      if (!ref || ref.startRow !== ref.endRow || ref.startColumn !== ref.endColumn || ref.wholeColumns || ref.wholeRows) continue
      const driverSheet = ref.sheet ? workbook.getSheets().find((s) => s.getName().toLowerCase() === ref.sheet!.toLowerCase()) : line.sheet
      if (!driverSheet) continue
      const key = `${driverSheet.getSheetId()}:${ref.startRow}:${ref.startColumn}`
      if (seen.has(key)) continue
      const driverCell = driverSheet.getCellRaw(ref.startRow, ref.startColumn)
      if (driverCell?.f || driverCell?.si) continue
      const actuals = t.columns.slice(0, k).map((c) => {
        const v = line.sheet.getCellRaw(line.row, c)?.v
        return isNum(v) ? v : null
      })
      const g = trailingGrowth(actuals, n)
      if (g === null) continue
      seen.add(key)
      out.push({
        key,
        line: line.label,
        sheetId: line.sheet.getSheetId(),
        row: line.row,
        driverSheetId: driverSheet.getSheetId(),
        driverRow: ref.startRow,
        driverColumn: ref.startColumn,
        driver: `${quoteSheet(driverSheet.getName())}!${columnLabel(ref.startColumn)}${ref.startRow + 1}`,
        current: isNum(driverCell?.v) ? driverCell!.v as number : null,
        suggested: Math.round(g * 10_000) / 10_000,
        periods: n,
        basis: `Trailing ${n}-period actual growth of ${line.label} (${t.dates(k - n).end} to ${t.dates(k - 1).end})`,
      })
    }
    return out
  }

  /** Applies accepted proposals: ONE undo step. */
  async applyProposals(unitId: string, proposals: readonly DriverProposal[]): Promise<number> {
    if (!proposals.length) return 0
    await oneStep(this.injector, unitId, `Update ${proposals.length} growth driver${proposals.length === 1 ? '' : 's'} from trailing actuals`, (step) => {
      const bySheet = new Map<string, CellGrid>()
      for (const p of proposals) {
        const grid = bySheet.get(p.driverSheetId) ?? {}
        ;(grid[p.driverRow] ??= {})[p.driverColumn] = { v: p.suggested, t: 2 }
        bySheet.set(p.driverSheetId, grid)
      }
      for (const [sheetId, grid] of bySheet) step.setCells(sheetId, grid)
    })
    return proposals.length
  }
}

function archiveCells(row: ArchiveRow): Record<number, ICellData> {
  const money = '#,##0.00_);(#,##0.00)'
  const out: Record<number, ICellData> = {
    [ARCHIVE_COL.roll]: { v: row.roll, t: 2 },
    [ARCHIVE_COL.closed]: { v: row.closed, t: 1 },
    [ARCHIVE_COL.captured]: { v: row.captured, t: 1 },
    [ARCHIVE_COL.sheet]: { v: row.sheet, t: 1 },
    [ARCHIVE_COL.line]: { v: row.line, t: 1 },
    [ARCHIVE_COL.period]: { v: row.period, t: 2 },
    [ARCHIVE_COL.end]: { v: row.end, t: 1 },
    [ARCHIVE_COL.lead]: { v: row.lead, t: 2 },
  }
  if (row.forecast !== null) out[ARCHIVE_COL.forecast] = { v: row.forecast, t: 2, s: { n: { pattern: money } } }
  // The formula is kept as text: a string cell, never evaluated.
  if (row.formula) out[ARCHIVE_COL.formula] = { v: row.formula, t: 1 }
  if (row.actualRef) out[ARCHIVE_COL.actual] = { f: row.actualRef, s: { n: { pattern: money } } }
  return out
}

