/**
 * Variance analysis in the workbook: reads the sources (ranges on any sheet, timeline rows, a
 * pivot's output), matches their labels to the line items, and writes the block (./plan.ts) with
 * its names, Type and costs drop-downs, blue/orange conditional formats, the bridge's helper table
 * and the live waterfall chart, as ONE undo step ("Build variance analysis").
 *
 * `buildVariance(api, options)` is the API; `resolveVariance` / `previewVariance` are what the
 * dialog shows before building. Runs headless (no drop-downs, formats or chart there).
 */
import type { FUniver, ICellData, IDisposable, IMutationInfo, IWorksheetData, Nullable, Workbook, Worksheet } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, mergeWorksheetSnapshotWithDefault } from '@univerjs/presets'
import {
  InsertSheetMutation, InsertSheetUndoMutationFactory, type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory,
  SetWorksheetActiveOperation,
} from '@univerjs/sheets'
import { formatRange, parseA1 } from '../../ai/a1'
import { columnLabel } from '../../audit/formula/parse'
import { WORKBOOK_SCOPE } from '../../audit/names/logic'
import { altNumber } from '../../charts/alt-text'
import { CHART_COMPONENT_KEY } from '../../charts/catalog'
import { type ChartSpec, createSpec } from '../../charts/model'
import { nameUndoEntry } from '../../history/undo/recorder'
import { newBlock, newNotebook } from '../../notebook/model'
import { quoteSheet } from '../../refs/mover'
import { freePrefix, freeSheetName, injectorOf, overwrites, workbookOf } from '../blocks/common'
import { type ResolvedTimeline, timelineAt } from '../timeline/api'
import {
  type CompareRole, type CostStorage, detectCostStorage, inferType, type LabelMatch, type LineType, matchLabels, PALETTE, type PeriodMode, periodValue,
  ROLE_HEADER, type Thresholds,
} from './model'
import { type PlanLine, planVariance, roleName, type VariancePlan } from './plan'

// ------------------------------------------------------------------ options

export interface VarianceSourceOptions {
  role: CompareRole
  /** Column header; the role's name by default ("Actual", "Budget", "Forecast", "Prior year"). */
  header?: string
  /**
   * The numbers: one column (its rows matched by label), a two-column range (labels, then
   * numbers), or rows across a timeline's period columns (`Actual!C9:N30`).
   */
  values: string
  /** The labels of those rows (same rows). Default: see `resolveSource`. */
  labels?: string
  /** Look the label up live (INDEX/MATCH) instead of pointing at its cell: for pivot outputs, whose rows move on refresh. */
  lookup?: boolean
}

export type VariancePlacement = { kind: 'new-sheet'; name?: string } | { kind: 'at'; sheetId: string; row: number; column?: number }

export interface VarianceOptions {
  unitId?: string
  /** The line-item labels: one column, e.g. `Sheet1!A2:A14`. */
  lines: string
  /** Actual and Budget, then optionally Forecast or Prior year. */
  sources: VarianceSourceOptions[]
  /** Per source role: line label → source label (null: no match). Overrides the automatic matching. */
  mapping?: Partial<Record<CompareRole, Record<string, string | null>>>
  /** Line label → type, overriding the inferred one. */
  types?: Record<string, LineType>
  /** How cost lines are stored; `auto` reads the numbers (default). */
  costs?: 'auto' | CostStorage
  /** For timeline sources: which period (1-based; default the last actual one), and single / year to date / full fiscal year. */
  period?: { mode: PeriodMode; period?: number } | null
  /** |Var %| (0.1 = 10%) and |Var| thresholds; 0 = off. Default 10% and off. */
  thresholds?: Partial<Thresholds>
  /** The bridge: top N drivers (default 5) and the total line by label (default: the last profit line). `false`: none. */
  bridge?: { topN?: number; totalLine?: string | null } | false
  /** Also add a notebook page with the block and the chart (same undo step). */
  notebook?: boolean
  placement?: VariancePlacement
  title?: string
}

export const DEFAULT_THRESHOLDS: Thresholds = { percent: 0.1, amount: 0 }
export const DEFAULT_TOP_N = 5

export class VarianceError extends Error {}

// ------------------------------------------------------------------ resolution

interface SheetRef { sheet: Worksheet; sheetId: string; sheetName: string }

export interface ResolvedSource {
  role: CompareRole
  header: string
  sheetId: string
  sheetName: string
  kind: 'range' | 'timeline' | 'lookup'
  /** The values / labels as A1 text (with the sheet). */
  ref: string
  labelsRef: string
  labels: string[]
  match: LabelMatch
  /** Per line: formula without "=", or null. */
  formulas: Array<string | null>
  /** Per line: the number now (null: no match or no number). */
  values: Array<number | null>
  formats: Array<string | null>
  timeline: ResolvedTimeline | null
}

export interface ResolvedLine {
  label: string
  /** Row of the label on the lines sheet. */
  row: number
  type: LineType
  inferred: LineType
  driver: boolean
  heading: boolean
}

export interface ResolvedVariance {
  unitId: string
  linesSheet: { id: string; name: string }
  linesRef: string
  lines: ResolvedLine[]
  sources: ResolvedSource[]
  costs: { storage: CostStorage; detected: CostStorage; clear: boolean; auto: boolean }
  /** With a timeline source: the period choice and how many periods there are. */
  period: { mode: PeriodMode; period: number; count: number; timeline: ResolvedTimeline } | null
  thresholds: Thresholds
  bridge: { topN: number; totalLine: number | null; totalLabel: string } | null
}

const MAX_LINES = 500

const display = (cell: Nullable<ICellData>): string => {
  const v = cell?.v
  if (v === null || v === undefined) return ''
  if (typeof v === 'object') return ''
  return String(v).trim()
}

const numberOf = (cell: Nullable<ICellData>): number | null => {
  const v = cell?.v
  if (typeof v === 'number' && Number.isFinite(v)) return v
  if (typeof v === 'boolean') return null
  return null
}

function sheetFor(workbook: Workbook, name: string | null, fallback: Worksheet): SheetRef {
  if (name === null) return { sheet: fallback, sheetId: fallback.getSheetId(), sheetName: fallback.getName() }
  const sheet = workbook.getSheets().find((s) => s.getName().toLowerCase() === name.toLowerCase())
  if (!sheet) throw new VarianceError(`There is no sheet called ${name}.`)
  return { sheet, sheetId: sheet.getSheetId(), sheetName: sheet.getName() }
}

function parseRef(text: string, what: string) {
  const parsed = parseA1(text ?? '')
  if (!parsed) throw new VarianceError(`${what}: enter a range such as Sheet1!B2:B14.`)
  if (parsed.endRow - parsed.startRow + 1 > MAX_LINES) throw new VarianceError(`${what}: at most ${MAX_LINES} rows.`)
  return parsed
}

function formatOf(workbook: Workbook, cell: Nullable<ICellData>): string | null {
  if (!cell?.s) return null
  const pattern = workbook.getStyles().getStyleByCell(cell)?.n?.pattern ?? null
  if (!pattern || /general/i.test(pattern) || pattern.includes('%') || /[ymdhs]/i.test(pattern.replace(/"[^"]*"/g, ''))) return null
  return pattern
}

const quoteText = (text: string) => `"${text.replace(/"/g, '""')}"`

/** The active sheet of a workbook. */
function activeSheet(workbook: Workbook): Worksheet {
  return workbook.getActiveSheet() ?? workbook.getSheets()[0]
}

/**
 * Reads the line labels and every source, matches labels, infers types and the cost storage.
 * `blockSheet` is the sheet the block goes on (references to it carry no sheet name).
 */
export function resolveVariance(api: FUniver, options: VarianceOptions, blockSheet: string | null = null): ResolvedVariance {
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, options.unitId)
  const unitId = workbook.getUnitId()
  const active = activeSheet(workbook)
  if (options.sources.length < 2 || options.sources.length > 3) throw new VarianceError('Choose two or three sources to compare (Actual, Budget, and optionally a forecast or prior year).')
  if (options.sources[0].role !== 'actual' || options.sources[1].role !== 'budget') throw new VarianceError('The first two sources are Actual and Budget.')
  if (options.sources[2] && options.sources[2].role !== 'forecast' && options.sources[2].role !== 'prior') throw new VarianceError('The third source is a forecast or a prior year.')

  // ---- lines
  const linesA1 = parseRef(options.lines, 'Line items')
  const linesAt = sheetFor(workbook, linesA1.sheet, active)
  const lines: Array<{ label: string; row: number }> = []
  for (let r = linesA1.startRow; r <= linesA1.endRow; r++) {
    const label = display(linesAt.sheet.getCellRaw(r, linesA1.startColumn))
    if (label) lines.push({ label, row: r })
  }
  if (!lines.length) throw new VarianceError('The line-items range has no labels.')
  const labels = lines.map((l) => l.label)

  // ---- sources
  const resolvedSources: ResolvedSource[] = []
  let timelineSource: ResolvedTimeline | null = null
  const prefixFor = (sheetName: string) => (blockSheet !== null && sheetName === blockSheet ? '' : `${quoteSheet(sheetName)}!`)
  const pending: Array<{ source: ResolvedSource; read: (i: number, row: number) => void }> = []
  const rowsOf = new Map<ResolvedSource, { rows: number[]; sheet: Worksheet }>()
  for (const spec of options.sources) {
    const header = spec.header?.trim() || ROLE_HEADER[spec.role]
    const what = `${header} values`
    const a1 = parseRef(spec.values, what)
    const at = sheetFor(workbook, a1.sheet, linesAt.sheet)
    const multi = a1.endColumn > a1.startColumn
    let kind: ResolvedSource['kind'] = spec.lookup ? 'lookup' : 'range'
    let tl: ResolvedTimeline | null = null
    let valueColumn = a1.endColumn
    let labelColumn: number | null = null
    let labelSheet = at
    let labelRows = { start: a1.startRow, end: a1.endRow }
    if (multi && !spec.lookup) {
      const candidate = timelineAt(unitId, at.sheetId, a1.startRow, a1.startColumn)
      if (candidate && candidate.timeline.sheetId === at.sheetId && candidate.periodAt(a1.startColumn) !== null && candidate.periodAt(a1.endColumn) !== null) {
        kind = 'timeline'
        tl = candidate
        timelineSource ??= candidate
        labelColumn = candidate.timeline.anchor.column
      }
    }
    if (spec.labels?.trim()) {
      const l = parseRef(spec.labels, `${header} labels`)
      labelSheet = sheetFor(workbook, l.sheet, at.sheet)
      if (labelSheet.sheetId !== at.sheetId) throw new VarianceError(`${header}: the labels must be on the same sheet as the values.`)
      if (l.endRow - l.startRow !== a1.endRow - a1.startRow) throw new VarianceError(`${header}: the labels and the values must cover the same rows.`)
      labelColumn = l.startColumn
      labelRows = { start: l.startRow, end: l.endRow }
    } else if (kind !== 'timeline') {
      if (multi) {
        labelColumn = a1.startColumn
      } else if (at.sheetId === linesAt.sheetId) {
        labelColumn = linesA1.startColumn
      } else {
        // The nearest column to the left that holds mostly text in these rows.
        for (let c = a1.startColumn - 1; c >= 0 && labelColumn === null; c--) {
          let texts = 0
          let filled = 0
          for (let r = a1.startRow; r <= a1.endRow; r++) {
            const cell = at.sheet.getCellRaw(r, c)
            if (display(cell)) {
              filled++
              if (typeof cell?.v === 'string') texts++
            }
          }
          if (filled && texts / filled >= 0.6) labelColumn = c
        }
        if (labelColumn === null) throw new VarianceError(`${header}: no labels found left of ${formatRange({ ...a1, sheet: at.sheetName })}; give the labels range.`)
      }
    }
    if (labelColumn === null) throw new VarianceError(`${header}: give the labels range.`)
    const sourceLabels: string[] = []
    const rows: number[] = []
    for (let r = labelRows.start, k = 0; r <= labelRows.end; r++, k++) {
      sourceLabels.push(display(labelSheet.sheet.getCellRaw(r, labelColumn)))
      rows.push(a1.startRow + k)
    }
    const match = matchLabels(labels, sourceLabels, options.mapping?.[spec.role] ?? {})
    const pref = prefixFor(at.sheetName)
    const valuesRef = formatRange({ ...a1, sheet: at.sheetName })
    const labelsRef = formatRange({ sheet: at.sheetName, startRow: labelRows.start, endRow: labelRows.end, startColumn: labelColumn, endColumn: labelColumn })
    const source: ResolvedSource = {
      role: spec.role, header, sheetId: at.sheetId, sheetName: at.sheetName, kind, ref: valuesRef, labelsRef, labels: sourceLabels, match,
      formulas: labels.map(() => null), values: labels.map(() => null), formats: labels.map(() => null), timeline: tl,
    }
    const col = (c: number) => `$${columnLabel(c)}`
    pending.push({
      source,
      read: (i, _row) => {
        const j = match.matches[i]
        if (j === null) return
        const r = rows[j]
        if (kind === 'timeline' && tl) {
          const span = `${pref}${col(tl.firstColumn)}$${r + 1}:${col(tl.lastColumn)}$${r + 1}`
          source.formulas[i] = span // completed below, once the period is known
          source.formats[i] = formatOf(workbook, at.sheet.getCellRaw(r, tl.columns[0]))
          return
        }
        if (kind === 'lookup') {
          const vals = `${pref}${col(valueColumn)}$${a1.startRow + 1}:${col(valueColumn)}$${a1.endRow + 1}`
          const labs = `${pref}${col(labelColumn!)}$${labelRows.start + 1}:${col(labelColumn!)}$${labelRows.end + 1}`
          source.formulas[i] = `IFERROR(INDEX(${vals},MATCH(${quoteText(sourceLabels[j])},${labs},0)),0)`
        } else {
          source.formulas[i] = `${pref}${col(valueColumn)}$${r + 1}`
        }
        const cell = at.sheet.getCellRaw(r, valueColumn)
        source.values[i] = numberOf(cell)
        source.formats[i] = formatOf(workbook, cell)
      },
    })
    // Timeline rows read their values per period below.
    rowsOf.set(source, { rows, sheet: at.sheet })
    resolvedSources.push(source)
  }
  pending.forEach(({ read }) => lines.forEach((line, i) => read(i, line.row)))

  // ---- period (timeline sources)
  let period: ResolvedVariance['period'] = null
  if (timelineSource) {
    const count = timelineSource.periods.length
    const lastActual = timelineSource.periods.reduce((n, p, i) => (p.actual ? i + 1 : n), 0)
    const mode = options.period?.mode ?? 'single'
    const asked = options.period?.period
    const wanted = typeof asked === 'number' && Number.isFinite(asked) ? asked : (lastActual || 1)
    if (!Number.isInteger(wanted) || wanted < 1 || wanted > count) throw new VarianceError(`The period must be between 1 and ${count}.`)
    period = { mode, period: wanted, count, timeline: timelineSource }
  }
  for (const source of resolvedSources) {
    if (source.kind !== 'timeline' || !source.timeline || !period) continue
    const tl = source.timeline
    const { sheet, rows } = rowsOf.get(source)!
    const fys = tl.periods.map((p) => p.fiscalYear)
    const n = (key: 'Index' | 'FY') => tl.name(key)
    const p = '__PERIOD__'
    lines.forEach((_, i) => {
      const span = source.formulas[i]
      const j = source.match.matches[i]
      if (span === null || j === null) return
      source.formulas[i] = period!.mode === 'single'
        ? `SUMIFS(${span},${n('Index')},${p})`
        : period!.mode === 'ytd'
          ? `SUMIFS(${span},${n('Index')},"<="&${p},${n('FY')},INDEX(${n('FY')},${p}))`
          : `SUMIFS(${span},${n('FY')},INDEX(${n('FY')},${p}))`
      const values = tl.columns.map((c) => numberOf(sheet.getCellRaw(rows[j], c)))
      source.values[i] = periodValue(values, fys, period!.mode, period!.period)
    })
  }

  // ---- types, headings, cost storage
  const resolvedLines: ResolvedLine[] = lines.map((line, i) => {
    const inferred = inferType(line.label)
    const override = options.types?.[line.label]
    const type = override ?? inferred.type
    const heading = resolvedSources.every((s) => s.formulas[i] === null || (s.kind !== 'timeline' && s.values[i] === null))
    const driver = (type === 'revenue' || type === 'cost') && (override ? !/^(sub ?)?total\b|\btotal$/i.test(line.label.trim()) : inferred.driver)
    return { label: line.label, row: line.row, type, inferred: inferred.type, driver, heading }
  })
  const costValues = resolvedLines.flatMap((l, i) => (l.type === 'cost' && !l.heading ? [resolvedSources[0].values[i], resolvedSources[1].values[i]] : []))
  const detected = detectCostStorage(costValues)
  const auto = !options.costs || options.costs === 'auto'
  const storage = auto ? detected.storage : options.costs as CostStorage

  // ---- thresholds and bridge
  const thresholds: Thresholds = {
    percent: options.thresholds?.percent ?? DEFAULT_THRESHOLDS.percent,
    amount: options.thresholds?.amount ?? DEFAULT_THRESHOLDS.amount,
  }
  if (!(thresholds.percent >= 0) || !(thresholds.amount >= 0)) throw new VarianceError('Thresholds are 0 (off) or more.')
  let bridge: ResolvedVariance['bridge'] = null
  if (options.bridge !== false) {
    const topN = options.bridge?.topN ?? DEFAULT_TOP_N
    if (!Number.isInteger(topN) || topN < 1 || topN > 20) throw new VarianceError('The bridge shows 1 to 20 drivers.')
    let totalLine: number | null = null
    const wantedTotal = options.bridge?.totalLine
    if (wantedTotal) {
      totalLine = resolvedLines.findIndex((l) => l.label === wantedTotal && !l.heading)
      if (totalLine < 0) throw new VarianceError(`The bridge total “${wantedTotal}” is not one of the lines.`)
    } else if (wantedTotal === undefined) {
      for (let i = resolvedLines.length - 1; i >= 0; i--) {
        if (resolvedLines[i].type === 'profit' && !resolvedLines[i].heading) {
          totalLine = i
          break
        }
      }
    }
    bridge = { topN, totalLine, totalLabel: totalLine !== null ? resolvedLines[totalLine].label : 'Profit (sum of the drivers)' }
  }

  return {
    unitId,
    linesSheet: { id: linesAt.sheetId, name: linesAt.sheetName },
    linesRef: formatRange({ ...linesA1, sheet: linesAt.sheetName }),
    lines: resolvedLines,
    sources: resolvedSources,
    costs: { storage, detected: detected.storage, clear: detected.clear, auto },
    period,
    thresholds,
    bridge,
  }
}

// ------------------------------------------------------------------ planning

interface Site {
  sheet: { id: string; name: string; isNew: boolean }
  startRow: number
  labelColumn: number
}

let runs = 0

function siteOf(workbook: Workbook, placement: VariancePlacement | undefined, runId: string): Site {
  const p = placement ?? { kind: 'new-sheet' }
  if (p.kind === 'new-sheet') {
    return { sheet: { id: `variance-${runId}`, name: freeSheetName(workbook, p.name?.trim() || 'Variance'), isNew: true }, startRow: 0, labelColumn: 0 }
  }
  const sheet = workbook.getSheetBySheetId(p.sheetId)
  if (!sheet) throw new VarianceError('That sheet no longer exists.')
  if (!Number.isInteger(p.row) || p.row < 0) throw new VarianceError('Choose the cell the block starts at.')
  return { sheet: { id: sheet.getSheetId(), name: sheet.getName(), isNew: false }, startRow: p.row, labelColumn: p.column ?? 0 }
}

function costsNote(r: ResolvedVariance): string {
  if (!r.costs.auto) return 'Chosen in the dialog; change it here.'
  const how = r.costs.detected === 'negative' ? 'negative' : 'positive'
  return r.costs.clear ? `Detected: costs are entered ${how}.` : 'Not clear from the numbers: assumed positive; change it here.'
}

function planOf(r: ResolvedVariance, site: Site, prefix: string, title?: string): VariancePlan {
  const periodName = `${prefix}_Period`
  const lines: PlanLine[] = r.lines.map((l, i) => ({
    label: l.label, type: l.type, driver: l.driver, heading: l.heading,
    format: r.sources.map((s) => s.formats[i]).find((f) => !!f) ?? null,
  }))
  const sourcesNote = r.sources.map((s) => `${s.header} = ${s.ref}${s.kind === 'lookup' ? ' (looked up by label)' : ''}`).join('; ')
  return planVariance({
    sheetName: site.sheet.name,
    startRow: site.startRow,
    labelColumn: site.labelColumn,
    prefix,
    title: title?.trim() || `Variance analysis: ${r.sources[0].header} vs ${r.sources[1].header}${r.sources[2] ? ` and ${r.sources[2].header}` : ''}`,
    note: `Lines from ${r.linesRef}. ${sourcesNote}. Matched by label; every number is a live formula.`,
    lines,
    sources: r.sources.map((s) => ({ role: s.role, header: s.header, formulas: s.formulas.map((f) => (f ? f.replace(/__PERIOD__/g, periodName) : f)) })),
    thresholds: r.thresholds,
    costs: r.costs.storage,
    costsNote: costsNote(r),
    period: r.period ? { mode: r.period.mode, period: r.period.period, count: r.period.count, endName: r.period.timeline.name('End') } : null,
    bridge: r.bridge,
  })
}

const PREFIX_NAMES = (prefix: string) => ['ThresholdPct', 'ThresholdAbs', 'CostsAs', 'Period', 'Lines', 'Type', 'Var', 'VarPct', 'Favourable', 'Flag', 'Commentary', 'Bridge', 'BudgetTotal', 'ActualTotal', ...(['actual', 'budget', 'forecast', 'prior'] as const).map(roleName)].map((s) => `${prefix}_${s}`)

export interface VariancePreview {
  resolved: ResolvedVariance
  sheetName: string
  isNewSheet: boolean
  range: string
  overwrites: number
  unmatched: Record<string, string[]>
}

/** What a build would do (for the dialog): the resolution, where the block goes and what it would write over. */
export function previewVariance(api: FUniver, options: VarianceOptions): VariancePreview {
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, options.unitId)
  const site = siteOf(workbook, options.placement, 'preview')
  const resolved = resolveVariance(api, options, site.sheet.name)
  const prefix = freePrefix(injector, workbook.getUnitId(), 'Variance', PREFIX_NAMES)
  const plan = planOf(resolved, site, prefix, options.title)
  const unmatched: Record<string, string[]> = {}
  for (const s of resolved.sources) unmatched[s.header] = s.match.unmatched.map((i) => resolved.lines[i].label)
  return {
    resolved,
    sheetName: site.sheet.name,
    isNewSheet: site.sheet.isNew,
    range: `${columnLabel(site.labelColumn)}${plan.firstRow + 1}:${columnLabel(plan.lastColumn)}${plan.lastRow + 1}`,
    overwrites: site.sheet.isNew ? 0 : overwrites(workbook, site.sheet.id, plan.cells),
    unmatched,
  }
}

// ------------------------------------------------------------------ the chart

/** The bridge's waterfall: start and end totals, rises favourable (blue), falls unfavourable (orange), labels on the bars. */
export function bridgeChartSpec(id: string, sheetId: string, plan: VariancePlan, title: string, labels: { start: string; end: string }): ChartSpec | null {
  const b = plan.bridge
  if (!b) return null
  const base = createSpec({ id, type: 'waterfall', source: { sheetId, range: { startRow: b.startRow, endRow: b.endRow, startColumn: b.startColumn, endColumn: b.endColumn } } })
  const count = b.endRow - b.startRow // data rows (the first row is the header)
  return {
    ...base,
    title,
    headers: true,
    categories: true,
    orientation: 'columns',
    dataLabels: true,
    legend: { show: true, position: 'bottom' },
    options: {
      ...base.options,
      totals: [0, count - 1],
      totalLabels: [labels.start, labels.end],
      waterfallSteps: {
        increase: { color: PALETTE.favourable, label: 'Favourable' },
        decrease: { color: PALETTE.unfavourable, label: 'Unfavourable' },
        total: { color: PALETTE.total, label: 'Total' },
      },
    },
  }
}

/**
 * The bridge chart's alt text: "Variance bridge of Operating profit from Budget 100 to Actual 115
 * (waterfall chart): …". Numbers are the totals when the build ran.
 */
export function bridgeAltText(resolved: Pick<ResolvedVariance, 'bridge' | 'sources'>): string {
  const bridge = resolved.bridge
  if (!bridge) return ''
  const [actual, budget] = resolved.sources
  const at = (source: ResolvedSource) => {
    const value = bridge.totalLine !== null ? altNumber(source.values[bridge.totalLine]) : ''
    return value ? `${source.header} ${value}` : source.header
  }
  return `Variance bridge of ${bridge.totalLabel} from ${at(budget)} to ${at(actual)} (waterfall chart): `
    + `the ${bridge.topN} largest line effects in between, favourable ones rising and unfavourable ones falling, the rest as Other.`
}

// ------------------------------------------------------------------ building

export interface VarianceResult {
  unitId: string
  sheet: { id: string; name: string; isNew: boolean }
  prefix: string
  title: string
  headerRow: number
  /** One entry per line, in order: its row in the block and its type. */
  lines: Array<{ label: string; row: number; type: LineType; driver: boolean; heading: boolean }>
  columns: VariancePlan['columns']
  settings: VariancePlan['settings']
  /** Defined names written. */
  names: string[]
  /** Labels with no match, per source header. */
  unmatched: Record<string, string[]>
  costs: CostStorage
  period: { mode: PeriodMode; period: number } | null
  bridge: { range: { startRow: number; endRow: number; startColumn: number; endColumn: number }; checkRow: number; chartId: string | null; spec: ChartSpec } | null
  notebookId: string | null
}

const ADD_CF_MUTATION = 'sheet.mutation.add-conditional-rule'
const DELETE_CF_MUTATION = 'sheet.mutation.delete-conditional-rule'
const SET_NAME_MUTATION = 'formula.mutation.set-defined-name'
const REMOVE_NAME_MUTATION = 'formula.mutation.remove-defined-name'
const SET_NOTEBOOK_MUTATION = 'notebook.mutation.set-notebook'

/** Default sizes of the grid's headers, as drawing transforms count them. */
const ROW_HEADER = 46
const COLUMN_HEADER = 20

/**
 * Builds the variance block as ONE undo step ("Build variance analysis"): cells, names,
 * drop-downs, conditional formats, the bridge chart and (optionally) a notebook page.
 */
export async function buildVariance(api: FUniver, options: VarianceOptions): Promise<VarianceResult> {
  const injector = injectorOf(api)
  const commands = injector.get(ICommandService)
  const undo = injector.get(IUndoRedoService)
  const workbook = workbookOf(injector, options.unitId)
  const unitId = workbook.getUnitId()
  const run = ++runs
  const runId = `${Date.now().toString(36)}${run}`
  const site = siteOf(workbook, options.placement, runId)
  const resolved = resolveVariance(api, { ...options, unitId }, site.sheet.name)
  const prefix = freePrefix(injector, unitId, 'Variance', PREFIX_NAMES)
  const plan = planOf(resolved, site, prefix, options.title)
  if (!site.sheet.isNew) {
    const n = overwrites(workbook, site.sheet.id, plan.cells)
    if (n) throw new VarianceError(`The block would write over ${n} cell${n === 1 ? '' : 's'} on ${site.sheet.name}: choose another cell or a new sheet.`)
  }
  const title = String(plan.cells[plan.firstRow]?.[site.labelColumn]?.v ?? 'Variance analysis')
  const bridgeTitle = resolved.bridge ? `Variance bridge: ${resolved.bridge.totalLabel}, ${resolved.sources[1].header} to ${resolved.sources[0].header}` : ''
  const chartId = `variance-chart-${runId}`
  const spec = resolved.bridge
    ? bridgeChartSpec(chartId, site.sheet.id, plan, bridgeTitle, {
      start: `${resolved.sources[1].header}: ${resolved.bridge.totalLabel}`,
      end: `${resolved.sources[0].header}: ${resolved.bridge.totalLabel}`,
    })
    : null

  let group: IDisposable | null = null
  try {
    group = undo.beginUndoRedoGroup(unitId, `variance-${run}`, 'append')
  } catch {
    group = null // inside an outer group (an AI proposal): join it
  }
  let first = true
  const push = (redos: IMutationInfo[], undos: IMutationInfo[]) => {
    for (const redo of redos) if (!commands.syncExecuteCommand(redo.id, redo.params)) throw new VarianceError('The block could not be written (is the workbook protected?).')
    const item = { unitID: unitId, undoMutations: undos, redoMutations: redos }
    undo.pushUndoRedo(item)
    if (first) nameUndoEntry(item, 'Build variance analysis')
    first = false
  }
  let drawn: string | null = null
  let notebookId: string | null = null
  try {
    if (site.sheet.isNew) {
      const rows = Math.max(200, plan.lastRow + 40)
      const cols = Math.max(26, plan.lastColumn + 4)
      const snapshot = mergeWorksheetSnapshotWithDefault({
        id: site.sheet.id,
        name: site.sheet.name,
        rowCount: rows,
        columnCount: cols,
        columnData: Object.fromEntries(Object.entries(plan.widths).map(([c, width]) => [c, { w: width }])),
        freeze: { xSplit: 1, ySplit: plan.headerRow + 1, startRow: plan.headerRow + 1, startColumn: 1 },
        showGridlines: 1,
      } as Partial<IWorksheetData>)
      const params = { unitId, index: workbook.getSheets().length, sheet: snapshot }
      push([{ id: InsertSheetMutation.id, params }], [{ id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(injector, params) }])
    }
    const params: ISetRangeValuesMutationParams = { unitId, subUnitId: site.sheet.id, cellValue: plan.cells as ISetRangeValuesMutationParams['cellValue'] }
    const undoParams = injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
    push([{ id: SetRangeValuesMutation.id, params }], [{ id: SetRangeValuesMutation.id, params: undoParams }])
    for (const def of plan.names) {
      const p = { unitId, id: `var-name-${runId}-${Math.random().toString(36).slice(2, 10)}`, name: def.name, formulaOrRefString: def.ref, localSheetId: WORKBOOK_SCOPE, comment: def.comment, hidden: false }
      push([{ id: SET_NAME_MUTATION, params: p }], [{ id: REMOVE_NAME_MUTATION, params: p }])
    }
    if (commands.hasCommand(ADD_CF_MUTATION)) {
      plan.cf.forEach((c, i) => {
        const cfId = `var-cf-${runId}-${i}`
        const rule = { cfId, ranges: [c.range], stopIfTrue: false, rule: c.rule }
        push([{ id: ADD_CF_MUTATION, params: { unitId, subUnitId: site.sheet.id, rule } }], [{ id: DELETE_CF_MUTATION, params: { unitId, subUnitId: site.sheet.id, cfId } }])
      })
    }
    // Drop-downs through the facade (only where data validation is loaded: not headless).
    const facade = api as unknown as { newDataValidation?: () => { requireValueInList(values: string[], multiple?: boolean, dropdown?: boolean): { setOptions(o: object): { build(): unknown } } } }
    const fSheet = api.getWorkbook(unitId)?.getSheetBySheetId(site.sheet.id)
    if (facade.newDataValidation && fSheet) {
      for (const v of plan.validations) {
        const range = fSheet.getRange(v.row, v.column, v.rows, 1) as unknown as { setDataValidation?: (rule: unknown) => unknown }
        if (!range.setDataValidation) break
        const rule = facade.newDataValidation().requireValueInList(v.values, false, true).setOptions({ allowBlank: true, showErrorMessage: true, error: `Choose ${v.values.join(', ')}.` }).build()
        await range.setDataValidation(rule)
      }
    }
    // The bridge chart: a live waterfall drawing over the helper table (not headless).
    if (spec && fSheet) {
      const add = (fSheet as unknown as { addFloatDomToPosition?: (layer: object, id?: string) => unknown }).addFloatDomToPosition
      if (typeof add === 'function') {
        const sheet = fSheet.getSheet()
        let x = ROW_HEADER
        for (let c = 0; c < plan.chartAnchor.column; c++) x += sheet.getColumnWidth(c)
        let y = COLUMN_HEADER
        for (let r = 0; r < plan.chartAnchor.row; r++) y += sheet.getRowHeight(r)
        const height = 340
        const width = 640
        const added = add.call(fSheet, {
          componentKey: CHART_COMPONENT_KEY,
          initPosition: { startX: x + 4, endX: x + 4 + width, startY: y + 4, endY: y + 4 + height },
          // Alt text for the accessibility checker (src/charts/alt-text.ts moves it onto the drawing).
          data: { spec, altText: bridgeAltText(resolved) },
          allowTransform: true,
        }, chartId)
        if (added) drawn = chartId
      }
    }
    if (options.notebook && commands.hasCommand(SET_NOTEBOOK_MUTATION)) {
      const blocks = [
        newBlock('text', { text: `## ${title}\n\nFavourable lines are marked ▲ and unfavourable ▼. Commentary is in the block's last column.` } as never),
        newBlock('range', { ref: `${quoteSheet(site.sheet.name)}!${columnLabel(plan.columns.line)}${plan.headerRow + 1}:${columnLabel(plan.columns.commentary)}${plan.lineRows[plan.lineRows.length - 1] + 1}`, title: 'Variance', maxRows: 60 } as never),
        ...(drawn ? [newBlock('chart', { chartId: drawn, title: bridgeTitle } as never)] : []),
      ]
      const notebook = newNotebook(title.slice(0, 80), blocks)
      push([{ id: SET_NOTEBOOK_MUTATION, params: { unitId, key: notebook.id, notebook } }], [{ id: SET_NOTEBOOK_MUTATION, params: { unitId, key: notebook.id, notebook: null } }])
      notebookId = notebook.id
    }
    commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: site.sheet.id })
  } finally {
    group?.dispose()
  }

  const unmatched: Record<string, string[]> = {}
  for (const s of resolved.sources) unmatched[s.header] = s.match.unmatched.map((i) => resolved.lines[i].label)
  return {
    unitId,
    sheet: site.sheet,
    prefix,
    title,
    headerRow: plan.headerRow,
    lines: resolved.lines.map((l, i) => ({ label: l.label, row: plan.lineRows[i], type: l.type, driver: l.driver, heading: l.heading })),
    columns: plan.columns,
    settings: plan.settings,
    names: plan.names.map((n) => n.name),
    unmatched,
    costs: resolved.costs.storage,
    period: resolved.period ? { mode: resolved.period.mode, period: resolved.period.period } : null,
    bridge: plan.bridge && spec
      ? { range: { startRow: plan.bridge.startRow, endRow: plan.bridge.endRow, startColumn: plan.bridge.startColumn, endColumn: plan.bridge.endColumn }, checkRow: plan.bridge.checkRow, chartId: drawn, spec }
      : null,
    notebookId,
  }
}
