/**
 * Sparklines: small charts drawn inside one cell (Excel's Insert > Sparklines).
 *
 * The model follows Excel's own (`x14:sparklineGroup`): sparklines live in
 * groups that share one type, one set of colours and markers and one axis rule,
 * and each sparkline is a location cell plus a one-row or one-column source
 * range. State is per sheet (the sheet the sparkline cells are on), stored as
 * the `SHEET_SPARKLINE_PLUGIN` resource. Pure data, no spreadsheet objects.
 */
import type { CellRange } from '../model'

export const SPARKLINE_STATE_VERSION = 1

export type SparklineType = 'line' | 'column' | 'winloss'
export type EmptyCells = 'gap' | 'zero' | 'span'
export type AxisRule = 'individual' | 'group' | 'custom'

export interface SparklineSource {
  sheetId: string
  range: CellRange
}

export interface Sparkline {
  /** The cell the sparkline is drawn in, on the sheet that holds the group. */
  row: number
  column: number
  source: SparklineSource
}

export interface SparklineColors {
  series: string
  negative: string
  axis: string
  markers: string
  high: string
  low: string
  first: string
  last: string
}

export interface SparklineGroup {
  id: string
  type: SparklineType
  sparklines: Sparkline[]
  colors: SparklineColors
  /** Line sparklines: a marker on every point. */
  markers: boolean
  high: boolean
  low: boolean
  first: boolean
  last: boolean
  negative: boolean
  /** Horizontal axis at zero, drawn when zero is inside the vertical range. */
  axis: boolean
  /** Line width in points (Excel's unit). */
  lineWeight: number
  emptyCells: EmptyCells
  /** Plot values in hidden rows and columns too. */
  displayHidden: boolean
  minAxis: AxisRule
  maxAxis: AxisRule
  manualMin: number | null
  manualMax: number | null
  rightToLeft: boolean
  /**
   * Excel's date axis: points are spaced by these dates (a range as long as each
   * sparkline's data, on any sheet) instead of evenly; `null` spaces them evenly.
   */
  dateAxis: SparklineSource | null
}

export interface SparklineState {
  version: number
  /** Groups per sheet id (the sheet the sparkline cells are on). */
  sheets: Record<string, SparklineGroup[]>
}

export const SPARKLINE_TYPE_LABELS: Record<SparklineType, string> = { line: 'Line', column: 'Column', winloss: 'Win/Loss' }

/** Default colours: the chart palette's first hue for the series and its red for emphasis. */
export function defaultColors(): SparklineColors {
  return {
    series: '#257de0',
    negative: '#ec4647',
    axis: '#191919',
    markers: '#257de0',
    high: '#00b894',
    low: '#ec4647',
    first: '#6a4ce2',
    last: '#f47230',
  }
}

export function createGroup(init: Pick<SparklineGroup, 'id' | 'sparklines'> & Partial<SparklineGroup>): SparklineGroup {
  return {
    type: 'line',
    colors: defaultColors(),
    markers: false,
    high: false,
    low: false,
    first: false,
    last: false,
    negative: false,
    axis: false,
    lineWeight: 1.25,
    emptyCells: 'gap',
    displayHidden: false,
    minAxis: 'individual',
    maxAxis: 'individual',
    manualMin: null,
    manualMax: null,
    rightToLeft: false,
    dateAxis: null,
    ...init,
  }
}

export function emptyState(): SparklineState {
  return { version: SPARKLINE_STATE_VERSION, sheets: {} }
}

export function isEmptyState(state: SparklineState): boolean {
  return Object.values(state.sheets).every((groups) => !groups.length)
}

type Json = Record<string, unknown>
const isObject = (value: unknown): value is Json => typeof value === 'object' && value !== null && !Array.isArray(value)
const finite = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value)
const isIndex = (value: unknown): value is number => Number.isInteger(value) && (value as number) >= 0
const COLOR = /^#[0-9a-f]{6}$/i

function pick<T>(value: unknown, allowed: readonly T[], fallback: T): T {
  return allowed.includes(value as T) ? value as T : fallback
}

function readRange(raw: unknown): CellRange | null {
  if (!isObject(raw)) return null
  const { startRow, endRow, startColumn, endColumn } = raw
  if (![startRow, endRow, startColumn, endColumn].every(isIndex)) return null
  return {
    startRow: Math.min(startRow as number, endRow as number),
    endRow: Math.max(startRow as number, endRow as number),
    startColumn: Math.min(startColumn as number, endColumn as number),
    endColumn: Math.max(startColumn as number, endColumn as number),
  }
}

function readSparkline(raw: unknown): Sparkline | null {
  if (!isObject(raw) || !isIndex(raw.row) || !isIndex(raw.column) || !isObject(raw.source)) return null
  const range = readRange(raw.source.range)
  if (!range || typeof raw.source.sheetId !== 'string') return null
  return { row: raw.row, column: raw.column, source: { sheetId: raw.source.sheetId, range } }
}

/** Reads one stored group of any version; `null` when it has no usable sparkline. */
export function readGroup(raw: unknown): SparklineGroup | null {
  if (!isObject(raw)) return null
  const sparklines = Array.isArray(raw.sparklines) ? raw.sparklines.map(readSparkline).filter((s): s is Sparkline => s !== null) : []
  if (!sparklines.length) return null
  const base = createGroup({ id: typeof raw.id === 'string' && raw.id ? raw.id : newGroupId(), sparklines })
  const colors = isObject(raw.colors) ? raw.colors : {}
  const readColors = {} as SparklineColors
  for (const key of Object.keys(base.colors) as Array<keyof SparklineColors>) {
    readColors[key] = typeof colors[key] === 'string' && COLOR.test(colors[key] as string) ? (colors[key] as string).toLowerCase() : base.colors[key]
  }
  const flag = (key: string, fallback: boolean) => (typeof raw[key] === 'boolean' ? raw[key] as boolean : fallback)
  return {
    ...base,
    type: pick(raw.type, ['line', 'column', 'winloss'] as const, 'line'),
    colors: readColors,
    markers: flag('markers', false),
    high: flag('high', false),
    low: flag('low', false),
    first: flag('first', false),
    last: flag('last', false),
    negative: flag('negative', false),
    axis: flag('axis', false),
    lineWeight: finite(raw.lineWeight) && raw.lineWeight > 0 ? Math.min(6, raw.lineWeight) : base.lineWeight,
    emptyCells: pick(raw.emptyCells, ['gap', 'zero', 'span'] as const, 'gap'),
    displayHidden: flag('displayHidden', false),
    minAxis: pick(raw.minAxis, ['individual', 'group', 'custom'] as const, 'individual'),
    maxAxis: pick(raw.maxAxis, ['individual', 'group', 'custom'] as const, 'individual'),
    manualMin: finite(raw.manualMin) ? raw.manualMin : null,
    manualMax: finite(raw.manualMax) ? raw.manualMax : null,
    rightToLeft: flag('rightToLeft', false),
    dateAxis: readSource(raw.dateAxis),
  }
}

function readSource(raw: unknown): SparklineSource | null {
  if (!isObject(raw) || typeof raw.sheetId !== 'string' || !raw.sheetId) return null
  const range = readRange(raw.range)
  return range ? { sheetId: raw.sheetId, range } : null
}

/** Reads the stored resource; anything damaged is dropped rather than failing the workbook. */
export function readState(raw: unknown): SparklineState {
  const state = emptyState()
  if (!isObject(raw) || !isObject(raw.sheets)) return state
  for (const [sheetId, groups] of Object.entries(raw.sheets)) {
    if (!Array.isArray(groups)) continue
    const read = groups.map(readGroup).filter((g): g is SparklineGroup => g !== null)
    if (read.length) state.sheets[sheetId] = read
  }
  return state
}

let counter = 0
export function newGroupId(): string {
  counter += 1
  return `spk-${Date.now().toString(36)}${counter.toString(36)}${Math.random().toString(36).slice(2, 6)}`
}

/**
 * Pairs a data range with a location range, as Excel's Create Sparklines dialog
 * does: the location is one row or one column of cells, and the data is cut
 * into that many one-dimensional ranges along the matching side. Returns
 * `null` with a reason when the two do not fit.
 */
export function planSparklines(sheetId: string, data: CellRange, location: CellRange): Sparkline[] | string {
  const locRows = location.endRow - location.startRow + 1
  const locColumns = location.endColumn - location.startColumn + 1
  const dataRows = data.endRow - data.startRow + 1
  const dataColumns = data.endColumn - data.startColumn + 1
  if (locRows > 1 && locColumns > 1) return 'The location must be a single row or a single column of cells.'
  const count = Math.max(locRows, locColumns)
  const cells = Array.from({ length: count }, (_, i) => (locRows > 1
    ? { row: location.startRow + i, column: location.startColumn }
    : { row: location.startRow, column: location.startColumn + i }))
  const byRow = (i: number): Sparkline => ({ ...cells[i], source: { sheetId, range: { startRow: data.startRow + i, endRow: data.startRow + i, startColumn: data.startColumn, endColumn: data.endColumn } } })
  const byColumn = (i: number): Sparkline => ({ ...cells[i], source: { sheetId, range: { startRow: data.startRow, endRow: data.endRow, startColumn: data.startColumn + i, endColumn: data.startColumn + i } } })
  if (count === 1) {
    if (dataRows > 1 && dataColumns > 1) return 'For one sparkline, the data must be a single row or a single column.'
    return [{ ...cells[0], source: { sheetId, range: { ...data } } }]
  }
  // A column of locations takes one data row each; a row of locations one data column each.
  // When the data is a single line in the other direction, it still fits either way round.
  if (locRows > 1) {
    if (dataRows === count) return cells.map((_, i) => byRow(i))
    if (dataColumns === count) return cells.map((_, i) => byColumn(i))
  } else {
    if (dataColumns === count) return cells.map((_, i) => byColumn(i))
    if (dataRows === count) return cells.map((_, i) => byRow(i))
  }
  return 'The data range does not match the location: use as many data rows (or columns) as location cells.'
}

/** Finds the group and position of the sparkline drawn in a cell. */
export function sparklineAt(groups: ReadonlyArray<SparklineGroup>, row: number, column: number): { group: SparklineGroup; index: number } | null {
  for (const group of groups) {
    const index = group.sparklines.findIndex((s) => s.row === row && s.column === column)
    if (index >= 0) return { group, index }
  }
  return null
}

/**
 * Groups with every sparkline inside `range` removed (Excel's Clear Selected
 * Sparklines); groups left empty disappear.
 */
export function clearCells(groups: ReadonlyArray<SparklineGroup>, range: CellRange): SparklineGroup[] {
  const inside = (s: Sparkline) => s.row >= range.startRow && s.row <= range.endRow && s.column >= range.startColumn && s.column <= range.endColumn
  return groups
    .map((group) => ({ ...group, sparklines: group.sparklines.filter((s) => !inside(s)) }))
    .filter((group) => group.sparklines.length > 0)
}

/** Takes every sparkline in `range` out of its group into a group of its own, keeping its settings. */
export function ungroupCells(groups: ReadonlyArray<SparklineGroup>, range: CellRange): SparklineGroup[] {
  const inside = (s: Sparkline) => s.row >= range.startRow && s.row <= range.endRow && s.column >= range.startColumn && s.column <= range.endColumn
  const out: SparklineGroup[] = []
  for (const group of groups) {
    const moving = group.sparklines.filter(inside)
    if (!moving.length || group.sparklines.length === 1) {
      out.push(group)
      continue
    }
    const staying = group.sparklines.filter((s) => !inside(s))
    if (staying.length) out.push({ ...group, sparklines: staying })
    moving.forEach((s) => out.push({ ...group, id: newGroupId(), sparklines: [s] }))
  }
  return out
}

/** Puts every sparkline that has a cell in `range` into one group, with the settings of the first group found. */
export function groupCells(groups: ReadonlyArray<SparklineGroup>, range: CellRange): SparklineGroup[] {
  const inside = (s: Sparkline) => s.row >= range.startRow && s.row <= range.endRow && s.column >= range.startColumn && s.column <= range.endColumn
  let target: SparklineGroup | null = null
  const out: SparklineGroup[] = []
  const moved: Sparkline[] = []
  for (const group of groups) {
    const moving = group.sparklines.filter(inside)
    if (!moving.length) {
      out.push(group)
      continue
    }
    target ??= group
    moved.push(...moving)
    const staying = group.sparklines.filter((s) => !inside(s))
    if (staying.length && group !== target) out.push({ ...group, sparklines: staying })
    else if (group === target && staying.length) moved.push(...staying)
  }
  if (target) out.push({ ...target, sparklines: moved })
  return out
}
