/**
 * Cell-level difference between two workbook snapshots (what `workbook.save()`
 * and `.sheet` files hold). Pure; used by Version History's Compare and by
 * workbook compare (src/compare), which adds the workbook-level parts.
 *
 * Sheets are matched by id, then by name (`sheetMatch: 'name'` swaps the two,
 * for files that did not come from the same workbook), then by content for a
 * renamed sheet; a cell differs when its value or its formula text differs. A
 * cell that shares a formula (`si` without `f`) is compared by value and by
 * which shared formula it belongs to, since its own formula text exists only
 * in the live engine.
 *
 * Options used by workbook compare:
 * - `align`: rows and columns are aligned by content first (align.ts), so an
 *   inserted or deleted row or column is reported once (`rows`/`columns` on
 *   the sheet) and cells below or right of it are compared with the cells
 *   they moved from. Formulas of moved cells are compared relative to their
 *   cell (relative.ts), so `=A5*2` that became `=A6*2` by moving down is not a
 *   change.
 * - `styles`: number formats, fonts, fills, borders and alignment are compared
 *   too (`styleChanged`, `styleParts`).
 */
import { columnName } from '../io/a1'
import { type AxisAlignment, Interner, matchSequences, pairGaps } from './align'
import { relativeFormula } from './relative'

export interface SnapshotCell {
  v?: unknown
  t?: number | null
  f?: string | null
  si?: string | null
  s?: string | Record<string, unknown> | null
  p?: { body?: { dataStream?: string } } | null
}

export interface SnapshotSheet {
  id?: string
  name?: string
  hidden?: number | boolean
  cellData?: Record<number | string, Record<number | string, SnapshotCell | null | undefined> | null | undefined>
  rowData?: Record<number | string, { hd?: number | boolean | null; h?: number } | null | undefined>
  columnData?: Record<number | string, { hd?: number | boolean | null; w?: number } | null | undefined>
  mergeData?: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }>
}

export interface Snapshot {
  sheetOrder?: string[]
  sheets?: Record<string, SnapshotSheet | undefined>
  /** Shared cell styles, by id (a cell's `s` names one, or holds a style itself). */
  styles?: Record<string, Record<string, unknown> | null | undefined>
  resources?: Array<{ name?: string; data?: string }>
}

export type CellValue = string | number | boolean | null

export interface CellContent {
  value: CellValue
  /** Formula text with its "=", null for a constant. */
  formula: string | null
}

export type ChangeKind = 'added' | 'removed' | 'changed'

/** Parts of a cell's formatting that `styles: true` compares. */
export type StylePart = 'numberFormat' | 'font' | 'fill' | 'border' | 'alignment'

export interface CellChange {
  row: number
  column: number
  /** A1 address. */
  address: string
  kind: ChangeKind
  before: CellContent | null
  after: CellContent | null
  /** Which parts changed (for 'changed'). */
  valueChanged: boolean
  formulaChanged: boolean
  /** With `align`: where the cell was in the older snapshot, when that differs from `row`/`column`. */
  beforeRow?: number
  beforeColumn?: number
  beforeAddress?: string
  /** With `styles`: whether (and which part of) the formatting changed. */
  styleChanged?: boolean
  styleParts?: StylePart[]
  /** With `styles`: short descriptions of the formatting before and after, for the parts that changed. */
  beforeStyle?: string
  afterStyle?: string
}

export type SheetStatus = 'added' | 'removed' | 'changed' | 'unchanged'

/** Rows (or columns) inserted into and deleted from a sheet, found by `align`. */
export interface AxisChanges {
  /** Indices in the newer snapshot. */
  inserted: number[]
  /** Indices in the older snapshot. */
  deleted: number[]
}

export interface SheetDiff {
  /** Id in the newer snapshot (or the older one for a removed sheet). */
  sheetId: string
  name: string
  /** Set when the sheet was renamed. */
  previousName?: string
  /** Id in the older snapshot, when the sheet exists there. */
  previousSheetId?: string
  status: SheetStatus
  changes: CellChange[]
  /** True when there were more changes than `maxChanges` (the list is cut). */
  truncated: boolean
  counts: Record<ChangeKind, number>
  /** With `align`. */
  rows?: AxisChanges
  columns?: AxisChanges
  /** With `align`: for each row index of the newer sheet (up to its last used row), the older row it corresponds to, or -1. */
  rowMap?: Int32Array
  /** With `align`: the same for columns. */
  columnMap?: Int32Array
}

export interface WorkbookDiff {
  sheets: SheetDiff[]
  counts: Record<ChangeKind, number>
  /** True when nothing differs (cells, sheets, names). */
  identical: boolean
}

export interface DiffOptions {
  /** Most changes listed per sheet (counts stay exact). Default 5,000. */
  maxChanges?: number
  /** Align inserted/deleted rows and columns by content (see the top of this file). Default false. */
  align?: boolean
  /** Compare formatting too. Default false. */
  styles?: boolean
  /** Match sheets by id first (default: versions of one workbook) or by name first (two files). */
  sheetMatch?: 'id' | 'name'
}

const BOOLEAN = 3

/** What a stored cell shows: its value (rich text as plain text) and formula. */
export function cellContent(cell: SnapshotCell | null | undefined): CellContent | null {
  if (!cell) return null
  let value: CellValue = null
  const text = cell.p?.body?.dataStream
  if (typeof text === 'string' && text.length) value = text.replace(/\r?\n$/, '').replace(/\r\n$/, '').replace(/\r$/, '')
  else if (cell.v !== undefined && cell.v !== null && cell.v !== '') {
    if (cell.t === BOOLEAN) value = cell.v === 1 || cell.v === true || cell.v === 'TRUE' || cell.v === '1'
    else value = typeof cell.v === 'number' || typeof cell.v === 'string' || typeof cell.v === 'boolean' ? cell.v : String(cell.v)
  }
  const formula = typeof cell.f === 'string' && cell.f.startsWith('=') ? cell.f : null
  if (value === null && formula === null && !cell.si) return null
  return { value, formula: formula ?? (cell.si ? `=<shared:${cell.si}>` : null) }
}

function sameValue(a: CellValue, b: CellValue): boolean {
  if (typeof a === 'number' && typeof b === 'number') return a === b || Math.abs(a - b) <= 1e-12 * Math.max(1, Math.abs(a), Math.abs(b))
  return a === b
}

/** Numbers rounded the way `sameValue` tolerates, so equal values hash equally. */
function valueKey(value: CellValue): string {
  if (typeof value === 'number') return `n${Number.isInteger(value) ? value : Number(value.toPrecision(12))}`
  if (typeof value === 'boolean') return value ? 'bT' : 'bF'
  return value === null ? '' : `s${value}`
}

// ------------------------------------------------------------------ styles

type StyleData = Record<string, unknown>

function styleOf(snapshot: Snapshot, cell: SnapshotCell | null | undefined): StyleData | null {
  const s = cell?.s
  if (!s) return null
  if (typeof s === 'string') return snapshot.styles?.[s] ?? null
  return s
}

const json = (value: unknown) => (value === undefined || value === null ? '' : JSON.stringify(value))

/** Each compared part of a style as a comparable string ('' when unset). */
export function styleParts(style: StyleData | null): Record<StylePart, string> {
  if (!style) return { numberFormat: '', font: '', fill: '', border: '', alignment: '' }
  const n = style.n as { pattern?: string } | undefined
  const font = ['ff', 'fs', 'it', 'bl', 'ul', 'st', 'ol', 'cl', 'va']
    .map((key) => {
      const value = style[key]
      // Off flags are the same as unset.
      if (value === 0 || value === undefined || value === null) return ''
      if (typeof value === 'object' && value && 's' in value && !(value as { s?: number }).s) return ''
      return `${key}=${json(value)}`
    })
    .filter(Boolean)
    .join(';')
  const bg = (style.bg as { rgb?: string } | undefined)?.rgb ?? ''
  const alignment = ['ht', 'vt', 'tb', 'tr', 'td']
    .map((key) => (style[key] === undefined || style[key] === null || style[key] === 0 ? '' : `${key}=${json(style[key])}`))
    .filter(Boolean)
    .join(';')
  return { numberFormat: n?.pattern ?? '', font, fill: bg.toUpperCase(), border: json(style.bd), alignment }
}

const STYLE_PARTS: StylePart[] = ['numberFormat', 'font', 'fill', 'border', 'alignment']
const PART_LABEL: Record<StylePart, string> = { numberFormat: 'format', font: 'font', fill: 'fill', border: 'border', alignment: 'alignment' }

function describeStyle(parts: Record<StylePart, string>, which: StylePart[]): string {
  return which.map((part) => `${PART_LABEL[part]}: ${parts[part] || '(none)'}`).join('; ')
}

// ------------------------------------------------------------------ cells

interface CellEntry {
  row: number
  column: number
  content: CellContent | null
  /** Value plus formula relative to its cell: equal for an unchanged cell that moved. */
  key: string
  style: Record<StylePart, string> | null
  styleKey: string
}

interface SheetCells {
  /** Cells by row, each row's cells by column. */
  rows: Map<number, Map<number, CellEntry>>
  count: number
  endRow: number
  endColumn: number
}

function readCells(snapshot: Snapshot, sheet: SnapshotSheet | undefined, withStyles: boolean, relative: boolean): SheetCells {
  const rows = new Map<number, Map<number, CellEntry>>()
  let count = 0
  let endRow = -1
  let endColumn = -1
  for (const [r, columns] of Object.entries(sheet?.cellData ?? {})) {
    if (!columns) continue
    const row = Number(r)
    let line: Map<number, CellEntry> | undefined
    for (const [c, cell] of Object.entries(columns)) {
      const content = cellContent(cell)
      const style = withStyles ? styleParts(styleOf(snapshot, cell)) : null
      const styleKey = style ? STYLE_PARTS.map((part) => style[part]).join('\u0002') : ''
      if (!content && !styleKey.replace(/\u0002/g, '')) continue
      const column = Number(c)
      const formula = content?.formula ? (relative ? relativeFormula(content.formula, row, column) : content.formula) : ''
      const key = content ? `${valueKey(content.value)}\u0001${formula}` : ''
      line ??= new Map()
      line.set(column, { row, column, content, key, style, styleKey })
      count++
      if (column > endColumn) endColumn = column
    }
    if (line) {
      rows.set(row, line)
      if (row > endRow) endRow = row
    }
  }
  return { rows, count, endRow, endColumn }
}

const fullKey = (entry: CellEntry | undefined) => (entry ? `${entry.key}\u0003${entry.styleKey}` : '')

// ------------------------------------------------------------------ alignment

interface Alignment {
  rows: AxisAlignment
  columns: AxisAlignment
}

/** Rows as signatures over the columns given (old/new column -> shared slot), or all columns by index. */
function rowSignatures(cells: SheetCells, count: number, interner: Interner, slots: Map<number, number> | null): Int32Array {
  const out = new Int32Array(count)
  for (let r = 0; r < count; r++) {
    const line = cells.rows.get(r)
    if (!line) continue
    const parts: string[] = []
    const sorted = [...line.values()].sort((a, b) => a.column - b.column)
    for (const entry of sorted) {
      const slot = slots ? slots.get(entry.column) : entry.column
      if (slot === undefined) continue
      parts.push(`${slot}\u0004${fullKey(entry)}`)
    }
    out[r] = parts.length ? interner.id(parts.join('\u0005')) + 1 : 0
  }
  return out
}

/** Columns as signatures over the rows given (row -> shared slot), or all rows by index. */
function columnSignatures(cells: SheetCells, count: number, interner: Interner, slots: Map<number, number> | null): Int32Array {
  const parts: string[][] = Array.from({ length: count }, () => [])
  const rows = [...cells.rows.keys()].sort((a, b) => a - b)
  for (const r of rows) {
    const slot = slots ? slots.get(r) : r
    if (slot === undefined) continue
    for (const entry of cells.rows.get(r)!.values()) if (entry.column < count) parts[entry.column].push(`${slot}\u0004${fullKey(entry)}`)
  }
  const out = new Int32Array(count)
  for (let c = 0; c < count; c++) out[c] = parts[c].length ? interner.id(parts[c].join('\u0005')) + 1 : 0
  return out
}

/** How many cells two rows (or columns) share, for pairing edited rows. */
function lineSimilarity(a: Map<number, CellEntry> | undefined, b: Map<number, CellEntry> | undefined, slotsA: Map<number, number> | null, slotsB: Map<number, number> | null): number {
  if (!a || !b) return 0
  const bySlot = new Map<number, string>()
  for (const entry of b.values()) {
    const slot = slotsB ? slotsB.get(entry.column) : entry.column
    if (slot !== undefined) bySlot.set(slot, fullKey(entry))
  }
  let same = 0
  for (const entry of a.values()) {
    const slot = slotsA ? slotsA.get(entry.column) : entry.column
    if (slot !== undefined && bySlot.get(slot) === fullKey(entry) && entry.key) same++
  }
  return same
}

function columnsOf(cells: SheetCells): Map<number, Map<number, CellEntry>> {
  const out = new Map<number, Map<number, CellEntry>>()
  for (const line of cells.rows.values()) for (const entry of line.values()) {
    let column = out.get(entry.column)
    if (!column) out.set(entry.column, (column = new Map()))
    column.set(entry.row, entry)
  }
  return out
}

/** Slot maps from pairs: old index -> pair number and new index -> pair number. */
function slotsOf(pairs: Array<[number, number]>): [Map<number, number>, Map<number, number>] {
  const a = new Map<number, number>()
  const b = new Map<number, number>()
  pairs.forEach(([i, j], k) => {
    a.set(i, k)
    b.set(j, k)
  })
  return [a, b]
}

function alignRows(before: SheetCells, after: SheetCells, nOld: number, nNew: number, columnPairs: Array<[number, number]> | null): AxisAlignment {
  const interner = new Interner()
  const [slotA, slotB] = columnPairs ? slotsOf(columnPairs) : [null, null]
  const a = rowSignatures(before, nOld, interner, slotA)
  const b = rowSignatures(after, nNew, interner, slotB)
  return pairGaps(nOld, nNew, matchSequences(a, b), (i, j) => lineSimilarity(before.rows.get(i), after.rows.get(j), slotA, slotB))
}

function alignColumns(before: SheetCells, after: SheetCells, nOld: number, nNew: number, rowPairs: Array<[number, number]> | null): AxisAlignment {
  const interner = new Interner()
  const [slotA, slotB] = rowPairs ? slotsOf(rowPairs) : [null, null]
  const a = columnSignatures(before, nOld, interner, slotA)
  const b = columnSignatures(after, nNew, interner, slotB)
  const colsA = columnsOf(before)
  const colsB = columnsOf(after)
  // Each column as slot -> cell key, built when a gap first needs it.
  const keyed = new Map<string, Map<number, string>>()
  const keysOf = (side: 'a' | 'b', index: number) => {
    const id = `${side}${index}`
    let map = keyed.get(id)
    if (!map) {
      map = new Map()
      const slots = side === 'a' ? slotA : slotB
      for (const [row, entry] of (side === 'a' ? colsA : colsB).get(index) ?? []) {
        const slot = slots ? slots.get(row) : row
        if (slot !== undefined && entry.key) map.set(slot, fullKey(entry))
      }
      keyed.set(id, map)
    }
    return map
  }
  const similarity = (i: number, j: number) => {
    const x = keysOf('a', i)
    const y = keysOf('b', j)
    let same = 0
    for (const [slot, key] of x) if (y.get(slot) === key) same++
    return same
  }
  return pairGaps(nOld, nNew, matchSequences(a, b), similarity)
}

/** Matched cells with equal content under an alignment: the measure of how good it is. */
function agreement(before: SheetCells, after: SheetCells, alignment: Alignment): number {
  const columnTo = new Map(alignment.columns.pairs)
  let same = 0
  for (const [i, j] of alignment.rows.pairs) {
    const a = before.rows.get(i)
    const b = after.rows.get(j)
    if (!a || !b) continue
    for (const entry of a.values()) {
      const to = columnTo.get(entry.column)
      if (to !== undefined && fullKey(b.get(to)) === fullKey(entry)) same++
    }
  }
  return same
}

function align(before: SheetCells, after: SheetCells): Alignment {
  const nOldRows = before.endRow + 1
  const nNewRows = after.endRow + 1
  const nOldCols = before.endColumn + 1
  const nNewCols = after.endColumn + 1
  // Rows first (finds inserted rows when columns did not move)...
  const rowsA = alignRows(before, after, nOldRows, nNewRows, null)
  const colsA = alignColumns(before, after, nOldCols, nNewCols, rowsA.pairs)
  const first: Alignment = { rows: alignRows(before, after, nOldRows, nNewRows, colsA.pairs), columns: colsA }
  const noAxisChange = (x: Alignment) => !x.rows.inserted.length && !x.rows.deleted.length && !x.columns.inserted.length && !x.columns.deleted.length
  const firstScore = agreement(before, after, first)
  if (firstScore === Math.min(before.count, after.count) && noAxisChange(first)) return first
  // ...then columns first (finds inserted columns, which change every row's signature).
  const colsB = alignColumns(before, after, nOldCols, nNewCols, null)
  const rowsB = alignRows(before, after, nOldRows, nNewRows, colsB.pairs)
  const second: Alignment = { rows: rowsB, columns: alignColumns(before, after, nOldCols, nNewCols, rowsB.pairs) }
  return agreement(before, after, second) > firstScore ? second : first
}

function identity(count: number): AxisAlignment {
  return { pairs: Array.from({ length: count }, (_, i): [number, number] => [i, i]), deleted: [], inserted: [] }
}

// ------------------------------------------------------------------ one sheet

type SheetResult = Omit<SheetDiff, 'sheetId' | 'name' | 'status' | 'previousName' | 'previousSheetId'>

function diffSheet(
  beforeBook: Snapshot,
  afterBook: Snapshot,
  before: SnapshotSheet | undefined,
  after: SnapshotSheet | undefined,
  options: Required<Pick<DiffOptions, 'maxChanges' | 'align' | 'styles'>>,
): SheetResult {
  const aligned = options.align && !!before && !!after
  const a = readCells(beforeBook, before, options.styles, aligned)
  const b = readCells(afterBook, after, options.styles, aligned)
  const changes: CellChange[] = []
  const counts: Record<ChangeKind, number> = { added: 0, removed: 0, changed: 0 }
  const push = (change: Omit<CellChange, 'address'>) => {
    counts[change.kind]++
    if (changes.length > options.maxChanges * 4) return
    const item: CellChange = { ...change, address: `${columnName(change.column)}${change.row + 1}` }
    if (item.beforeRow !== undefined && (item.beforeRow !== item.row || item.beforeColumn !== item.column)) item.beforeAddress = `${columnName(item.beforeColumn!)}${item.beforeRow + 1}`
    else {
      delete item.beforeRow
      delete item.beforeColumn
    }
    changes.push(item)
  }
  const compare = (old: CellEntry | undefined, next: CellEntry | undefined, row: number, column: number, oldRow: number, oldColumn: number) => {
    const where = aligned ? { beforeRow: oldRow, beforeColumn: oldColumn } : {}
    if (old?.content && !next?.content) {
      push({ row, column, kind: 'removed', before: old.content, after: null, valueChanged: true, formulaChanged: old.content.formula !== null, ...where })
      return
    }
    if (!old?.content && next?.content) {
      push({ row, column, kind: 'added', before: null, after: next.content, valueChanged: true, formulaChanged: next.content.formula !== null, ...where })
      return
    }
    const valueChanged = !!old?.content && !!next?.content && !sameValue(old.content.value, next.content.value)
    const formulaChanged = !!old?.content && !!next?.content && (aligned ? old.key.split('\u0001')[1] !== next.key.split('\u0001')[1] : old.content.formula !== next.content.formula)
    let style: Pick<CellChange, 'styleChanged' | 'styleParts' | 'beforeStyle' | 'afterStyle'> = {}
    if (options.styles && (old?.styleKey ?? '') !== (next?.styleKey ?? '')) {
      const x = old?.style ?? styleParts(null)
      const y = next?.style ?? styleParts(null)
      const parts = STYLE_PARTS.filter((part) => x[part] !== y[part])
      if (parts.length) style = { styleChanged: true, styleParts: parts, beforeStyle: describeStyle(x, parts), afterStyle: describeStyle(y, parts) }
    }
    if (valueChanged || formulaChanged || style.styleChanged) {
      push({ row, column, kind: 'changed', before: old?.content ?? null, after: next?.content ?? null, valueChanged, formulaChanged, ...style, ...where })
    }
  }

  let rows: AxisAlignment
  let columns: AxisAlignment
  if (aligned) ({ rows, columns } = align(a, b))
  else {
    rows = identity(Math.max(a.endRow, b.endRow) + 1)
    columns = identity(Math.max(a.endColumn, b.endColumn) + 1)
  }

  if (!aligned) {
    // Position by position: every stored cell on either side.
    for (const [r, line] of a.rows) for (const [c, old] of line) compare(old, b.rows.get(r)?.get(c), r, c, r, c)
    for (const [r, line] of b.rows) for (const [c, next] of line) if (!a.rows.get(r)?.has(c)) compare(undefined, next, r, c, r, c)
  } else {
    const columnPairs = columns.pairs
    for (const [i, j] of rows.pairs) {
      const x = a.rows.get(i)
      const y = b.rows.get(j)
      if (!x && !y) continue
      for (const [ci, cj] of columnPairs) {
        const old = x?.get(ci)
        const next = y?.get(cj)
        if (old || next) compare(old, next, j, cj, i, ci)
      }
    }
  }
  changes.sort((x, y) => x.row - y.row || x.column - y.column)
  const result: SheetResult = { changes: changes.slice(0, options.maxChanges), truncated: counts.added + counts.removed + counts.changed > options.maxChanges, counts }
  if (aligned) {
    result.rows = { inserted: rows.inserted, deleted: rows.deleted }
    result.columns = { inserted: columns.inserted, deleted: columns.deleted }
    const rowMap = new Int32Array(b.endRow + 1).fill(-1)
    for (const [i, j] of rows.pairs) if (j < rowMap.length) rowMap[j] = i
    const columnMap = new Int32Array(b.endColumn + 1).fill(-1)
    for (const [i, j] of columns.pairs) if (j < columnMap.length) columnMap[j] = i
    result.rowMap = rowMap
    result.columnMap = columnMap
  }
  return result
}

// ------------------------------------------------------------------ sheets

const orderOf = (snapshot: Snapshot) => snapshot.sheetOrder?.filter((id) => snapshot.sheets?.[id]) ?? Object.keys(snapshot.sheets ?? {})

/** Distinct cell values of a sheet (a sample), for matching renamed sheets by content. */
function valueSet(sheet: SnapshotSheet | undefined, limit = 20_000): Set<string> {
  const out = new Set<string>()
  for (const columns of Object.values(sheet?.cellData ?? {})) {
    for (const cell of Object.values(columns ?? {})) {
      const content = cellContent(cell)
      if (content) out.add(`${valueKey(content.value)}|${content.formula ?? ''}`)
      if (out.size >= limit) return out
    }
  }
  return out
}

function similarity(a: Set<string>, b: Set<string>): number {
  if (!a.size && !b.size) return 1
  let shared = 0
  for (const item of a) if (b.has(item)) shared++
  return shared / (a.size + b.size - shared)
}

/** New sheet id -> old sheet id. */
export function matchSheets(before: Snapshot, after: Snapshot, by: 'id' | 'name' = 'id'): Map<string, string> {
  const oldIds = orderOf(before)
  const newIds = orderOf(after)
  const matched = new Map<string, string>()
  const used = new Set<string>()
  const byId = () => {
    for (const id of newIds) {
      if (matched.has(id) || used.has(id) || !before.sheets?.[id]) continue
      // Matching by name first: an id match only stands if the names do not belong to other sheets.
      if (by === 'name' && oldIds.some((old) => !used.has(old) && old !== id && before.sheets?.[old]?.name === after.sheets?.[id]?.name)) continue
      matched.set(id, id)
      used.add(id)
    }
  }
  const byName = () => {
    for (const id of newIds) {
      if (matched.has(id)) continue
      const name = after.sheets?.[id]?.name
      const old = oldIds.find((candidate) => !used.has(candidate) && before.sheets?.[candidate]?.name === name)
      if (old) {
        matched.set(id, old)
        used.add(old)
      }
    }
  }
  if (by === 'name') {
    byName()
    byId()
  } else {
    byId()
    byName()
  }
  // A renamed sheet in a file that did not keep ids: the most similar leftover, if similar enough.
  const leftNew = newIds.filter((id) => !matched.has(id))
  const leftOld = oldIds.filter((id) => !used.has(id))
  if (leftNew.length && leftOld.length) {
    const sets = new Map<string, Set<string>>()
    const setOf = (book: Snapshot, id: string, key: string) => {
      if (!sets.has(key)) sets.set(key, valueSet(book.sheets?.[id]))
      return sets.get(key)!
    }
    const candidates: Array<{ newId: string; oldId: string; score: number }> = []
    for (const newId of leftNew) for (const oldId of leftOld) {
      const score = similarity(setOf(before, oldId, `o:${oldId}`), setOf(after, newId, `n:${newId}`))
      if (score >= 0.5) candidates.push({ newId, oldId, score })
    }
    candidates.sort((x, y) => y.score - x.score)
    for (const { newId, oldId } of candidates) {
      if (matched.has(newId) || used.has(oldId)) continue
      matched.set(newId, oldId)
      used.add(oldId)
    }
  }
  return matched
}

/** Differences from `before` to `after`. */
export function diffWorkbooks(before: Snapshot, after: Snapshot, options: DiffOptions = {}): WorkbookDiff {
  const settings = { maxChanges: options.maxChanges ?? 5000, align: options.align ?? false, styles: options.styles ?? false }
  const oldIds = orderOf(before)
  const newIds = orderOf(after)
  const matched = matchSheets(before, after, options.sheetMatch ?? 'id')
  const used = new Set(matched.values())
  const sheets: SheetDiff[] = []
  for (const id of newIds) {
    const newSheet = after.sheets?.[id]
    const oldId = matched.get(id)
    const oldSheet = oldId ? before.sheets?.[oldId] : undefined
    const result = diffSheet(before, after, oldSheet, newSheet, settings)
    const name = newSheet?.name ?? id
    const changed = result.counts.added + result.counts.removed + result.counts.changed > 0
      || !!result.rows?.inserted.length || !!result.rows?.deleted.length || !!result.columns?.inserted.length || !!result.columns?.deleted.length
    const renamed = oldSheet && oldSheet.name !== newSheet?.name
    sheets.push({
      sheetId: id,
      name,
      ...(renamed ? { previousName: oldSheet.name ?? oldId } : {}),
      ...(oldSheet && oldId ? { previousSheetId: oldId } : {}),
      status: !oldSheet ? 'added' : changed || renamed ? 'changed' : 'unchanged',
      ...result,
    })
  }
  for (const id of oldIds) {
    if (used.has(id)) continue
    const result = diffSheet(before, after, before.sheets?.[id], undefined, settings)
    sheets.push({ sheetId: id, name: before.sheets?.[id]?.name ?? id, previousSheetId: id, status: 'removed', ...result })
  }
  const counts: Record<ChangeKind, number> = { added: 0, removed: 0, changed: 0 }
  for (const sheet of sheets) for (const kind of ['added', 'removed', 'changed'] as const) counts[kind] += sheet.counts[kind]
  return { sheets, counts, identical: sheets.every((sheet) => sheet.status === 'unchanged') }
}

/** A value as the diff list shows it: the formula, or the value when only the value changed (`valueOnly`). */
export function displayContent(content: CellContent | null, valueOnly = false): string {
  if (!content) return ''
  if (!valueOnly && content.formula && !content.formula.startsWith('=<shared:')) return content.formula
  if (content.value === null) return content.formula ? '(shared formula)' : ''
  if (typeof content.value === 'boolean') return content.value ? 'TRUE' : 'FALSE'
  return String(content.value)
}
