/**
 * Three-way merge of workbook snapshots. Pure: no engine, no DOM.
 *
 * Inputs are three `workbook.save()` snapshots: `base` (the common ancestor: the version the
 * branch was created from), `ours` (the line being merged into, the target) and `theirs` (the
 * branch being merged). A change made on only one side since `base` is taken automatically;
 * the same change on both sides is fine; different changes to the same thing are a conflict.
 * Unresolved conflicts keep ours in `merged`; `resolutions` (by conflict id, which is stable
 * for the same inputs) pick ours, theirs, or for cells an edited value.
 *
 * What is merged:
 * - Sheets, matched by id, then by name: added, deleted (a deletion against an edit on the
 *   other side is a conflict), renamed (two different new names conflict), reordered (one
 *   side's new order wins; both reordered: ours, with a note), other sheet settings
 *   (freeze, tab colour, hidden, gridlines…) key by key.
 * - Rows and columns are aligned per side against base (src/workbook/align.ts: rows as
 *   signatures, longest common subsequence, edited rows paired by similarity), so a row
 *   inserted on one side moves the other side's edits with it instead of making every cell
 *   below a conflict. Inserts and deletes are then combined like diff3; a row deleted on one
 *   side and edited on the other is a conflict. When an alignment looks unreliable (rows
 *   paired that share nothing while rows were also inserted or deleted), that sheet falls
 *   back to cell-by-cell by position and `notes` says so.
 * - Per cell: content (value / formula / rich text), style (resolved, so style ids may
 *   differ) and note, each three-way. Formulas are compared and written in the merged
 *   workbook's coordinates: references move through the other side's inserted and deleted
 *   rows/columns (formula-shift.ts) and follow sheets the other side renamed. Formula cells
 *   are compared by formula only (the cached value is recalculated).
 * - Row heights/hidden and column widths/hidden; merged cells (as a set, mapped through the
 *   alignment).
 * - Plugin resources: keyed ones (resources.ts: defined names, validation, conditional
 *   formats, comments, tables, filters, drawings incl. charts, notebooks, print settings,
 *   sparklines) entry by entry; any other resource as a whole (taken from the side that
 *   changed it; both changed: a conflict). Notes are merged per cell. The branches resource
 *   itself is always ours.
 *
 * Known limits (also in the report): shared-formula followers (`si` without `f`) are not
 * re-pointed when rows move; resource entries changed on one side keep their own ranges and
 * positions even if the other side inserted rows; whole-row/column references and names in
 * formulas are not moved.
 */
import { columnName } from '../io/a1'
import type { InsertRemove, RefTextContext } from '../util/ref-shift'
import { type AxisAlignment, Interner, matchSequences, pairGaps } from '../workbook/align'
import { relativeFormula } from '../workbook/relative'
import { axisChanges, shiftFormula } from './formula-shift'
import { BRANCHES_RESOURCE } from './model'
import { entriesOf, entryLabel, KEYED_RESOURCES, rebuild, stable } from './resources'

type Obj = Record<string, unknown>

export interface MergeCell {
  v?: unknown
  t?: number | null
  f?: string | null
  si?: string | null
  s?: string | Obj | null
  p?: { body?: { dataStream?: string; textRuns?: unknown } } | null
  [key: string]: unknown
}

export interface MergeSheet {
  id?: string
  name?: string
  cellData?: Record<string, Record<string, MergeCell | null | undefined> | null | undefined>
  rowData?: Record<string, Obj | null | undefined>
  columnData?: Record<string, Obj | null | undefined>
  mergeData?: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number; [key: string]: unknown }>
  rowCount?: number
  columnCount?: number
  [key: string]: unknown
}

export interface MergeResource {
  id?: string
  name: string
  data: string
}

export interface MergeWorkbook {
  id?: string
  name?: string
  sheetOrder?: string[]
  sheets?: Record<string, MergeSheet | undefined>
  styles?: Record<string, Obj | null | undefined>
  resources?: MergeResource[]
  [key: string]: unknown
}

export type Resolution = { pick: 'ours' } | { pick: 'theirs' } | { pick: 'edit'; text: string }

export type ConflictKind = 'cell' | 'row' | 'column' | 'row-format' | 'column-format' | 'sheet' | 'sheet-name' | 'sheet-setting' | 'entry' | 'resource'

export interface Conflict {
  /** Stable for the same three inputs: the key in `resolutions`. */
  id: string
  kind: ConflictKind
  /** Sheet name in the merged workbook ('' for workbook-level items). */
  sheet: string
  /** Cell address (A1) or row/column label in the merged workbook. */
  address?: string
  /** What it is, for the list ("Cell C1", "Sheet name", "Defined name "Rate""). */
  label: string
  /** Plain text for each side (never HTML). */
  base: string
  ours: string
  theirs: string
  /** Cells: "Edit value" is offered. */
  editable: boolean
}

export interface MergeChange {
  sheet: string
  address?: string
  /** Plain text. */
  text: string
}

export interface MergeResult {
  merged: MergeWorkbook
  /** Changes taken from theirs. */
  changes: MergeChange[]
  conflicts: Conflict[]
  /** Conflicts without a resolution (they keep ours in `merged`). */
  unresolved: number
  /** Fallbacks and other things worth saying (plain text). */
  notes: string[]
}

export interface MergeOptions {
  resolutions?: Record<string, Resolution>
  /** Name of the branch being merged (for renamed duplicate sheets). */
  theirsLabel?: string
}

type Side = 'base' | 'ours' | 'theirs'
const SIDES: Side[] = ['base', 'ours', 'theirs']

// ------------------------------------------------------------------ three-way choice

type Pick3 = 'same' | 'ours' | 'theirs' | 'conflict'

/** Which side's value wins for one thing, given equality keys ('' = absent). */
function pick3(b: string, o: string, t: string): Pick3 {
  if (o === t) return 'same'
  if (o === b) return 'theirs'
  if (t === b) return 'ours'
  return 'conflict'
}

// ------------------------------------------------------------------ cells

interface CellInfo {
  cell: MergeCell
  /** Value + formula relative to its own position: equal for an unchanged cell that moved. */
  rel: string
}

interface Grid {
  sheet: MergeSheet
  styles: Record<string, Obj | null | undefined>
  cells: Map<number, Map<number, CellInfo>>
  notes: Map<string, Obj>
  rows: number
  columns: number
}

const isObj = (value: unknown): value is Obj => typeof value === 'object' && value !== null && !Array.isArray(value)
const CONTENT_FIELDS = new Set(['v', 't', 'f', 'si', 'p', 'custom'])

function styleOf(styles: Record<string, Obj | null | undefined>, cell: MergeCell | undefined): Obj | null {
  const s = cell?.s
  if (!s) return null
  if (typeof s === 'string') return styles[s] ?? null
  return isObj(s) ? s : null
}

function plainValue(cell: MergeCell): unknown {
  const text = cell.p?.body?.dataStream
  if (typeof text === 'string' && text.length) return text.replace(/\r?\n$/, '').replace(/\r$/, '')
  if (cell.v === undefined || cell.v === null || cell.v === '') return null
  if (cell.t === 3) return cell.v === 1 || cell.v === true || cell.v === 'TRUE' || cell.v === '1'
  return cell.v
}

const hasFormula = (cell: MergeCell | undefined) => !!cell && ((typeof cell.f === 'string' && cell.f.startsWith('=')) || !!cell.si)

function isEmptyCell(cell: MergeCell | undefined | null, styles: Record<string, Obj | null | undefined>): boolean {
  if (!cell) return true
  return plainValue(cell) === null && !hasFormula(cell) && !styleOf(styles, cell) && !cell.custom
}

/** The content (value, formula, rich text) as a comparable key; formulas by formula only. */
function contentKey(cell: MergeCell | undefined, formula: (f: string) => string): string {
  if (!cell) return ''
  if (hasFormula(cell)) return stable({ f: typeof cell.f === 'string' && cell.f ? formula(cell.f) : null, si: cell.f ? null : cell.si ?? null })
  const value = plainValue(cell)
  const runs = cell.p?.body?.textRuns
  if (value === null && !cell.custom) return ''
  return stable({ v: value, r: runs ?? null, c: cell.custom ?? null })
}

function readGrid(workbook: MergeWorkbook | null, sheetId: string | undefined, notes: Map<string, Obj> | undefined): Grid | null {
  const sheet = sheetId ? workbook?.sheets?.[sheetId] : undefined
  if (!sheet) return null
  const styles = workbook?.styles ?? {}
  const cells = new Map<number, Map<number, CellInfo>>()
  let rows = 0
  let columns = 0
  for (const [r, line] of Object.entries(sheet.cellData ?? {})) {
    if (!line) continue
    const row = Number(r)
    if (!Number.isInteger(row) || row < 0) continue
    for (const [c, cell] of Object.entries(line)) {
      const column = Number(c)
      if (!cell || !Number.isInteger(column) || column < 0 || isEmptyCell(cell, styles)) continue
      const rel = stable({ c: contentKey(cell, (f) => relativeFormula(f, row, column)), s: styleOf(styles, cell), n: noteKey(notes?.get(`${row},${column}`)) })
      let map = cells.get(row)
      if (!map) cells.set(row, (map = new Map()))
      map.set(column, { cell, rel })
      rows = Math.max(rows, row + 1)
      columns = Math.max(columns, column + 1)
    }
  }
  for (const key of notes?.keys() ?? []) {
    const [row, column] = key.split(',').map(Number)
    rows = Math.max(rows, row + 1)
    columns = Math.max(columns, column + 1)
  }
  for (const [r, data] of Object.entries(sheet.rowData ?? {})) if (data && Object.keys(data).length && Number(r) >= 0) rows = Math.max(rows, Number(r) + 1)
  for (const [c, data] of Object.entries(sheet.columnData ?? {})) if (data && Object.keys(data).length && Number(c) >= 0) columns = Math.max(columns, Number(c) + 1)
  return { sheet, styles, cells, notes: notes ?? new Map(), rows, columns }
}

function noteKey(note: Obj | undefined): string {
  if (!note) return ''
  const { id: _id, row: _row, col: _col, ...rest } = note
  void _id
  void _row
  void _col
  return stable(rest)
}

const cellAt = (grid: Grid | null, row: number, column: number) => (grid && row >= 0 && column >= 0 ? grid.cells.get(row)?.get(column) : undefined)

// ------------------------------------------------------------------ alignment

interface SideAlignment {
  /** Base index → side index, or -1 (deleted on that side). */
  map: Int32Array
  /** Side indices inserted before each base index (index nb = at the end). */
  insertedBefore: number[][]
}

interface AxisPair {
  rows: AxisAlignment
  columns: AxisAlignment
  ambiguous: boolean
}

const rowProps = (grid: Grid, index: number, axis: 'row' | 'column') => {
  const data = (axis === 'row' ? grid.sheet.rowData : grid.sheet.columnData)?.[index]
  return data && Object.keys(data).length ? stable(data) : ''
}

function lineSignatures(grid: Grid, count: number, axis: 'row' | 'column', interner: Interner, slots: Map<number, number> | null): Int32Array {
  const parts: string[][] = Array.from({ length: count }, () => [])
  for (const [row, line] of grid.cells) {
    for (const [column, info] of line) {
      const [index, other] = axis === 'row' ? [row, column] : [column, row]
      if (index >= count) continue
      const slot = slots ? slots.get(other) : other
      if (slot === undefined) continue
      parts[index].push(`${slot}\u0004${info.rel}`)
    }
  }
  const out = new Int32Array(count)
  for (let i = 0; i < count; i++) {
    const props = rowProps(grid, i, axis)
    if (!parts[i].length && !props) continue
    parts[i].sort()
    out[i] = interner.id(`${parts[i].join('\u0005')}\u0006${props}`) + 1
  }
  return out
}

function lineCells(grid: Grid, index: number, axis: 'row' | 'column', slots: Map<number, number> | null): Map<number, string> {
  const out = new Map<number, string>()
  if (axis === 'row') {
    for (const [column, info] of grid.cells.get(index) ?? []) {
      const slot = slots ? slots.get(column) : column
      if (slot !== undefined) out.set(slot, info.rel)
    }
  } else {
    for (const [row, line] of grid.cells) {
      const info = line.get(index)
      const slot = slots ? slots.get(row) : row
      if (info && slot !== undefined) out.set(slot, info.rel)
    }
  }
  return out
}

function slotMaps(pairs: Array<[number, number]>): [Map<number, number>, Map<number, number>] {
  const a = new Map<number, number>()
  const b = new Map<number, number>()
  pairs.forEach(([i, j], k) => {
    a.set(i, k)
    b.set(j, k)
  })
  return [a, b]
}

function alignOne(base: Grid, side: Grid, axis: 'row' | 'column', otherPairs: Array<[number, number]> | null): { alignment: AxisAlignment; ambiguous: boolean } {
  const nb = axis === 'row' ? base.rows : base.columns
  const ns = axis === 'row' ? side.rows : side.columns
  const interner = new Interner()
  const [slotA, slotB] = otherPairs ? slotMaps(otherPairs) : [null, null]
  const a = lineSignatures(base, nb, axis, interner, slotA)
  const b = lineSignatures(side, ns, axis, interner, slotB)
  const cache = new Map<string, Map<number, string>>()
  const cellsOf = (grid: Grid, which: string, index: number, slots: Map<number, number> | null) => {
    const key = `${which}${index}`
    let found = cache.get(key)
    if (!found) cache.set(key, (found = lineCells(grid, index, axis, slots)))
    return found
  }
  const similarity = (i: number, j: number) => {
    const x = cellsOf(base, 'a', i, slotA)
    const y = cellsOf(side, 'b', j, slotB)
    let same = 0
    for (const [slot, key] of x) if (y.get(slot) === key) same++
    return same
  }
  const matches = matchSequences(a, b)
  const alignment = pairGaps(nb, ns, matches, similarity)
  // A gap between exact matches with lines left unpaired on both sides while its two sides
  // differ in length: which lines were edited and which inserted is a guess. Such a gap is
  // compared line by line by position instead.
  const bad: Array<[number, number, number, number]> = []
  let i0 = 0
  let j0 = 0
  for (const [mi, mj] of [...matches, [nb, ns] as [number, number]]) {
    const n = mi - i0
    const m = mj - j0
    if (n > 0 && m > 0 && n !== m) {
      const paired = alignment.pairs.filter(([i]) => i >= i0 && i < mi).length
      if (paired < Math.min(n, m)) bad.push([i0, mi, j0, mj])
    }
    i0 = mi + 1
    j0 = mj + 1
  }
  if (!bad.length) return { alignment, ambiguous: false }
  const inBad = (index: number, side: 0 | 1) => bad.some((g) => index >= g[side * 2] && index < g[side * 2 + 1])
  const pairs = alignment.pairs.filter(([i]) => !inBad(i, 0))
  const deleted = alignment.deleted.filter((i) => !inBad(i, 0))
  const inserted = alignment.inserted.filter((j) => !inBad(j, 1))
  for (const [ga, gb, ha, hb] of bad) {
    const shared = Math.min(gb - ga, hb - ha)
    for (let k = 0; k < shared; k++) pairs.push([ga + k, ha + k])
    for (let k = ga + shared; k < gb; k++) deleted.push(k)
    for (let k = ha + shared; k < hb; k++) inserted.push(k)
  }
  pairs.sort((x, y) => x[0] - y[0])
  deleted.sort((x, y) => x - y)
  inserted.sort((x, y) => x - y)
  return { alignment: { pairs, deleted, inserted }, ambiguous: true }
}

function identity(nb: number, ns: number): AxisAlignment {
  const pairs: Array<[number, number]> = []
  for (let i = 0; i < Math.min(nb, ns); i++) pairs.push([i, i])
  const deleted: number[] = []
  const inserted: number[] = []
  for (let i = ns; i < nb; i++) deleted.push(i)
  for (let j = nb; j < ns; j++) inserted.push(j)
  return { pairs, deleted, inserted }
}

/** Rows and columns of one side against base: rows first, then columns over the row pairs, then rows again over the column pairs when columns moved. */
function alignSide(base: Grid, side: Grid): AxisPair {
  let rows = alignOne(base, side, 'row', null)
  const columns = alignOne(base, side, 'column', rows.alignment.pairs)
  if (columns.alignment.inserted.length || columns.alignment.deleted.length) rows = alignOne(base, side, 'row', columns.alignment.pairs)
  return { rows: rows.alignment, columns: columns.alignment, ambiguous: rows.ambiguous || columns.ambiguous }
}

function toSideAlignment(alignment: AxisAlignment, nb: number, ns: number): SideAlignment {
  const map = new Int32Array(nb).fill(-1)
  const sideToBase = new Int32Array(ns).fill(-1)
  for (const [i, j] of alignment.pairs) {
    map[i] = j
    sideToBase[j] = i
  }
  const insertedBefore: number[][] = Array.from({ length: nb + 1 }, () => [])
  let next = nb
  for (let j = ns - 1; j >= 0; j--) {
    if (sideToBase[j] >= 0) next = sideToBase[j]
    else insertedBefore[next].unshift(j)
  }
  return { map, insertedBefore }
}

// ------------------------------------------------------------------ merged axes

interface Entry {
  /** Stable key for conflict ids: b<i>, o<j> or t<j>. */
  key: string
  b: number
  o: number
  t: number
  keep: boolean
  /** Where each side's content for this line comes from when only one side is used. */
  only?: 'ours' | 'theirs'
}

// ------------------------------------------------------------------ the merge

class Merger {
  readonly conflicts: Conflict[] = []
  readonly changes: MergeChange[] = []
  readonly notes: string[] = []
  private readonly resolutions: Record<string, Resolution>
  private readonly styleIds = new Map<string, string>()
  readonly styles: Record<string, Obj> = {}
  private styleCounter = 0

  constructor(readonly input: Record<Side, MergeWorkbook>, private readonly options: MergeOptions) {
    this.resolutions = options.resolutions ?? {}
    for (const [id, style] of Object.entries(input.ours.styles ?? {})) {
      if (!style) continue
      this.styles[id] = style
      if (!this.styleIds.has(stable(style))) this.styleIds.set(stable(style), id)
    }
  }

  /** The id of a style in the merged workbook (ours' id when ours has the same style). */
  styleId(style: Obj | null): string | undefined {
    if (!style || !Object.keys(style).length) return undefined
    const key = stable(style)
    let id = this.styleIds.get(key)
    if (!id) {
      do id = `mg${(this.styleCounter++).toString(36)}`
      while (this.styles[id])
      this.styles[id] = style
      this.styleIds.set(key, id)
    }
    return id
  }

  /** Records a conflict; returns the side to use ('ours' unless resolved), or an edit. */
  conflict(conflict: Omit<Conflict, 'editable'> & { editable?: boolean }): Resolution {
    this.conflicts.push({ editable: false, ...conflict })
    const resolution = this.resolutions[conflict.id]
    if (!resolution) return { pick: 'ours' }
    if (resolution.pick === 'edit' && !conflict.editable) return { pick: 'ours' }
    return resolution
  }

  change(sheet: string, text: string, address?: string): void {
    this.changes.push({ sheet, text, ...(address ? { address } : {}) })
  }

  resolved(id: string): boolean {
    return !!this.resolutions[id]
  }
}

interface SheetPlan {
  key: string
  ids: Record<Side, string | undefined>
  /** Whether the merged workbook has it, and from where. */
  mode: 'both' | 'ours' | 'theirs' | 'none'
  name: string
  grids: Record<Side, Grid | null>
  rows: Entry[]
  columns: Entry[]
  /** Side index → merged index, per axis. */
  toMerged: Record<'ours' | 'theirs', { rows: Int32Array; columns: Int32Array }>
  changes: Record<Side, InsertRemove[]>
}

function notesBySheet(workbook: MergeWorkbook): Map<string, Map<string, Obj>> {
  const out = new Map<string, Map<string, Obj>>()
  const raw = workbook.resources?.find((r) => r?.name === 'SHEET_NOTE_PLUGIN')?.data
  if (!raw) return out
  let value: unknown
  try {
    value = JSON.parse(raw)
  } catch {
    return out
  }
  if (!isObj(value)) return out
  for (const [sheet, rows] of Object.entries(value)) {
    if (!isObj(rows)) continue
    const map = new Map<string, Obj>()
    for (const [r, columns] of Object.entries(rows)) {
      if (!isObj(columns)) continue
      for (const [c, note] of Object.entries(columns)) if (isObj(note) && Number(r) >= 0 && Number(c) >= 0) map.set(`${Number(r)},${Number(c)}`, note)
    }
    out.set(sheet, map)
  }
  return out
}

function sheetEqual(a: MergeSheet | undefined, b: MergeSheet | undefined, stylesA: MergeWorkbook['styles'], stylesB: MergeWorkbook['styles']): boolean {
  if (!a || !b) return a === b
  const normalise = (sheet: MergeSheet, styles: MergeWorkbook['styles']) => {
    const cells: Obj = {}
    for (const [r, line] of Object.entries(sheet.cellData ?? {})) {
      for (const [c, cell] of Object.entries(line ?? {})) {
        if (!cell || isEmptyCell(cell, styles ?? {})) continue
        cells[`${r},${c}`] = { c: contentKey(cell, (f) => f), s: styleOf(styles ?? {}, cell) }
      }
    }
    const { cellData: _cells, ...rest } = sheet
    void _cells
    return stable({ ...rest, cells })
  }
  return normalise(a, stylesA) === normalise(b, stylesB)
}

const describeValue = (value: unknown) => (value === null || value === undefined || value === '' ? '(empty)' : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value))

/** A cell's content as plain text: its formula, else its value. */
function describeContent(cell: MergeCell | undefined, formula: (f: string) => string): string {
  if (!cell) return '(empty)'
  if (typeof cell.f === 'string' && cell.f.startsWith('=')) return formula(cell.f)
  if (cell.si) return '(shared formula)'
  return describeValue(plainValue(cell))
}

/** A style in a few words ("bold, fill #FFFF00, format 0.00"). */
export function describeStyle(style: Obj | null): string {
  if (!style || !Object.keys(style).length) return 'no formatting'
  const parts: string[] = []
  if (style.bl) parts.push('bold')
  if (style.it) parts.push('italic')
  if (isObj(style.ul) && style.ul.s) parts.push('underline')
  if (isObj(style.st) && style.st.s) parts.push('strikethrough')
  if (typeof style.ff === 'string') parts.push(`font ${style.ff}`)
  if (typeof style.fs === 'number') parts.push(`size ${style.fs}`)
  if (isObj(style.cl) && typeof style.cl.rgb === 'string') parts.push(`colour ${style.cl.rgb}`)
  if (isObj(style.bg) && typeof style.bg.rgb === 'string') parts.push(`fill ${style.bg.rgb}`)
  if (isObj(style.n) && typeof style.n.pattern === 'string') parts.push(`format ${style.n.pattern}`)
  if (style.bd) parts.push('borders')
  if (style.ht || style.vt) parts.push('alignment')
  if (style.tb) parts.push('wrap')
  return parts.length ? parts.join(', ') : 'custom formatting'
}

const summarise = (value: unknown) => {
  if (value === undefined) return '(none)'
  const text = typeof value === 'string' ? value : stable(value)
  return text.length > 240 ? `${text.slice(0, 240)}…` : text
}

/** A typed value (Edit value) as cell content. */
export function cellFromText(text: string): MergeCell {
  const trimmed = text.trim()
  if (trimmed.startsWith('=') && trimmed.length > 1) return { f: trimmed }
  if (!trimmed) return {}
  if (/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(trimmed)) return { v: Number(trimmed), t: 2 }
  if (/^(true|false)$/i.test(trimmed)) return { v: /^true$/i.test(trimmed) ? 1 : 0, t: 3 }
  return { v: text, t: 1 }
}

function matchSheets(input: Record<Side, MergeWorkbook>): Array<{ key: string; ids: Record<Side, string | undefined> }> {
  const order = (workbook: MergeWorkbook) => {
    const ids = (workbook.sheetOrder ?? []).filter((id) => workbook.sheets?.[id])
    for (const id of Object.keys(workbook.sheets ?? {})) if (!ids.includes(id) && workbook.sheets?.[id]) ids.push(id)
    return ids
  }
  const lists: Record<Side, string[]> = { base: order(input.base), ours: order(input.ours), theirs: order(input.theirs) }
  const nameOf = (side: Side, id: string) => (input[side].sheets?.[id]?.name ?? '').toLowerCase()
  const groups: Array<{ key: string; ids: Record<Side, string | undefined> }> = []
  const used: Record<Side, Set<string>> = { base: new Set(), ours: new Set(), theirs: new Set() }
  const all = [...new Set([...lists.base, ...lists.ours, ...lists.theirs])]
  // By id.
  for (const id of all) {
    const ids = { base: lists.base.includes(id) ? id : undefined, ours: lists.ours.includes(id) ? id : undefined, theirs: lists.theirs.includes(id) ? id : undefined }
    for (const side of SIDES) if (ids[side]) used[side].add(id)
    groups.push({ key: id, ids })
  }
  // Then by name: a base sheet missing on a side whose own new sheet has the same name.
  for (const group of groups) {
    if (!group.ids.base) continue
    for (const side of ['ours', 'theirs'] as const) {
      if (group.ids[side]) continue
      const name = nameOf('base', group.ids.base)
      const candidate = groups.find((g) => g !== group && !g.ids.base && g.ids[side] && !g.ids[side === 'ours' ? 'theirs' : 'ours'] && nameOf(side, g.ids[side]!) === name)
      if (!candidate) continue
      group.ids[side] = candidate.ids[side]
      candidate.ids[side] = undefined
    }
  }
  return groups.filter((g) => g.ids.base || g.ids.ours || g.ids.theirs)
}

/** Merges three workbook snapshots (see the top of this file). */
export function mergeWorkbooks(base: MergeWorkbook, ours: MergeWorkbook, theirs: MergeWorkbook, options: MergeOptions = {}): MergeResult {
  const input: Record<Side, MergeWorkbook> = { base, ours, theirs }
  const m = new Merger(input, options)
  const notes: Record<Side, Map<string, Map<string, Obj>>> = { base: notesBySheet(base), ours: notesBySheet(ours), theirs: notesBySheet(theirs) }

  // 1. Which sheets the merged workbook has, and their names.
  const plans: SheetPlan[] = []
  for (const group of matchSheets(input)) {
    const sheets = { base: group.ids.base ? base.sheets?.[group.ids.base] : undefined, ours: group.ids.ours ? ours.sheets?.[group.ids.ours] : undefined, theirs: group.ids.theirs ? theirs.sheets?.[group.ids.theirs] : undefined }
    const label = sheets.ours?.name ?? sheets.theirs?.name ?? sheets.base?.name ?? group.key
    let mode: SheetPlan['mode']
    if (sheets.ours && sheets.theirs) mode = 'both'
    else if (sheets.ours) {
      if (!sheets.base) mode = 'ours'
      else if (sheetEqual(sheets.base, sheets.ours, base.styles, ours.styles)) {
        mode = 'none'
        m.change(label, `Sheet "${label}" deleted`)
      } else {
        const choice = m.conflict({ id: `sheet:${group.key}`, kind: 'sheet', sheet: label, label: `Sheet "${label}"`, base: 'present', ours: 'edited', theirs: 'deleted' })
        mode = choice.pick === 'theirs' ? 'none' : 'ours'
      }
    } else if (sheets.theirs) {
      if (!sheets.base) {
        mode = 'theirs'
        m.change(sheets.theirs.name ?? label, `Sheet "${sheets.theirs.name ?? label}" added`)
      } else if (sheetEqual(sheets.base, sheets.theirs, base.styles, theirs.styles)) mode = 'none'
      else {
        const choice = m.conflict({ id: `sheet:${group.key}`, kind: 'sheet', sheet: label, label: `Sheet "${label}"`, base: 'present', ours: 'deleted', theirs: 'edited' })
        mode = choice.pick === 'theirs' ? 'theirs' : 'none'
      }
    } else mode = 'none'
    if (mode === 'none') continue
    const grids = {
      base: readGrid(base, group.ids.base, group.ids.base ? notes.base.get(group.ids.base) : undefined),
      ours: readGrid(ours, group.ids.ours, group.ids.ours ? notes.ours.get(group.ids.ours) : undefined),
      theirs: readGrid(theirs, group.ids.theirs, group.ids.theirs ? notes.theirs.get(group.ids.theirs) : undefined),
    }
    // Names.
    let name: string
    if (mode === 'both') {
      const names = { b: sheets.base?.name ?? '', o: sheets.ours?.name ?? '', t: sheets.theirs?.name ?? '' }
      const which = pick3(names.b, names.o, names.t)
      if (which === 'conflict') {
        const choice = m.conflict({ id: `sheet-name:${group.key}`, kind: 'sheet-name', sheet: names.o, label: 'Sheet name', base: names.b || '(new sheet)', ours: names.o, theirs: names.t, editable: true })
        name = choice.pick === 'theirs' ? names.t : choice.pick === 'edit' ? choice.text.trim() || names.o : names.o
      } else if (which === 'theirs') {
        name = names.t
        m.change(names.t, `Sheet "${names.o}" renamed to "${names.t}"`)
      } else name = names.o
    } else name = (mode === 'ours' ? sheets.ours?.name : sheets.theirs?.name) ?? group.key
    plans.push({
      key: group.key,
      ids: group.ids,
      mode,
      name,
      grids,
      rows: [],
      columns: [],
      toMerged: { ours: { rows: new Int32Array(0), columns: new Int32Array(0) }, theirs: { rows: new Int32Array(0), columns: new Int32Array(0) } },
      changes: { base: [], ours: [], theirs: [] },
    })
  }

  // Unique names: a sheet only theirs has keeps its name unless ours uses it.
  const taken = new Set<string>()
  for (const plan of [...plans].sort((a, b) => (a.mode === 'theirs' ? 1 : 0) - (b.mode === 'theirs' ? 1 : 0))) {
    let name = plan.name || 'Sheet'
    if (taken.has(name.toLowerCase())) {
      const label = options.theirsLabel ? ` (${options.theirsLabel})` : ' (2)'
      let candidate = `${name.slice(0, 31 - label.length)}${label}`
      for (let n = 2; taken.has(candidate.toLowerCase()); n++) candidate = `${name.slice(0, 26)} (${n})`
      m.notes.push(`Both sides have a sheet named "${name}"; the branch's sheet is named "${candidate}".`)
      name = candidate
    }
    taken.add(name.toLowerCase())
    plan.name = name
  }

  // 2. Rows and columns of each sheet: aligned, combined, deletions decided.
  for (const plan of plans) planAxes(m, plan)

  // 3. Each side's structural changes to reach the merged sheets (for moving formula references).
  for (const plan of plans) {
    for (const side of SIDES) {
      const has = (entry: Entry) => (side === 'base' ? entry.b : side === 'ours' ? entry.o : entry.t) >= 0
      if (side !== 'base' && plan.mode !== 'both' && plan.mode !== side) continue
      if (side === 'base' && plan.mode !== 'both') continue
      plan.changes[side] = [
        ...axisChanges(plan.rows.map((e) => ({ inSide: has(e), inMerged: e.keep })), 'row', plan.key),
        ...axisChanges(plan.columns.map((e) => ({ inSide: has(e), inMerged: e.keep })), 'column', plan.key),
      ]
    }
  }
  const changesFor = (side: Side) => plans.flatMap((plan) => plan.changes[side])
  const contexts = {} as Record<Side, { changes: InsertRemove[]; sheets: RefTextContext['sheets']; rename: Map<string, string> }>
  for (const side of SIDES) {
    const sheets: RefTextContext['sheets'] = []
    const rename = new Map<string, string>()
    for (const plan of plans) {
      const id = plan.ids[side]
      const sideName = id ? input[side].sheets?.[id]?.name : undefined
      if (!sideName) continue
      sheets.push({ id: plan.key, name: sideName })
      if (sideName !== plan.name) rename.set(sideName.toLowerCase(), plan.name)
    }
    contexts[side] = { changes: changesFor(side), sheets, rename }
  }
  const formulaIn = (side: Side, sheetKey: string) => (formula: string) => {
    const context = contexts[side]
    if (!context.changes.length && !context.rename.size) return formula
    return shiftFormula(formula, context.changes, { homeSheetId: sheetKey, sheets: context.sheets }, context.rename.size ? (name) => context.rename.get(name.toLowerCase()) ?? null : undefined)
  }

  // 4. Cells, row/column properties, merged cells and sheet settings.
  const sheetsOut: Record<string, MergeSheet> = {}
  const notesOut: Obj = {}
  for (const plan of plans) {
    const { sheet, notes: sheetNotes } = mergeSheet(m, plan, formulaIn)
    sheetsOut[plan.key] = sheet
    if (Object.keys(sheetNotes).length) notesOut[plan.key] = sheetNotes
  }

  // 5. Sheet order.
  const present = new Set(plans.map((p) => p.key))
  const keyOf = (side: Side, id: string) => plans.find((p) => p.ids[side] === id)?.key
  const orderOf = (side: Side) => (input[side].sheetOrder ?? []).map((id) => keyOf(side, id)).filter((key): key is string => !!key && present.has(key))
  const baseOrder = orderOf('base')
  const oursOrder = orderOf('ours')
  const theirsOrder = orderOf('theirs')
  const common = (list: string[], other: string[]) => list.filter((key) => other.includes(key))
  const oursMoved = stable(common(oursOrder, baseOrder)) !== stable(common(baseOrder, oursOrder))
  const theirsMoved = stable(common(theirsOrder, baseOrder)) !== stable(common(baseOrder, theirsOrder))
  let primary = oursOrder
  let secondary = theirsOrder
  if (theirsMoved && !oursMoved) {
    primary = theirsOrder
    secondary = oursOrder
    m.change('', 'Sheets reordered')
  } else if (theirsMoved && oursMoved && stable(common(oursOrder, theirsOrder)) !== stable(common(theirsOrder, oursOrder))) {
    m.notes.push('Both sides reordered the sheets; the order of the line being merged into was kept.')
  }
  const order = [...primary]
  for (const [index, key] of secondary.entries()) {
    if (order.includes(key)) continue
    const before = secondary.slice(0, index).reverse().find((k) => order.includes(k))
    order.splice(before ? order.indexOf(before) + 1 : 0, 0, key)
  }
  for (const key of present) if (!order.includes(key)) order.push(key)

  // 6. Plugin resources.
  const resources = mergeResources(m, input, present, notesOut)

  const merged: MergeWorkbook = { ...ours, sheetOrder: order, sheets: sheetsOut, styles: m.styles, resources }
  const unresolved = m.conflicts.filter((c) => !m.resolved(c.id)).length
  return { merged, changes: m.changes, conflicts: m.conflicts, unresolved, notes: m.notes }
}

function planAxes(m: Merger, plan: SheetPlan): void {
  const { grids } = plan
  if (plan.mode !== 'both') {
    const side = plan.mode === 'ours' ? 'ours' : 'theirs'
    const grid = grids[side]!
    const line = (index: number): Entry => ({ key: `${side[0]}${index}`, b: -1, o: side === 'ours' ? index : -1, t: side === 'theirs' ? index : -1, keep: true, only: side })
    plan.rows = Array.from({ length: grid.rows }, (_, i) => line(i))
    plan.columns = Array.from({ length: grid.columns }, (_, i) => line(i))
  } else {
    const baseGrid = grids.base ?? emptyGrid()
    if (!grids.base) m.notes.push(`Sheet "${plan.name}" was added on both sides; its cells were compared by position.`)
    const ours = grids.base ? alignSide(baseGrid, grids.ours!) : { rows: identity(0, grids.ours!.rows), columns: identity(0, grids.ours!.columns), ambiguous: false }
    const theirs = grids.base ? alignSide(baseGrid, grids.theirs!) : { rows: identity(0, grids.theirs!.rows), columns: identity(0, grids.theirs!.columns), ambiguous: false }
    if (ours.ambiguous || theirs.ambiguous) m.notes.push(`Rows or columns on sheet "${plan.name}" could not be lined up reliably${ours.ambiguous && theirs.ambiguous ? '' : ours.ambiguous ? ' on the line being merged into' : ' on the branch'}; where unsure, cells were compared by position.`)
    const sides = {
      rows: { ours: toSideAlignment(ours.rows, baseGrid.rows, grids.ours!.rows), theirs: toSideAlignment(theirs.rows, baseGrid.rows, grids.theirs!.rows) },
      columns: { ours: toSideAlignment(ours.columns, baseGrid.columns, grids.ours!.columns), theirs: toSideAlignment(theirs.columns, baseGrid.columns, grids.theirs!.columns) },
    }
    if (!grids.base) {
      // Both added: pair by position.
      const pairUp = (nO: number, nT: number) => Array.from({ length: Math.max(nO, nT) }, (_, i): Entry => ({ key: `p${i}`, b: -1, o: i < nO ? i : -1, t: i < nT ? i : -1, keep: true }))
      plan.rows = pairUp(grids.ours!.rows, grids.theirs!.rows)
      plan.columns = pairUp(grids.ours!.columns, grids.theirs!.columns)
    } else {
      plan.rows = combine(m, plan, 'row', baseGrid.rows, sides.rows.ours, sides.rows.theirs, sides.columns)
      plan.columns = combine(m, plan, 'column', baseGrid.columns, sides.columns.ours, sides.columns.theirs, sides.rows)
    }
  }
  for (const side of ['ours', 'theirs'] as const) {
    const grid = grids[side]
    const index = (entries: Entry[], count: number) => {
      const map = new Int32Array(count).fill(-1)
      let at = 0
      for (const entry of entries) {
        const i = side === 'ours' ? entry.o : entry.t
        if (entry.keep) {
          if (i >= 0 && i < count) map[i] = at
          at++
        }
      }
      return map
    }
    plan.toMerged[side] = { rows: index(plan.rows, grid?.rows ?? 0), columns: index(plan.columns, grid?.columns ?? 0) }
  }
}

function emptyGrid(): Grid {
  return { sheet: {}, styles: {}, cells: new Map(), notes: new Map(), rows: 0, columns: 0 }
}

const axisLabel = (axis: 'row' | 'column', index: number) => (axis === 'row' ? `Row ${index + 1}` : `Column ${columnName(index)}`)

/** diff3 over one axis: base lines with each side's insertions, deletions decided. */
function combine(m: Merger, plan: SheetPlan, axis: 'row' | 'column', nb: number, ours: SideAlignment, theirs: SideAlignment, across: { ours: SideAlignment; theirs: SideAlignment }): Entry[] {
  const { grids } = plan
  const entries: Entry[] = []
  /** Whether a side's line equals another grid's line (cells mapped through the other axis). */
  const lineEqual = (a: Grid, ai: number, aCross: (i: number) => number, b: Grid, bi: number, bCross: (i: number) => number, crossCount: number): boolean => {
    if (rowProps(a, ai, axis) !== rowProps(b, bi, axis)) return false
    const read = (grid: Grid, index: number, cross: number) => (axis === 'row' ? cellAt(grid, index, cross) : cellAt(grid, cross, index))?.rel ?? ''
    for (let k = 0; k < crossCount; k++) {
      const x = aCross(k)
      const y = bCross(k)
      if (x < 0 && y < 0) continue
      if ((x < 0 ? '' : read(a, ai, x)) !== (y < 0 ? '' : read(b, bi, y))) return false
    }
    return true
  }
  const baseGrid = grids.base!
  const crossBase = axis === 'row' ? baseGrid.columns : baseGrid.rows
  const crossOf = (side: 'ours' | 'theirs') => (k: number) => across[side].map[k] ?? -1
  // Lines on the cross axis that a side inserted count as differences too.
  const extraCross = (side: 'ours' | 'theirs', index: number) => {
    const grid = grids[side]!
    for (const list of across[side].insertedBefore) for (const j of list) if ((axis === 'row' ? cellAt(grid, index, j) : cellAt(grid, j, index))) return true
    return false
  }
  const unchanged = (side: 'ours' | 'theirs', baseIndex: number, sideIndex: number) =>
    lineEqual(baseGrid, baseIndex, (k) => k, grids[side]!, sideIndex, crossOf(side), crossBase) && !extraCross(side, sideIndex)

  const sameInserted = (o: number[], t: number[]) => {
    if (o.length !== t.length) return false
    return o.every((oi, k) => {
      const crossO = Math.max(axis === 'row' ? grids.ours!.columns : grids.ours!.rows, axis === 'row' ? grids.theirs!.columns : grids.theirs!.rows)
      return lineEqual(grids.ours!, oi, (x) => x, grids.theirs!, t[k], (x) => x, crossO)
    })
  }

  for (let i = 0; i <= nb; i++) {
    const io = ours.insertedBefore[i]
    const it = theirs.insertedBefore[i]
    if (i === nb && (io.length || it.length)) {
      // Lines added after everything base had: the same lines on both sides, by position.
      for (let k = 0; k < Math.max(io.length, it.length); k++) entries.push({ key: `e${k}`, b: -1, o: io[k] ?? -1, t: it[k] ?? -1, keep: true })
      break
    }
    if (io.length && it.length && sameInserted(io, it)) {
      io.forEach((oi, k) => entries.push({ key: `o${oi}`, b: -1, o: oi, t: it[k], keep: true }))
    } else {
      if (io.length && it.length) m.notes.push(`Both sides inserted ${axis === 'row' ? 'rows' : 'columns'} at the same place on sheet "${plan.name}"; both were kept (the branch's after).`)
      for (const oi of io) entries.push({ key: `o${oi}`, b: -1, o: oi, t: -1, keep: true, only: 'ours' })
      for (const ti of it) {
        entries.push({ key: `t${ti}`, b: -1, o: -1, t: ti, keep: true, only: 'theirs' })
        m.change(plan.name, `${axis === 'row' ? 'Row' : 'Column'} inserted`, axisLabel(axis, ti))
      }
    }
    if (i === nb) break
    const o = ours.map[i]
    const t = theirs.map[i]
    const entry: Entry = { key: `b${i}`, b: i, o, t, keep: true }
    if (o < 0 && t < 0) entry.keep = false
    else if (o < 0) {
      if (unchanged('theirs', i, t)) entry.keep = false
      else {
        const choice = m.conflict({ id: `${axis}:${plan.key}:b${i}`, kind: axis, sheet: plan.name, address: axisLabel(axis, i), label: `${axisLabel(axis, i)} (as in the common version)`, base: 'present', ours: 'deleted', theirs: 'edited' })
        entry.keep = choice.pick === 'theirs'
        entry.only = 'theirs'
      }
    } else if (t < 0) {
      if (unchanged('ours', i, o)) {
        entry.keep = false
        m.change(plan.name, `${axis === 'row' ? 'Row' : 'Column'} deleted`, axisLabel(axis, i))
      } else {
        const choice = m.conflict({ id: `${axis}:${plan.key}:b${i}`, kind: axis, sheet: plan.name, address: axisLabel(axis, i), label: `${axisLabel(axis, i)} (as in the common version)`, base: 'present', ours: 'edited', theirs: 'deleted' })
        entry.keep = choice.pick !== 'theirs'
        entry.only = 'ours'
      }
    }
    entries.push(entry)
  }
  return entries
}

function mergeSheet(m: Merger, plan: SheetPlan, formulaIn: (side: Side, sheetKey: string) => (f: string) => string): { sheet: MergeSheet; notes: Obj } {
  const { grids } = plan
  const sheets = { base: grids.base?.sheet, ours: grids.ours?.sheet, theirs: grids.theirs?.sheet }
  const template = (plan.mode === 'theirs' ? sheets.theirs : sheets.ours) ?? {}
  const cellData: Record<string, Record<string, MergeCell>> = {}
  const notesOut: Obj = {}
  const rowData: Record<string, Obj> = {}
  const columnData: Record<string, Obj> = {}
  const fIn = { base: formulaIn('base', plan.key), ours: formulaIn('ours', plan.key), theirs: formulaIn('theirs', plan.key) }
  const keptRows = plan.rows.filter((e) => e.keep)
  const keptColumns = plan.columns.filter((e) => e.keep)

  keptRows.forEach((row, mr) => {
    keptColumns.forEach((column, mc) => {
      const has = (side: 'base' | 'ours' | 'theirs') => {
        const r = side === 'base' ? row.b : side === 'ours' ? row.o : row.t
        const c = side === 'base' ? column.b : side === 'ours' ? column.o : column.t
        return r >= 0 && c >= 0 && !!grids[side] && (side === 'base' || plan.mode === 'both' || plan.mode === side) ? [r, c] as const : null
      }
      const at = { base: has('base'), ours: row.only === 'theirs' || column.only === 'theirs' ? null : has('ours'), theirs: row.only === 'ours' || column.only === 'ours' ? null : has('theirs') }
      if (!at.ours && !at.theirs) return
      const info = {
        base: at.base ? cellAt(grids.base, at.base[0], at.base[1]) : undefined,
        ours: at.ours ? cellAt(grids.ours, at.ours[0], at.ours[1]) : undefined,
        theirs: at.theirs ? cellAt(grids.theirs, at.theirs[0], at.theirs[1]) : undefined,
      }
      const note = {
        base: at.base ? grids.base?.notes.get(`${at.base[0]},${at.base[1]}`) : undefined,
        ours: at.ours ? grids.ours?.notes.get(`${at.ours[0]},${at.ours[1]}`) : undefined,
        theirs: at.theirs ? grids.theirs?.notes.get(`${at.theirs[0]},${at.theirs[1]}`) : undefined,
      }
      if (!info.ours && !info.theirs && !note.ours && !note.theirs && !info.base && !note.base) return
      const address = `${columnName(mc)}${mr + 1}`
      let content: 'ours' | 'theirs' | MergeCell = 'ours'
      let style: 'ours' | 'theirs' = 'ours'
      let noteFrom: 'ours' | 'theirs' = 'ours'
      if (!at.ours) {
        content = style = noteFrom = 'theirs'
        // Lines past the end of what base had: cells the branch added there.
        if (plan.mode === 'both' && row.only !== 'theirs' && column.only !== 'theirs' && (info.theirs || note.theirs)) m.change(plan.name, `${address}: (empty) → ${describeContent(info.theirs?.cell, fIn.theirs)}`, address)
      } else if (at.theirs) {
        const sideStyle = (side: Side) => {
          const grid = grids[side]
          return grid ? stable(styleOf(grid.styles, info[side]?.cell) ?? null) : 'null'
        }
        const keys = {
          content: [contentKey(info.base?.cell, fIn.base), contentKey(info.ours?.cell, fIn.ours), contentKey(info.theirs?.cell, fIn.theirs)] as const,
          style: [at.base ? sideStyle('base') : 'null', sideStyle('ours'), sideStyle('theirs')] as const,
          note: [noteKey(note.base), noteKey(note.ours), noteKey(note.theirs)] as const,
        }
        const picks = { content: pick3(...keys.content), style: pick3(...keys.style), note: pick3(...keys.note) }
        const conflicting = (Object.keys(picks) as Array<keyof typeof picks>).filter((k) => picks[k] === 'conflict')
        if (conflicting.length) {
          const describe = (side: Side) => {
            const parts: string[] = []
            if (picks.content === 'conflict') parts.push(describeContent(info[side]?.cell, fIn[side]))
            if (picks.style === 'conflict') parts.push(`Format: ${describeStyle(grids[side] ? styleOf(grids[side]!.styles, info[side]?.cell) : null)}`)
            if (picks.note === 'conflict') parts.push(`Note: ${typeof note[side]?.note === 'string' ? (note[side]!.note as string) : '(none)'}`)
            return parts.join('; ')
          }
          const choice = m.conflict({
            id: `cell:${plan.key}:${row.key}:${column.key}`,
            kind: 'cell',
            sheet: plan.name,
            address,
            label: `Cell ${address}`,
            base: at.base ? describe('base') : '(new cell)',
            ours: describe('ours'),
            theirs: describe('theirs'),
            editable: picks.content === 'conflict',
          })
          const winner = choice.pick === 'theirs' ? 'theirs' : 'ours'
          if (picks.content === 'conflict') content = choice.pick === 'edit' ? cellFromText(choice.text) : winner
          if (picks.style === 'conflict') style = winner
          if (picks.note === 'conflict') noteFrom = winner
        }
        const taken: string[] = []
        if (picks.content === 'theirs') {
          content = 'theirs'
          taken.push(`${describeContent(info.ours?.cell, fIn.ours)} → ${describeContent(info.theirs?.cell, fIn.theirs)}`)
        }
        if (picks.style === 'theirs') {
          style = 'theirs'
          taken.push('formatting')
        }
        if (picks.note === 'theirs') {
          noteFrom = 'theirs'
          taken.push('note')
        }
        if (taken.length) m.change(plan.name, `${address}: ${taken.join(', ')}`, address)
      } else if (row.only === 'theirs' || column.only === 'theirs') {
        content = style = noteFrom = 'theirs'
      }

      // Build the merged cell.
      const out: MergeCell = {}
      const source = typeof content === 'string' ? info[content]?.cell : undefined
      if (typeof content === 'string') {
        if (source) {
          for (const [key, value] of Object.entries(source)) {
            if (key === 's' || value === undefined || value === null) continue
            out[key] = key === 'f' && typeof value === 'string' && value.startsWith('=') ? fIn[content](value) : structuredClone(value)
          }
          // A formula's cached value is recalculated; keep it only as a placeholder.
        }
      } else Object.assign(out, content)
      const styleSide = grids[style]
      const styleObject = styleSide ? styleOf(styleSide.styles, info[style]?.cell) : null
      const id = m.styleId(styleObject)
      if (id) out.s = id
      if (Object.keys(out).some((key) => CONTENT_FIELDS.has(key) || key === 's')) ((cellData[mr] ??= {})[mc] = out)
      const noteValue = note[noteFrom]
      if (noteValue) ((notesOut[mr] ??= {}) as Obj)[mc] = { ...noteValue, row: mr, col: mc }
    })
  })

  // Row and column properties.
  const props = (axis: 'row' | 'column', entries: Entry[], out: Record<string, Obj>) => {
    entries.filter((e) => e.keep).forEach((entry, index) => {
      const read = (side: Side, i: number) => {
        const sheet = sheets[side]
        const data = i >= 0 && sheet ? (axis === 'row' ? sheet.rowData : sheet.columnData)?.[i] : undefined
        return data && Object.keys(data).length ? data : null
      }
      const values = { base: read('base', entry.b), ours: entry.only === 'theirs' ? null : read('ours', entry.o), theirs: entry.only === 'ours' ? null : read('theirs', entry.t) }
      let value: Obj | null
      if (entry.only === 'theirs' || (plan.mode === 'theirs')) value = values.theirs
      else if (entry.only === 'ours' || plan.mode === 'ours' || entry.t < 0) value = values.ours
      else if (entry.o < 0) value = values.theirs
      else {
        const which = pick3(stable(values.base), stable(values.ours), stable(values.theirs))
        if (which === 'conflict') {
          const label = axis === 'row' ? `Row ${index + 1}` : `Column ${columnName(index)}`
          const describe = (v: Obj | null) => (v ? Object.entries(v).map(([k, x]) => `${k === 'h' ? 'height' : k === 'w' ? 'width' : k === 'hd' ? 'hidden' : k} ${summarise(x)}`).join(', ') : 'default')
          const choice = m.conflict({ id: `${axis}-format:${plan.key}:${entry.key}`, kind: axis === 'row' ? 'row-format' : 'column-format', sheet: plan.name, address: label, label: `${label} size or visibility`, base: describe(values.base), ours: describe(values.ours), theirs: describe(values.theirs) })
          value = choice.pick === 'theirs' ? values.theirs : values.ours
        } else if (which === 'theirs') {
          value = values.theirs
          m.change(plan.name, `${axis === 'row' ? 'Row' : 'Column'} size or visibility`, axis === 'row' ? `Row ${index + 1}` : `Column ${columnName(index)}`)
        } else value = values.ours
      }
      if (value) out[index] = structuredClone(value)
    })
  }
  props('row', plan.rows, rowData)
  props('column', plan.columns, columnData)

  // Merged cells, as a set mapped into merged coordinates.
  const mapRange = (side: 'ours' | 'theirs' | 'base', range: NonNullable<MergeSheet['mergeData']>[number]) => {
    let rows: Int32Array
    let columns: Int32Array
    if (side === 'base') {
      const rowMap = new Int32Array(grids.base?.rows ?? 0).fill(-1)
      const colMap = new Int32Array(grids.base?.columns ?? 0).fill(-1)
      let at = 0
      for (const e of plan.rows) if (e.keep) { if (e.b >= 0 && e.b < rowMap.length) rowMap[e.b] = at; at++ }
      at = 0
      for (const e of plan.columns) if (e.keep) { if (e.b >= 0 && e.b < colMap.length) colMap[e.b] = at; at++ }
      rows = rowMap
      columns = colMap
    } else ({ rows, columns } = plan.toMerged[side])
    const through = (map: Int32Array, i: number) => (i < map.length ? map[i] : i - map.length + (map.length ? Math.max(...map) + 1 : 0))
    const r0 = through(rows, range.startRow)
    const r1 = through(rows, range.endRow)
    const c0 = through(columns, range.startColumn)
    const c1 = through(columns, range.endColumn)
    if (r0 < 0 || r1 < 0 || c0 < 0 || c1 < 0) return null
    return { ...range, startRow: r0, endRow: r1, startColumn: c0, endColumn: c1 }
  }
  const rangeSet = (side: 'base' | 'ours' | 'theirs') => {
    const out = new Map<string, NonNullable<MergeSheet['mergeData']>[number]>()
    if (side !== 'base' && plan.mode !== 'both' && plan.mode !== side) return out
    for (const range of sheets[side]?.mergeData ?? []) {
      const mapped = mapRange(side, range)
      if (mapped) out.set(`${mapped.startRow},${mapped.endRow},${mapped.startColumn},${mapped.endColumn}`, mapped)
    }
    return out
  }
  const mergeSets = { base: plan.mode === 'both' ? rangeSet('base') : new Map(), ours: rangeSet('ours'), theirs: rangeSet('theirs') }
  const mergeData: NonNullable<MergeSheet['mergeData']> = []
  const allKeys = new Set([...mergeSets.ours.keys(), ...mergeSets.theirs.keys()])
  for (const key of allKeys) {
    const inO = mergeSets.ours.has(key)
    const inT = mergeSets.theirs.has(key)
    const inB = mergeSets.base.has(key)
    const keep = plan.mode !== 'both' ? inO || inT : inO === inT ? inO : inO !== inB ? inO : inT
    if (!keep) {
      if (inO && plan.mode === 'both') m.change(plan.name, 'Merged cells split')
      continue
    }
    const range = (mergeSets.ours.get(key) ?? mergeSets.theirs.get(key))!
    const overlaps = mergeData.some((other) => other.startRow <= range.endRow && range.startRow <= other.endRow && other.startColumn <= range.endColumn && range.startColumn <= other.endColumn)
    if (overlaps) {
      m.notes.push(`Merged cells on sheet "${plan.name}" overlapped after the merge; the branch's merge at row ${range.startRow + 1} was left out.`)
      continue
    }
    if (!inO && plan.mode === 'both') m.change(plan.name, 'Cells merged')
    mergeData.push(range)
  }

  // Sheet settings (freeze, tab colour, hidden, gridlines, zoom…), key by key.
  const SKIP = new Set(['id', 'name', 'cellData', 'rowData', 'columnData', 'mergeData', 'rowCount', 'columnCount'])
  const settings: Obj = {}
  if (plan.mode === 'both') {
    const keys = new Set([...Object.keys(sheets.base ?? {}), ...Object.keys(sheets.ours ?? {}), ...Object.keys(sheets.theirs ?? {})].filter((k) => !SKIP.has(k)))
    for (const key of keys) {
      const values = { base: sheets.base?.[key], ours: sheets.ours?.[key], theirs: sheets.theirs?.[key] }
      const which = pick3(values.base === undefined ? '' : stable(values.base), values.ours === undefined ? '' : stable(values.ours), values.theirs === undefined ? '' : stable(values.theirs))
      let value = values.ours
      if (which === 'theirs') {
        value = values.theirs
        m.change(plan.name, `Sheet setting "${key}" changed`)
      } else if (which === 'conflict') {
        const choice = m.conflict({ id: `sheet-setting:${plan.key}:${key}`, kind: 'sheet-setting', sheet: plan.name, label: `Sheet setting "${key}"`, base: summarise(values.base), ours: summarise(values.ours), theirs: summarise(values.theirs) })
        if (choice.pick === 'theirs') value = values.theirs
      }
      if (value !== undefined) settings[key] = structuredClone(value)
    }
  } else for (const [key, value] of Object.entries(template)) if (!SKIP.has(key)) settings[key] = structuredClone(value)

  const rowCount = Math.max(Number(sheets.ours?.rowCount) || 0, Number(sheets.theirs?.rowCount) || 0, keptRows.length, 1)
  const columnCount = Math.max(Number(sheets.ours?.columnCount) || 0, Number(sheets.theirs?.columnCount) || 0, keptColumns.length, 1)
  const sheet: MergeSheet = { ...settings, id: plan.key, name: plan.name, rowCount, columnCount, cellData, rowData, columnData, mergeData }
  return { sheet, notes: notesOut }
}

function parseResource(data: string | undefined): unknown {
  if (data === undefined) return undefined
  if (data === '') return undefined
  try {
    return JSON.parse(data)
  } catch {
    return data
  }
}

function mergeResources(m: Merger, input: Record<Side, MergeWorkbook>, sheets: Set<string>, notes: Obj): MergeResource[] {
  const byName = (side: Side) => new Map((input[side].resources ?? []).filter((r) => r && typeof r.name === 'string').map((r) => [r.name, r]))
  const maps = { base: byName('base'), ours: byName('ours'), theirs: byName('theirs') }
  const names = [...new Set([...maps.ours.keys(), ...maps.theirs.keys(), ...maps.base.keys()])]
  const out: MergeResource[] = []
  for (const name of names) {
    if (name === 'SHEET_NOTE_PLUGIN') continue
    const raw = { base: maps.base.get(name)?.data, ours: maps.ours.get(name)?.data, theirs: maps.theirs.get(name)?.data }
    const id = maps.ours.get(name)?.id ?? maps.theirs.get(name)?.id
    const push = (value: unknown) => {
      if (value === undefined) return
      out.push({ ...(id ? { id } : {}), name, data: typeof value === 'string' ? value : JSON.stringify(value) })
    }
    if (name === BRANCHES_RESOURCE) {
      if (raw.ours !== undefined) out.push({ ...(id ? { id } : {}), name, data: raw.ours })
      continue
    }
    const values = { base: parseResource(raw.base), ours: parseResource(raw.ours), theirs: parseResource(raw.theirs) }
    const spec = KEYED_RESOURCES[name]
    const entries = spec ? { base: entriesOf(spec, values.base), ours: entriesOf(spec, values.ours), theirs: entriesOf(spec, values.theirs) } : null
    if (spec && entries && entries.base && entries.ours && entries.theirs) {
      const perSheet = spec.type.startsWith('sheet-') || spec.type === 'drawings'
      const keys = [...new Set([...entries.ours.keys(), ...entries.theirs.keys()])]
      const merged = new Map<string, unknown>()
      for (const key of keys) {
        if (perSheet) {
          const sheet = spec.type === 'sheet-map' ? key : key.slice(0, key.indexOf('/'))
          if (!sheets.has(sheet)) continue
        }
        const value = { base: entries.base.get(key), ours: entries.ours.get(key), theirs: entries.theirs.get(key) }
        const k = (v: unknown) => (v === undefined ? '' : stable(v))
        const which = pick3(k(value.base), k(value.ours), k(value.theirs))
        let chosen = value.ours
        const label = entryLabel(name, key, value.ours ?? value.theirs ?? value.base)
        if (which === 'theirs') {
          chosen = value.theirs
          m.change('', `${label} ${value.theirs === undefined ? 'deleted' : value.ours === undefined && value.base === undefined ? 'added' : 'changed'}`)
        } else if (which === 'conflict') {
          const choice = m.conflict({ id: `entry:${name}:${key}`, kind: 'entry', sheet: '', label, base: summarise(value.base), ours: summarise(value.ours), theirs: summarise(value.theirs) })
          if (choice.pick === 'theirs') chosen = value.theirs
        }
        if (chosen !== undefined) merged.set(key, structuredClone(chosen))
      }
      if (merged.size || values.ours !== undefined) push(rebuild(spec, merged, values.ours ?? values.theirs))
      continue
    }
    const k = (v: unknown) => (v === undefined ? '' : stable(v))
    const which = pick3(k(values.base), k(values.ours), k(values.theirs))
    if (which === 'theirs') {
      m.change('', `Workbook data "${name}" ${values.theirs === undefined ? 'removed' : 'changed'}`)
      if (raw.theirs !== undefined) out.push({ ...(id ? { id } : {}), name, data: raw.theirs })
    } else if (which === 'conflict') {
      const choice = m.conflict({ id: `resource:${name}`, kind: 'resource', sheet: '', label: `Workbook data "${name}"`, base: summarise(values.base), ours: summarise(values.ours), theirs: summarise(values.theirs) })
      const data = choice.pick === 'theirs' ? raw.theirs : raw.ours
      if (data !== undefined) out.push({ ...(id ? { id } : {}), name, data })
    } else if (raw.ours !== undefined) out.push({ ...(id ? { id } : {}), name, data: raw.ours })
  }
  if (Object.keys(notes).length) out.push({ name: 'SHEET_NOTE_PLUGIN', data: JSON.stringify(notes) })
  return out
}

/** Every conflict resolved the same way ("Take all ours/theirs"). */
export function resolveAll(conflicts: Conflict[], pick: 'ours' | 'theirs'): Record<string, Resolution> {
  return Object.fromEntries(conflicts.map((c) => [c.id, { pick }]))
}
