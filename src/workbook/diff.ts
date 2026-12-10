/**
 * Cell-level difference between two workbook snapshots (what `workbook.save()`
 * and `.sheet` files hold). Pure; used by Version History's Compare and meant
 * for reuse by workbook compare.
 *
 * Sheets are matched by id, then by name; a cell differs when its value or its
 * formula text differs. Formatting is not compared. A cell that shares a
 * formula (`si` without `f`) is compared by value and by which shared formula
 * it belongs to, since its own formula text exists only in the live engine.
 */
import { columnName } from '../io/a1'

export interface SnapshotCell {
  v?: unknown
  t?: number | null
  f?: string | null
  si?: string | null
  p?: { body?: { dataStream?: string } } | null
}

export interface SnapshotSheet {
  id?: string
  name?: string
  cellData?: Record<number | string, Record<number | string, SnapshotCell | null | undefined> | null | undefined>
}

export interface Snapshot {
  sheetOrder?: string[]
  sheets?: Record<string, SnapshotSheet | undefined>
}

export type CellValue = string | number | boolean | null

export interface CellContent {
  value: CellValue
  /** Formula text with its "=", null for a constant. */
  formula: string | null
}

export type ChangeKind = 'added' | 'removed' | 'changed'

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
}

export type SheetStatus = 'added' | 'removed' | 'changed' | 'unchanged'

export interface SheetDiff {
  /** Id in the newer snapshot (or the older one for a removed sheet). */
  sheetId: string
  name: string
  /** Set when the sheet was renamed. */
  previousName?: string
  status: SheetStatus
  changes: CellChange[]
  /** True when there were more changes than `maxChanges` (the list is cut). */
  truncated: boolean
  counts: Record<ChangeKind, number>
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

function cellsOf(sheet: SnapshotSheet | undefined): Map<string, { row: number; column: number; content: CellContent }> {
  const out = new Map<string, { row: number; column: number; content: CellContent }>()
  for (const [r, columns] of Object.entries(sheet?.cellData ?? {})) {
    for (const [c, cell] of Object.entries(columns ?? {})) {
      const content = cellContent(cell)
      if (content) out.set(`${r},${c}`, { row: Number(r), column: Number(c), content })
    }
  }
  return out
}

function diffSheet(before: SnapshotSheet | undefined, after: SnapshotSheet | undefined, maxChanges: number): Omit<SheetDiff, 'sheetId' | 'name' | 'status' | 'previousName'> {
  const a = cellsOf(before)
  const b = cellsOf(after)
  const changes: CellChange[] = []
  const counts: Record<ChangeKind, number> = { added: 0, removed: 0, changed: 0 }
  const push = (change: Omit<CellChange, 'address'>) => {
    counts[change.kind]++
    changes.push({ ...change, address: `${columnName(change.column)}${change.row + 1}` })
  }
  for (const [key, old] of a) {
    const next = b.get(key)
    if (!next) {
      push({ row: old.row, column: old.column, kind: 'removed', before: old.content, after: null, valueChanged: true, formulaChanged: old.content.formula !== null })
      continue
    }
    const valueChanged = !sameValue(old.content.value, next.content.value)
    const formulaChanged = old.content.formula !== next.content.formula
    if (valueChanged || formulaChanged) push({ row: old.row, column: old.column, kind: 'changed', before: old.content, after: next.content, valueChanged, formulaChanged })
  }
  for (const [key, next] of b) {
    if (!a.has(key)) push({ row: next.row, column: next.column, kind: 'added', before: null, after: next.content, valueChanged: true, formulaChanged: next.content.formula !== null })
  }
  changes.sort((x, y) => x.row - y.row || x.column - y.column)
  return { changes: changes.slice(0, maxChanges), truncated: changes.length > maxChanges, counts }
}

const orderOf = (snapshot: Snapshot) => snapshot.sheetOrder?.filter((id) => snapshot.sheets?.[id]) ?? Object.keys(snapshot.sheets ?? {})

/** Differences from `before` to `after`. */
export function diffWorkbooks(before: Snapshot, after: Snapshot, options: DiffOptions = {}): WorkbookDiff {
  const maxChanges = options.maxChanges ?? 5000
  const oldIds = orderOf(before)
  const newIds = orderOf(after)
  const matched = new Map<string, string>() // new id -> old id
  const used = new Set<string>()
  for (const id of newIds) {
    if (before.sheets?.[id]) {
      matched.set(id, id)
      used.add(id)
    }
  }
  for (const id of newIds) {
    if (matched.has(id)) continue
    const name = after.sheets?.[id]?.name
    const old = oldIds.find((candidate) => !used.has(candidate) && before.sheets?.[candidate]?.name === name)
    if (old) {
      matched.set(id, old)
      used.add(old)
    }
  }
  const sheets: SheetDiff[] = []
  for (const id of newIds) {
    const newSheet = after.sheets?.[id]
    const oldId = matched.get(id)
    const oldSheet = oldId ? before.sheets?.[oldId] : undefined
    const result = diffSheet(oldSheet, newSheet, maxChanges)
    const name = newSheet?.name ?? id
    const changed = result.counts.added + result.counts.removed + result.counts.changed > 0
    const renamed = oldSheet && oldSheet.name !== newSheet?.name
    sheets.push({
      sheetId: id,
      name,
      ...(renamed ? { previousName: oldSheet.name ?? oldId } : {}),
      status: !oldSheet ? 'added' : changed || renamed ? 'changed' : 'unchanged',
      ...result,
    })
  }
  for (const id of oldIds) {
    if (used.has(id)) continue
    const result = diffSheet(before.sheets?.[id], undefined, maxChanges)
    sheets.push({ sheetId: id, name: before.sheets?.[id]?.name ?? id, status: 'removed', ...result })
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
