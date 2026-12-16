/**
 * Which cells are inputs, for the input change log. Pure, over the integrity view of a workbook
 * (src/finance/integrity/types.ts: `readIntegrityView` for the live one, `snapshotView` here for
 * a saved snapshot, `plainWorkbook` in tests).
 *
 * An input is a typed constant (not a formula) that the model depends on:
 * - `referenced`: inside a reference some formula reads (directly or through a defined name);
 * - `named`: a defined name pointing at exactly that one cell;
 * - `scenario`: a live-scenario input (src/finance/scenarios names its inputs by defined name);
 * - `marked`: inside an area the user marked as inputs (Audit Trail › Mark as Input);
 * - `coloured`: blue font, the finance colour convention for inputs (checked at edit time by the
 *   tracker, which has the cell's style; see `INPUT_BLUE`).
 * Labels (text no formula reads), numbers nothing reads and formula cells are not inputs.
 * Structured references (`Table1[Sales]`) are not followed.
 */
import { tokenize } from '../audit/formula/parse'
import { type Area, areaOf, type SheetIds } from '../finance/integrity/refs'
import type { IntegrityCell, IntegrityWorkbook } from '../finance/integrity/types'
import type { MarkedArea } from './model'

export type InputKind = 'referenced' | 'named' | 'scenario' | 'marked' | 'coloured'
export const INPUT_KIND_LABEL: Record<InputKind, string> = {
  referenced: 'read by formulas',
  named: 'named input',
  scenario: 'scenario input',
  marked: 'marked as input',
  coloured: 'blue input',
}

/** Finance › Colour by Type's input colour (src/finance/format.ts TYPE_COLOURS.input). */
export const INPUT_BLUE = '#0000ff'

/** Rows per bucket of the area index. */
const BUCKET = 32
/** An area over more buckets than this is kept in the "wide" list instead. */
const WIDE = 256

interface SheetAreas {
  buckets: Map<number, Area[]>
  wide: Area[]
}

export interface InputIndex {
  /** Areas formulas read, per sheet. */
  read: Map<string, SheetAreas>
  /** `sheetId|row|col` → the defined names pointing at that one cell. */
  named: Map<string, string[]>
  scenario: Set<string>
  marked: MarkedArea[]
  /** Formula cells read (for the size of the index). */
  formulas: number
}

const cellKey = (sheetId: string, row: number, col: number) => `${sheetId}|${row}|${col}`
const inside = (a: { startRow: number; endRow: number; startColumn: number; endColumn: number }, row: number, col: number) =>
  row >= a.startRow && row <= a.endRow && col >= a.startColumn && col <= a.endColumn

export interface IndexExtras {
  /** Defined names of live-scenario inputs. */
  scenarioNames?: readonly string[]
  marked?: readonly MarkedArea[]
}

export function buildInputIndex(view: IntegrityWorkbook, extras: IndexExtras = {}): InputIndex {
  const byName = new Map(view.sheets.map((s) => [s.name.toLowerCase(), s.id]))
  const byId = new Map(view.sheets.map((s) => [s.id, s]))
  const sheetIdOf = (from: string): SheetIds => (name) => (name === undefined ? from : byName.get(name.toLowerCase()) ?? null)
  const limits = (sheetId: string) => {
    const sheet = byId.get(sheetId)
    return sheet ? { lastRow: sheet.lastRow, lastColumn: sheet.lastColumn } : null
  }
  // Defined names → the area they refer to (only plain references; formulas like `=0.2` are not cells).
  const nameAreas = new Map<string, Area>()
  for (const n of view.names) {
    const text = n.ref.replace(/^=/, '').trim()
    const area = areaOf(text, (sheet) => (sheet === undefined ? null : byName.get(sheet.toLowerCase()) ?? null), limits)
    if (area) nameAreas.set(n.name.toUpperCase(), area)
  }

  const read = new Map<string, SheetAreas>()
  const add = (area: Area) => {
    let entry = read.get(area.sheetId)
    if (!entry) read.set(area.sheetId, (entry = { buckets: new Map(), wide: [] }))
    const first = Math.floor(area.startRow / BUCKET)
    const last = Math.floor(area.endRow / BUCKET)
    if (last - first > WIDE) {
      entry.wide.push(area)
      return
    }
    for (let b = first; b <= last; b++) {
      const list = entry.buckets.get(b)
      if (list) list.push(area)
      else entry.buckets.set(b, [area])
    }
  }
  let formulas = 0
  for (const sheet of view.sheets) {
    for (const [row, col] of sheet.formulas) {
      const f = sheet.cell(row, col)?.f
      if (!f) continue
      formulas++
      for (const token of tokenize(f)) {
        if (token.kind === 'ref') {
          const area = areaOf(token.text, sheetIdOf(sheet.id), limits)
          if (area) add(area)
        } else if (token.kind === 'name') {
          const area = nameAreas.get(token.text.replace(/^.*!/, '').toUpperCase())
          if (area) add(area)
        }
      }
    }
  }

  const named = new Map<string, string[]>()
  for (const n of view.names) {
    const area = nameAreas.get(n.name.toUpperCase())
    if (!area || area.startRow !== area.endRow || area.startColumn !== area.endColumn) continue
    const key = cellKey(area.sheetId, area.startRow, area.startColumn)
    named.set(key, [...(named.get(key) ?? []), n.name])
  }
  const scenario = new Set<string>()
  for (const name of extras.scenarioNames ?? []) {
    const area = nameAreas.get(name.toUpperCase())
    if (area) for (let r = area.startRow; r <= Math.min(area.endRow, area.startRow + 1000); r++) for (let c = area.startColumn; c <= Math.min(area.endColumn, area.startColumn + 100); c++) scenario.add(cellKey(area.sheetId, r, c))
  }
  return { read, named, scenario, marked: [...(extras.marked ?? [])], formulas }
}

/** Whether some formula reads the cell. */
export function isRead(index: InputIndex, sheetId: string, row: number, col: number): boolean {
  const entry = index.read.get(sheetId)
  if (!entry) return false
  if (entry.wide.some((a) => inside(a, row, col))) return true
  return (entry.buckets.get(Math.floor(row / BUCKET)) ?? []).some((a) => inside(a, row, col))
}

/** Every reason the cell at this position is an input position (without looking at its content). */
export function inputKinds(index: InputIndex, sheetId: string, row: number, col: number, coloured = false): InputKind[] {
  const kinds: InputKind[] = []
  const key = cellKey(sheetId, row, col)
  if (isRead(index, sheetId, row, col)) kinds.push('referenced')
  if (index.named.has(key)) kinds.push('named')
  if (index.scenario.has(key)) kinds.push('scenario')
  if (index.marked.some((a) => a.sheetId === sheetId && inside(a, row, col))) kinds.push('marked')
  if (coloured) kinds.push('coloured')
  return kinds
}

export interface CellState {
  /** Value (null when empty). */
  v: number | string | boolean | null
  /** Formula text, or null. */
  f: string | null
}

/**
 * Why an edit of this cell is an input change, or null when it is not: the cell must not have
 * held a formula, must hold (or get) a constant, and be an input position.
 */
export function classifyEdit(index: InputIndex, sheetId: string, row: number, col: number, before: CellState | null, after: CellState | null, coloured = false): InputKind[] | null {
  if (before?.f) return null
  const constantBefore = !!before && before.v !== null
  const constantAfter = !!after && !after.f && after.v !== null
  if (!constantBefore && !constantAfter) return null
  // A number nothing reads, or a label, is not an input unless the user said so (marked, blue).
  const kinds = inputKinds(index, sheetId, row, col, coloured)
  return kinds.length ? kinds : null
}

export interface InputCell {
  sheetId: string
  row: number
  col: number
  kinds: InputKind[]
}

/** The input cells of a workbook now (constants at input positions), up to `cap`. */
export function listInputs(view: IntegrityWorkbook, index: InputIndex, cap = 100_000): InputCell[] {
  const out: InputCell[] = []
  for (const sheet of view.sheets) {
    sheet.forEach((row, col, cell: IntegrityCell) => {
      if (out.length >= cap || cell.f || cell.v === null) return
      const kinds = inputKinds(index, sheet.id, row, col)
      if (kinds.length) out.push({ sheetId: sheet.id, row, col, kinds })
    })
  }
  return out
}
