/**
 * Alert targets as text and back: "A1", "Sheet2!B5", "'Q1 Plan'!C3", or a defined name. Pure.
 */
import { columnName, parseCell } from '../io/a1'

/** `'My Sheet'!$A$1` → { sheet: 'My Sheet', ref: '$A$1' }; no sheet → sheet null. */
export function splitSheetRef(text: string): { sheet: string | null; ref: string } {
  const trimmed = text.trim().replace(/^=/, '')
  const quoted = /^'((?:[^']|'')+)'!(.+)$/.exec(trimmed)
  if (quoted) return { sheet: quoted[1].replace(/''/g, "'"), ref: quoted[2] }
  const bang = trimmed.lastIndexOf('!')
  if (bang > 0) return { sheet: trimmed.slice(0, bang), ref: trimmed.slice(bang + 1) }
  return { sheet: null, ref: trimmed }
}

/** The first cell of a reference ("B2", "$B$2:$C$9"), or null. */
export function firstCell(ref: string): { row: number; column: number } | null {
  return parseCell(ref.split(':')[0])
}

export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

export function cellAddress(sheetName: string | null, row: number, column: number): string {
  const cell = `${columnName(column)}${row + 1}`
  return sheetName ? `${quoteSheet(sheetName)}!${cell}` : cell
}

export type ParsedTarget =
  | { kind: 'cell'; sheet: string | null; row: number; column: number }
  | { kind: 'name'; name: string }

/** What the user typed as a target: a cell (first cell of a range) or a defined name. */
export function parseTargetText(text: string): ParsedTarget | null {
  const { sheet, ref } = splitSheetRef(text)
  const cell = firstCell(ref)
  if (cell) return { kind: 'cell', sheet, row: cell.row, column: cell.column }
  if (!sheet && /^[A-Za-z_\\][A-Za-z0-9_.\\]{0,254}$/.test(ref)) return { kind: 'name', name: ref }
  return null
}
