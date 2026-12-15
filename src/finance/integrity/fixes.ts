/**
 * Quick fixes as data: cells to write and names to add (./types.ts `IntegrityFix`).
 * `applyFixToPlain` applies one to a plain workbook (tests); the app applies them to
 * Univer as one undo step (./apply.ts).
 */
import { columnLabel } from '../../audit/formula/parse'
import type { PlainCell, PlainWorkbook } from './plain'
import type { IntegrityFix } from './types'

export function applyFixToPlain(spec: PlainWorkbook, fix: IntegrityFix): PlainWorkbook {
  const nameOf = (sheetId: string) => Object.keys(spec.sheets).find((name) => (spec.ids?.[name] ?? name) === sheetId)
  const sheets: PlainWorkbook['sheets'] = Object.fromEntries(Object.entries(spec.sheets).map(([name, cells]) => [name, { ...cells }]))
  for (const edit of fix.edits) {
    const name = nameOf(edit.sheetId)
    if (!name) throw new Error(`No sheet ${edit.sheetId}`)
    const value: PlainCell = typeof edit.value === 'string' && edit.value.startsWith('=') ? { f: edit.value, v: null } : edit.value
    sheets[name][`${columnLabel(edit.column)}${edit.row + 1}`] = value
  }
  return { ...spec, sheets, names: [...(spec.names ?? []), ...(fix.names ?? [])] }
}

/** What a fix does, in a line ("Writes 2 cells and adds the name CircBreaker"). */
export function describeFix(fix: IntegrityFix): string {
  const cells = fix.edits.length
  const names = fix.names?.map((n) => n.name) ?? []
  return `Writes ${cells} cell${cells === 1 ? '' : 's'}${names.length ? ` and adds the name ${names.join(', ')}` : ''} (one undo step).`
}
