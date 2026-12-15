/**
 * The circuit breaker: a defined name for a 0/1 switch cell (`CircBreaker`, as the
 * integrity rule `circular-no-breaker` adds it), which interest formulas read as
 * `IF(CircBreaker=1, …, 0)`. Finding it, reading it and flipping it (one undo step).
 * Adding one is the integrity rule's quick fix (./runtime.ts).
 *
 * Facade only (no DOM): runs in headless tests.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { IUndoRedoService } from '@univerjs/presets'
import { rangeOfRefersTo } from '../../audit/names/logic'
import { nameUndoEntry } from '../../history/undo/recorder'
import { BREAKER_NAME } from './hook'
import type { IntegrityFix } from '../integrity/types'
import type { BreakerInfo } from './model'

export const DEFAULT_BREAKER = 'CircBreaker'

type FWorkbook = NonNullable<ReturnType<FUniver['getActiveWorkbook']>>

/** The workbook's breaker: `CircBreaker` if defined, else another single-cell name with circ/breaker/switch in it. */
export function findBreaker(workbook: FWorkbook | null | undefined): BreakerInfo | null {
  if (!workbook) return null
  const candidates: Array<{ name: string; sheetId: string; row: number; column: number }> = []
  for (const name of workbook.getDefinedNames()) {
    const text = name.getName()
    if (!BREAKER_NAME.test(text)) continue
    const target = rangeOfRefersTo(name.getFormulaOrRefString() ?? '')
    if (!target || target.range.startRow !== target.range.endRow || target.range.startColumn !== target.range.endColumn) continue
    const sheet = target.sheet ? workbook.getSheetByName(target.sheet) : workbook.getSheets()[0]
    if (!sheet) continue
    candidates.push({ name: text, sheetId: sheet.getSheetId(), row: target.range.startRow, column: target.range.startColumn })
  }
  const chosen = candidates.find((c) => c.name.toUpperCase() === DEFAULT_BREAKER.toUpperCase()) ?? candidates[0]
  if (!chosen) return null
  const raw = workbook.getSheetBySheetId(chosen.sheetId)?.getRange(chosen.row, chosen.column).getValue()
  const value = raw === 1 || raw === true || raw === '1' ? 1 : raw === 0 || raw === false || raw === '0' ? 0 : null
  return { ...chosen, value }
}

/**
 * Sets the breaker to 0 (break the loop) or 1 (live) as one undo step named for what it does.
 * Returns false when the workbook has no breaker.
 */
export function setBreaker(injector: Injector, api: FUniver, value: 0 | 1): boolean {
  const workbook = api.getActiveWorkbook()
  const breaker = findBreaker(workbook)
  if (!workbook || !breaker) return false
  if (breaker.value === value) return true
  workbook.getSheetBySheetId(breaker.sheetId)!.getRange(breaker.row, breaker.column).setValue(value)
  nameUndoEntry(injector.get(IUndoRedoService).pitchTopUndoElement() as object | null, value === 0 ? `Break the circularity (${breaker.name} = 0)` : `Reconnect the circularity (${breaker.name} = 1)`)
  return true
}

/** Merges the integrity rule's fixes for several loops into one: one switch, every interest row wrapped. */
export function mergeBreakerFixes(fixes: IntegrityFix[]): IntegrityFix | null {
  if (!fixes.length) return null
  const [first, ...rest] = fixes
  const seen = new Set(first.edits.map((e) => `${e.sheetId}|${e.row}|${e.column}`))
  const edits = [...first.edits]
  for (const fix of rest) {
    for (const edit of fix.edits) {
      // Only the wrapped formulas: the switch cell and its label come from the first fix.
      if (typeof edit.value !== 'string' || !edit.value.startsWith('=')) continue
      const key = `${edit.sheetId}|${edit.row}|${edit.column}`
      if (seen.has(key)) continue
      seen.add(key)
      edits.push(edit)
    }
  }
  return { label: first.label, edits, names: first.names ?? [] }
}
