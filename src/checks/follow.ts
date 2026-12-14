/**
 * Spreadsheet-test rules follow the sheet: their `range`, `other` and custom `formula`
 * references move with inserted, deleted and moved rows, columns and cells, renamed and
 * deleted sheets and renamed tables (src/refs/mover.ts), in the same undo step (wired in
 * store.ts). Unqualified references belong to the rule's own sheet. Pure.
 */
import { moveFormulaAll, type MoverContext, type RefChange } from '../refs/mover'
import type { CheckRule, ChecksState } from './model'

export function moveChecks(state: ChecksState, changes: readonly RefChange[], context: (homeSheetId: string) => MoverContext): ChecksState {
  let changed = false
  const rules = state.rules.map((rule) => {
    const ctx = context(rule.sheetId)
    let next: CheckRule = rule
    for (const key of ['range', 'other', 'formula'] as const) {
      const text = rule[key]
      if (!text) continue
      const moved = moveFormulaAll(text, changes, ctx)
      if (moved !== text) next = { ...next, [key]: moved }
    }
    if (next !== rule) changed = true
    return next
  })
  return changed ? { ...state, rules } : state
}
