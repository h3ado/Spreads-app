/**
 * Alert targets follow the sheet: a cell target moves with inserted, deleted and moved
 * rows, columns and cells (src/refs/mover.ts), and is marked lost (`#REF!`) when its cell
 * is deleted, in the same undo step as the change (src/refs/follow.ts). Name targets follow
 * their defined name (Univer moves those); test targets have no position. A target on a
 * deleted sheet keeps its sheet id, so undoing the deletion brings the alert back.
 * `moveAlertRule` is pure; `followAlertTargets` is the Univer wiring.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { followReferences } from '../refs/follow'
import { moveCell, type RefChange } from '../refs/mover'
import type { KeyedResourceStore, SetItemParams } from '../util/keyed-resource'
import { type AlertRule, SET_ALERT_MUTATION } from './model'

/** The rule after the changes (the same object when its target stays). */
export function moveAlertRule(rule: AlertRule, changes: readonly RefChange[]): AlertRule {
  const target = rule.target
  if (target.kind !== 'cell' || target.lost) return rule
  let cell: { row: number; column: number } = { row: target.row, column: target.column }
  for (const change of changes) {
    const next = moveCell(cell, target.sheetId, change)
    if (next === null) return { ...rule, target: { ...target, lost: true } }
    if (next) cell = next
  }
  return cell.row === target.row && cell.column === target.column ? rule : { ...rule, target: { ...target, row: cell.row, column: cell.column } }
}

/** Moves the stored rules' targets with every structural change, in the change's undo step. */
export function followAlertTargets(injector: Injector, store: KeyedResourceStore<AlertRule>): IDisposable {
  return followReferences(injector, (event) => {
    const redos: Array<{ id: string; params: SetItemParams<AlertRule> }> = []
    const undos: Array<{ id: string; params: SetItemParams<AlertRule> }> = []
    for (const [id, rule] of store.list(event.unitId)) {
      const next = moveAlertRule(rule, event.changes)
      if (next === rule) continue
      redos.push({ id: SET_ALERT_MUTATION, params: { unitId: event.unitId, id, value: next } })
      undos.push({ id: SET_ALERT_MUTATION, params: { unitId: event.unitId, id, value: rule } })
    }
    return redos.length ? { redos, undos } : null
  })
}
