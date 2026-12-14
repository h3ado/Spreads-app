/**
 * Pivots follow structural commands inside the command's own undo step: the
 * interceptor in src/util/follow-structure.ts asks this for set-pivot mutations. Pure.
 */
import type { FollowMutations, StructureEvent } from '../../util/follow-structure'
import { SET_PIVOT_MUTATION, type SetPivotParams } from '../store'
import type { PivotDef } from './model'
import { followPivot } from './shift'

/**
 * The set-pivot mutations that keep pivots in place after a structural command (see
 * pivot/shift.ts), with their undo. Sheet renames change nothing: pivots name sheets by id.
 */
export function followPivots(store: { pivots(unitId: string): PivotDef[] }, event: StructureEvent): FollowMutations | null {
  if (event.kind === 'rename') return null
  const redos: FollowMutations['redos'] = []
  const undos: FollowMutations['undos'] = []
  for (const pivot of store.pivots(event.unitId)) {
    let next: PivotDef | null
    let refresh = false
    if (event.kind === 'remove-sheet') {
      // Excel deletes a pivot with its sheet; one on another sheet reading it fails on its next refresh.
      if (pivot.anchor.sheetId !== event.sheetId) continue
      next = null
    } else {
      const followed = followPivot(pivot, event)
      if (!followed) continue
      next = followed.next
      refresh = followed.refresh
    }
    const follow = refresh ? 'refresh' as const : 'quiet' as const
    redos.push({ id: SET_PIVOT_MUTATION, params: { unitId: event.unitId, id: pivot.id, pivot: next, follow } satisfies SetPivotParams })
    undos.push({ id: SET_PIVOT_MUTATION, params: { unitId: event.unitId, id: pivot.id, pivot, follow } satisfies SetPivotParams })
  }
  return redos.length ? { redos, undos } : null
}

