/**
 * Mutations that set or delete one identified thing as a whole: defined names,
 * comments, hyperlinks, validation and conditional-format rules, notes, filters,
 * tables, drawings (charts, pictures, shapes, controls), and this app's own
 * feature state (print settings, scripts, checks, links, connections, styles,
 * themes...). Concurrent writes to the same key: last writer by server order
 * wins (the local one). A delete beats any concurrent change to what it deletes
 * or to things that hang off it (replies to a deleted comment).
 *
 * Mutations not listed here and not handled in transform.ts are treated as
 * independent of everything; if that ever makes replicas differ, the hash check
 * (src/collab/client.ts) notices and everyone reloads the server's state.
 */
import { type Mut, Untransformable } from './types'

export interface KeyedInfo {
  /** What this mutation writes, as a whole. */
  key: string
  /** Things it depends on: if another mutation deletes one, this one is dropped. */
  parents?: string[]
  /** Deletes `key`. */
  remove?: boolean
  /** Changes an ordered list (drawing z-order, conditional-format priority): concurrent list changes on the same list cannot be merged. */
  list?: string
}

type Params = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

/** Drawing ids a drawing mutation touches. */
function drawingIds(p: Params): string[] {
  const objects = Array.isArray(p.objects) ? p.objects : p.objects ? [p.objects] : []
  return objects.map((object: Params) => object?.drawingId).filter((id: unknown): id is string => typeof id === 'string')
}

/** App feature mutations (src/*\/store.ts): whole-value state, keyed by unit, sheet and item. */
const APP_PREFIXES = ['checks.', 'links.', 'scripts.', 'print.', 'analysis.', 'connections.', 'query.', 'whatif.', 'sparkline.', 'sheet-tools.', 'workbook.', 'audit.', 'finance.', 'data.', 'dashboard.', 'risk.', 'linked.', 'notebook.', 'plugins.', 'branches.', 'schedules.', 'alerts.', 'timeline.', 'bank.', 'audit-trail.']

const RULES: Record<string, (p: Params) => KeyedInfo | null> = {
  'formula.mutation.set-defined-name': (p) => ({ key: `name:${p.id}` }),
  'formula.mutation.remove-defined-name': (p) => ({ key: `name:${p.id}`, remove: true }),

  'thread-comment.mutation.add-comment': (p) => ({ key: `comment:${p.comment?.id}`, parents: p.comment?.parentId ? [`comment:${p.comment.parentId}`] : [] }),
  'thread-comment.mutation.update-comment': (p) => ({ key: `comment-text:${p.payload?.commentId}`, parents: [`comment:${p.payload?.commentId}`] }),
  'thread-comment.mutation.update-comment-ref': (p) => ({ key: `comment-ref:${p.payload?.commentId}`, parents: [`comment:${p.payload?.commentId}`] }),
  'thread-comment.mutation.resolve-comment': (p) => ({ key: `comment-resolved:${p.commentId}`, parents: [`comment:${p.commentId}`] }),
  'thread-comment.mutation.delete-comment': (p) => ({ key: `comment:${p.commentId}`, remove: true }),

  'sheets.mutation.add-hyper-link': (p) => ({ key: `link:${p.link?.id}` }),
  'sheets.mutation.update-hyper-link': (p) => ({ key: `link-data:${p.id}`, parents: [`link:${p.id}`] }),
  'sheets.mutation.update-hyper-link-ref': (p) => ({ key: `link-ref:${p.id}`, parents: [`link:${p.id}`] }),
  'sheets.mutation.remove-hyper-link': (p) => ({ key: `link:${p.id}`, remove: true }),

  'data-validation.mutation.addRule': (p) => ({ key: `dv:${p.subUnitId}:${Array.isArray(p.rule) ? p.rule.map((r: Params) => r.uid).join(',') : p.rule?.uid}` }),
  'data-validation.mutation.updateRule': (p) => ({ key: `dv-data:${p.subUnitId}:${p.ruleId}`, parents: [`dv:${p.subUnitId}:${p.ruleId}`] }),
  'data-validation.mutation.removeRule': (p) => ({ key: `dv:${p.subUnitId}:${Array.isArray(p.ruleId) ? p.ruleId.join(',') : p.ruleId}`, remove: true }),

  'sheet.mutation.add-conditional-rule': (p) => ({ key: `cf:${p.subUnitId}:${p.rule?.cfId}`, list: `cf-order:${p.subUnitId}` }),
  'sheet.mutation.set-conditional-rule': (p) => ({ key: `cf-data:${p.subUnitId}:${p.cfId ?? p.rule?.cfId}`, parents: [`cf:${p.subUnitId}:${p.cfId ?? p.rule?.cfId}`] }),
  'sheet.mutation.delete-conditional-rule': (p) => ({ key: `cf:${p.subUnitId}:${p.cfId}`, remove: true, list: `cf-order:${p.subUnitId}` }),
  'sheet.mutation.move-conditional-rule': (p) => ({ key: `cf-move:${p.subUnitId}`, list: `cf-order:${p.subUnitId}` }),

  'sheet.mutation.update-note': (p) => ({ key: `note:${p.subUnitId}:${p.row}:${p.col}` }),
  'sheet.mutation.update-note-position': (p) => ({ key: `note:${p.subUnitId}:${p.row}:${p.col}` }),
  'sheet.mutation.remove-note': (p) => ({ key: `note:${p.subUnitId}:${p.row}:${p.col}`, remove: true }),

  'sheet.mutation.set-filter-range': (p) => ({ key: `filter:${p.subUnitId}` }),
  'sheet.mutation.set-filter-criteria': (p) => ({ key: `filter-col:${p.subUnitId}:${p.col}`, parents: [`filter:${p.subUnitId}`] }),
  'sheet.mutation.remove-filter': (p) => ({ key: `filter:${p.subUnitId}`, remove: true }),

  'sheet.mutation.add-table': (p) => ({ key: `table:${p.tableId ?? p.id}` }),
  'sheet.mutation.set-sheet-table': (p) => ({ key: `table-data:${p.tableId}`, parents: [`table:${p.tableId}`] }),
  'sheet.mutation.set-table-filter': (p) => ({ key: `table-filter:${p.tableId}`, parents: [`table:${p.tableId}`] }),
  'sheet.mutation.move-table': (p) => ({ key: `table-move:${p.tableId}`, parents: [`table:${p.tableId}`] }),
  'sheet.mutation.delete-table': (p) => ({ key: `table:${p.tableId}`, remove: true }),
  'tables.mutation.resize': (p) => ({ key: `table-data:${p.tableId}`, parents: [`table:${p.tableId}`] }),
  'tables.mutation.set-column': (p) => ({ key: `table-column:${p.tableId}:${p.columnIndex}:${p.displayName !== undefined ? 'name' : 'meta'}`, parents: [`table:${p.tableId}`] }),

  'sheet.mutation.set-frozen': (p) => ({ key: `frozen:${p.subUnitId}` }),
  'sheet.mutation.set-tab-color': (p) => ({ key: `tab-color:${p.subUnitId}` }),
  'sheet.mutation.set-worksheet-hidden': (p) => ({ key: `sheet-hidden:${p.subUnitId}` }),
  'sheet.mutation.toggle-gridlines': (p) => ({ key: `gridlines:${p.subUnitId}` }),
  'sheet.mutation.set-gridlines-color': (p) => ({ key: `gridlines-color:${p.subUnitId}` }),
  'sheet.mutation.set-workbook-name': () => ({ key: 'workbook-name' }),
  'sheet.mutation.set-worksheet-default-style': (p) => ({ key: `default-style:${p.subUnitId}` }),
  'sheet.mutation.set-workbook-calculation-settings': () => ({ key: 'calculation-settings' }),
  'sheet.mutation.set-worksheet-background-image': (p) => ({ key: `background:${p.subUnitId}` }),
}

/** Drawing ops: INSERT=0, REMOVE=1, UPDATE=2, ARRANGE=3, GROUP=4, UNGROUP=5 (DrawingApplyType). */
function drawingInfo(p: Params): KeyedInfo {
  const ids = drawingIds(p)
  const type = Number(p.type)
  const key = `drawing:${ids.join(',')}`
  if (type === 2) return { key: `drawing-data:${ids.join(',')}`, parents: ids.map((id) => `drawing:${id}`) }
  return { key, remove: type === 1, list: `drawing-order:${p.subUnitId}` }
}

export function keyedInfo(m: Mut): KeyedInfo | null {
  const p = (m.params ?? {}) as Params
  const rule = RULES[m.id]
  if (rule) return rule(p)
  if (m.id === 'sheet.mutation.set-drawing-apply') return drawingInfo(p)
  if (APP_PREFIXES.some((prefix) => m.id.startsWith(prefix))) {
    const item = p.key ?? p.id ?? p.tableId ?? ''
    return { key: `${m.id}:${p.subUnitId ?? ''}:${item}` }
  }
  return null
}

const keysOf = (info: KeyedInfo) => (info.key.includes(',') ? expand(info.key) : [info.key])
/** `drawing:a,b` -> `drawing:a`, `drawing:b` (a mutation may cover several objects). */
function expand(key: string): string[] {
  const [kind, ...rest] = key.split(':')
  const last = rest.pop() ?? ''
  const prefix = [kind, ...rest].join(':')
  return last.split(',').map((id) => `${prefix}:${id}`)
}

/** Concurrent keyed mutations; local wins a write/write conflict, a delete wins against what depends on it. */
export function sameKeyConflict(l: Mut, r: Mut, lk: KeyedInfo, rk: KeyedInfo): [Mut[], Mut[]] {
  if (lk.list && rk.list && lk.list === rk.list) throw new Untransformable(l.id, r.id, 'the same ordered list changed on both sides')
  const lKeys = keysOf(lk)
  const rKeys = keysOf(rk)
  const sameKey = lKeys.some((key) => rKeys.includes(key))
  const lDeletesR = lk.remove && (sameKey || (rk.parents ?? []).some((key) => lKeys.includes(key)))
  const rDeletesL = rk.remove && (sameKey || (lk.parents ?? []).some((key) => rKeys.includes(key)))
  if (lDeletesR && rDeletesL) return [[], []]
  if (lDeletesR) return [[l], []]
  if (rDeletesL) return [[], [r]]
  if (sameKey) return [[l], []]
  return [[l], [r]]
}
