/**
 * Writes a merged workbook snapshot into the open workbook as ONE undo step: the differences
 * between what the grid holds and the merge result, as Univer mutations (sheets inserted,
 * removed, renamed and reordered; cells; row/column sizes; merged cells; a few sheet
 * settings) plus `branches.mutation.load-resource` for plugin resources (validation,
 * conditional formats, names, charts, notes…). Each mutation's undo is taken from the live
 * workbook just before it runs; if one fails, the ones already run are undone.
 *
 * Merged content may come from a file (a branch snapshot embedded in a .sheet): it reaches the
 * workbook only as cell data and resource JSON, never as HTML, and the caller sanitises style
 * colours and picture sources first (src/security), as loading the file did.
 */
import type { IAccessor, Injector, IWorkbookData, Workbook } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, mergeWorksheetSnapshotWithDefault } from '@univerjs/presets'
import {
  AddWorksheetMergeMutation, InsertSheetMutation, RemoveSheetMutation, RemoveSheetUndoMutationFactory, RemoveWorksheetMergeMutation, SetColDataMutation,
  SetFrozenMutation, SetRangeValuesMutation, SetRowDataMutation, SetTabColorMutation, SetWorksheetColumnCountMutation, SetWorksheetHideMutation,
  SetWorksheetActiveOperation, SetWorksheetNameMutation, SetWorksheetOrderMutation, SetWorksheetRowCountMutation, ToggleGridlinesMutation,
} from '@univerjs/sheets'
import { nameUndoEntry } from '../history/undo/recorder'
import type { MergeCell, MergeSheet, MergeWorkbook } from './merge'
import { BRANCHES_RESOURCE } from './model'
import { stable } from './resources'
import { LOAD_RESOURCE_MUTATION } from './store'

type Obj = Record<string, unknown>
export interface Mutation {
  id: string
  params: object
}

export interface ApplyResult {
  ok: boolean
  /** The undo entry (null when nothing changed or it failed). */
  item: object | null
  mutations: number
  /** Sheet settings the merge changed that this cannot write (plain text). */
  skipped: string[]
  error?: string
}

const CELL_FIELDS = ['v', 'f', 'si', 'p', 'custom'] as const
const APPLIED_SETTINGS = new Set(['tabColor', 'hidden', 'freeze', 'showGridlines'])
const SHEET_STRUCTURE = new Set(['id', 'name', 'cellData', 'rowData', 'columnData', 'mergeData', 'rowCount', 'columnCount'])

function styleObject(styles: Record<string, unknown> | undefined, s: unknown): Obj | null {
  if (!s) return null
  if (typeof s === 'string') return (styles?.[s] as Obj | undefined) ?? null
  return typeof s === 'object' ? (s as Obj) : null
}

/** A cell written as a whole: every content field set (null clears), the style as an object. */
function fullCell(cell: MergeCell | null | undefined, styles: Record<string, unknown> | undefined): MergeCell | null {
  if (!cell) return null
  const out: MergeCell = {}
  for (const field of CELL_FIELDS) (out as Record<string, unknown>)[field] = cell[field] === undefined ? null : structuredClone(cell[field])
  if (cell.t !== undefined && cell.t !== null) out.t = cell.t
  const style = styleObject(styles, cell.s)
  out.s = style && Object.keys(style).length ? structuredClone(style) : null
  const empty = CELL_FIELDS.every((field) => out[field] === null || out[field] === '') && !out.s
  return empty ? null : out
}

const rangeKey = (r: { startRow: number; endRow: number; startColumn: number; endColumn: number }) => `${r.startRow},${r.endRow},${r.startColumn},${r.endColumn}`

function axisUpdates(current: Record<string, Obj | null | undefined> | undefined, next: Record<string, Obj | null | undefined> | undefined): { redo: Obj; undo: Obj } | null {
  const redo: Obj = {}
  const undo: Obj = {}
  const indices = new Set([...Object.keys(current ?? {}), ...Object.keys(next ?? {})])
  for (const index of indices) {
    const a = current?.[index] ?? {}
    const b = next?.[index] ?? {}
    if (stable(a) === stable(b)) continue
    const keys = new Set([...Object.keys(a), ...Object.keys(b)])
    const forward: Obj = {}
    const back: Obj = {}
    for (const key of keys) {
      forward[key] = b[key] ?? (key === 'hd' ? 0 : undefined)
      back[key] = a[key] ?? (key === 'hd' ? 0 : undefined)
    }
    redo[index] = forward
    undo[index] = back
  }
  return Object.keys(redo).length ? { redo, undo } : null
}

/**
 * Applies `merged` to the workbook `unitId` as one undo step named `label` (Undo History).
 */
export function applyMergedWorkbook(injector: Injector, unitId: string, merged: MergeWorkbook, label: string, extra: Array<{ redo: Mutation; undo: Mutation }> = []): ApplyResult {
  const instances = injector.get(IUniverInstanceService)
  const commands = injector.get(ICommandService)
  const workbook = instances.getUnit<Workbook>(unitId)
  if (!workbook) return { ok: false, item: null, mutations: 0, skipped: [], error: 'The workbook is not open.' }
  const targetOrder = (merged.sheetOrder ?? []).filter((id) => merged.sheets?.[id])
  if (!targetOrder.length) return { ok: false, item: null, mutations: 0, skipped: [], error: 'The merge result has no sheets.' }
  const current = workbook.save() as unknown as MergeWorkbook
  const currentStyles = current.styles as Record<string, unknown> | undefined
  const mergedStyles = merged.styles as Record<string, unknown> | undefined
  const done: Array<{ redo: Mutation; undo: Mutation }> = []
  const skipped: string[] = []
  const invoke = <T>(fn: (accessor: IAccessor) => T): T => injector.invoke(fn)

  const run = (redo: Mutation, undo: Mutation | ((accessor: IAccessor) => Mutation)) => {
    const undoMutation = typeof undo === 'function' ? invoke(undo) : undo
    if (!commands.syncExecuteCommand(redo.id, redo.params)) throw new Error(`The change "${redo.id}" could not be applied.`)
    done.push({ redo, undo: undoMutation })
  }

  const activeBefore = workbook.getActiveSheet()?.getSheetId()
  const activate = (sheetId: string | undefined) => {
    if (sheetId && workbook.getSheetBySheetId(sheetId)) commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: sheetId })
  }
  try {
    const currentIds = new Set(workbook.getSheets().map((s) => s.getSheetId()))
    // 1. Sheets the merge added.
    for (const id of targetOrder) {
      if (currentIds.has(id)) continue
      const sheet = structuredClone(merged.sheets![id]!) as MergeSheet
      const used: Record<string, unknown> = {}
      for (const line of Object.values(sheet.cellData ?? {})) for (const cell of Object.values(line ?? {})) if (cell && typeof cell.s === 'string' && mergedStyles?.[cell.s]) used[cell.s] = mergedStyles[cell.s]
      const index = workbook.getSheets().length
      run({ id: InsertSheetMutation.id, params: { unitId, index, sheet: mergeWorksheetSnapshotWithDefault(sheet as never), styles: used } }, { id: RemoveSheetMutation.id, params: { unitId, subUnitId: id, subUnitName: sheet.name ?? id } })
    }

    // 2. Sheets on both sides: name, size, cells, rows/columns, merged cells, settings.
    for (const id of targetOrder) {
      if (!currentIds.has(id)) continue
      const before = current.sheets?.[id] ?? {}
      const after = merged.sheets![id]!
      if (after.name && after.name !== before.name) run({ id: SetWorksheetNameMutation.id, params: { unitId, subUnitId: id, name: after.name } }, { id: SetWorksheetNameMutation.id, params: { unitId, subUnitId: id, name: before.name ?? id } })
      const rowCount = Number(after.rowCount) || 0
      const columnCount = Number(after.columnCount) || 0
      if (rowCount > (Number(before.rowCount) || 0)) run({ id: SetWorksheetRowCountMutation.id, params: { unitId, subUnitId: id, rowCount } }, { id: SetWorksheetRowCountMutation.id, params: { unitId, subUnitId: id, rowCount: before.rowCount } })
      if (columnCount > (Number(before.columnCount) || 0)) run({ id: SetWorksheetColumnCountMutation.id, params: { unitId, subUnitId: id, columnCount } }, { id: SetWorksheetColumnCountMutation.id, params: { unitId, subUnitId: id, columnCount: before.columnCount } })

      // Merged cells that go away first (a cell write into a merge is fine, but keep it simple).
      const oldMerges = new Map((before.mergeData ?? []).map((r) => [rangeKey(r), r]))
      const newMerges = new Map((after.mergeData ?? []).map((r) => [rangeKey(r), r]))
      const removeRanges = [...oldMerges].filter(([key]) => !newMerges.has(key)).map(([, r]) => r)
      const addRanges = [...newMerges].filter(([key]) => !oldMerges.has(key)).map(([, r]) => r)
      if (removeRanges.length) run({ id: RemoveWorksheetMergeMutation.id, params: { unitId, subUnitId: id, ranges: removeRanges } }, { id: AddWorksheetMergeMutation.id, params: { unitId, subUnitId: id, ranges: removeRanges } })

      // Cells.
      const redoCells: Record<number, Record<number, MergeCell | null>> = {}
      const undoCells: Record<number, Record<number, MergeCell | null>> = {}
      let count = 0
      const rows = new Set([...Object.keys(before.cellData ?? {}), ...Object.keys(after.cellData ?? {})])
      for (const r of rows) {
        const a = before.cellData?.[r] ?? {}
        const b = after.cellData?.[r] ?? {}
        for (const c of new Set([...Object.keys(a ?? {}), ...Object.keys(b ?? {})])) {
          const x = fullCell(a?.[c], currentStyles)
          const y = fullCell(b?.[c], mergedStyles)
          // Formula cells compare by formula: their cached values are recalculated.
          const key = (cell: MergeCell | null) => (cell ? stable(cell.f || cell.si ? { ...cell, v: null, t: null } : cell) : '')
          if (key(x) === key(y)) continue
          ;(redoCells[Number(r)] ??= {})[Number(c)] = y
          ;(undoCells[Number(r)] ??= {})[Number(c)] = x
          count++
        }
      }
      if (count) run({ id: SetRangeValuesMutation.id, params: { unitId, subUnitId: id, cellValue: redoCells, isOverrideStyle: true } }, { id: SetRangeValuesMutation.id, params: { unitId, subUnitId: id, cellValue: undoCells, isOverrideStyle: true } })

      if (addRanges.length) run({ id: AddWorksheetMergeMutation.id, params: { unitId, subUnitId: id, ranges: addRanges } }, { id: RemoveWorksheetMergeMutation.id, params: { unitId, subUnitId: id, ranges: addRanges } })

      const rowsUpdate = axisUpdates(before.rowData as Record<string, Obj>, after.rowData as Record<string, Obj>)
      if (rowsUpdate) run({ id: SetRowDataMutation.id, params: { unitId, subUnitId: id, rowData: rowsUpdate.redo } }, { id: SetRowDataMutation.id, params: { unitId, subUnitId: id, rowData: rowsUpdate.undo } })
      const columnsUpdate = axisUpdates(before.columnData as Record<string, Obj>, after.columnData as Record<string, Obj>)
      if (columnsUpdate) run({ id: SetColDataMutation.id, params: { unitId, subUnitId: id, columnData: columnsUpdate.redo } }, { id: SetColDataMutation.id, params: { unitId, subUnitId: id, columnData: columnsUpdate.undo } })

      // Sheet settings.
      const differs = (key: string) => stable(before[key] ?? null) !== stable(after[key] ?? null)
      if (differs('tabColor')) run({ id: SetTabColorMutation.id, params: { unitId, subUnitId: id, color: (after.tabColor as string) ?? '' } }, { id: SetTabColorMutation.id, params: { unitId, subUnitId: id, color: (before.tabColor as string) ?? '' } })
      if (differs('hidden')) run({ id: SetWorksheetHideMutation.id, params: { unitId, subUnitId: id, hidden: Number(after.hidden) || 0 } }, { id: SetWorksheetHideMutation.id, params: { unitId, subUnitId: id, hidden: Number(before.hidden) || 0 } })
      if (differs('showGridlines')) run({ id: ToggleGridlinesMutation.id, params: { unitId, subUnitId: id, showGridlines: after.showGridlines ?? 1 } }, { id: ToggleGridlinesMutation.id, params: { unitId, subUnitId: id, showGridlines: before.showGridlines ?? 1 } })
      if (differs('freeze')) {
        const frozen = (value: unknown) => ({ startRow: -1, startColumn: -1, xSplit: 0, ySplit: 0, ...(value as Obj | undefined) })
        run({ id: SetFrozenMutation.id, params: { unitId, subUnitId: id, ...frozen(after.freeze) } }, { id: SetFrozenMutation.id, params: { unitId, subUnitId: id, ...frozen(before.freeze) } })
      }
      for (const key of new Set([...Object.keys(before), ...Object.keys(after)])) {
        if (SHEET_STRUCTURE.has(key) || APPLIED_SETTINGS.has(key) || !differs(key)) continue
        skipped.push(`Sheet "${after.name ?? id}": setting "${key}"`)
      }
    }

    // 3. Sheets the merge removed (the active sheet moves to one that stays first).
    const removed = [...currentIds].filter((id) => !targetOrder.includes(id))
    if (removed.length && removed.includes(workbook.getActiveSheet()?.getSheetId() ?? '')) activate(targetOrder.find((id) => !removed.includes(id)))
    for (const id of removed) {
      const params = { unitId, subUnitId: id, subUnitName: workbook.getSheetBySheetId(id)?.getName() ?? id }
      run({ id: RemoveSheetMutation.id, params }, (accessor) => ({ id: InsertSheetMutation.id, params: RemoveSheetUndoMutationFactory(accessor, params) }))
    }

    // 4. Plugin resources.
    const resourcesOf = (wb: MergeWorkbook) => new Map((wb.resources ?? []).filter((r) => r?.name && r.name !== BRANCHES_RESOURCE).map((r) => [r.name, r.data ?? '']))
    const before = resourcesOf(current)
    const after = resourcesOf(merged)
    const parse = (text: string | undefined) => {
      if (!text) return null
      try {
        return stable(JSON.parse(text))
      } catch {
        return text
      }
    }
    for (const name of new Set([...before.keys(), ...after.keys()])) {
      if (parse(before.get(name)) === parse(after.get(name))) continue
      run({ id: LOAD_RESOURCE_MUTATION, params: { unitId, key: name, data: after.get(name) ?? '' } }, { id: LOAD_RESOURCE_MUTATION, params: { unitId, key: name, data: before.get(name) ?? '' } })
    }

    // 5. Sheet order.
    for (let to = 0; to < targetOrder.length; to++) {
      const order = workbook.getSheetOrders()
      const from = order.indexOf(targetOrder[to])
      if (from < 0 || from === to) continue
      run({ id: SetWorksheetOrderMutation.id, params: { unitId, subUnitId: targetOrder[to], fromOrder: from, toOrder: to } }, { id: SetWorksheetOrderMutation.id, params: { unitId, subUnitId: targetOrder[to], fromOrder: to, toOrder: from } })
    }

    // 6. The caller's own changes in the same step (branch metadata).
    for (const step of extra) run(step.redo, step.undo)
    // Inserting sheets can make one of them active: stay on the sheet that was in view.
    activate(targetOrder.includes(activeBefore ?? '') ? activeBefore : targetOrder[0])
  } catch (error) {
    for (const step of [...done].reverse()) commands.syncExecuteCommand(step.undo.id, step.undo.params)
    activate(activeBefore)
    return { ok: false, item: null, mutations: 0, skipped, error: error instanceof Error ? error.message : String(error) }
  }
  if (!done.length) return { ok: true, item: null, mutations: 0, skipped }
  // Undo and redo end on the sheet that was in view (re-inserting a sheet would otherwise show it).
  const finalActive = workbook.getActiveSheet()?.getSheetId()
  const stay = (sheetId: string | undefined): Mutation[] => (sheetId ? [{ id: SetWorksheetActiveOperation.id, params: { unitId, subUnitId: sheetId } }] : [])
  const item = { unitID: unitId, undoMutations: [...done.map((s) => s.undo).reverse(), ...stay(activeBefore)], redoMutations: [...done.map((s) => s.redo), ...stay(finalActive)] }
  injector.get(IUndoRedoService).pushUndoRedo(item)
  nameUndoEntry(item, label)
  return { ok: true, item, mutations: done.length, skipped }
}

/** The open workbook's snapshot (for a merge's "ours"). */
export function workbookSnapshot(injector: Injector, unitId: string): IWorkbookData | null {
  return (injector.get(IUniverInstanceService).getUnit<Workbook>(unitId)?.save() as IWorkbookData | undefined) ?? null
}
