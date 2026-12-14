/**
 * The Univer side of the reference mover (src/refs/mover.ts): turns the commands that
 * change a workbook's structure into `RefChange`s, and lets a feature answer with the
 * mutations that keep its stored references right, in the SAME undo step.
 *
 * Hook: Univer's command interceptor (`SheetInterceptorService.interceptCommand`), the
 * mechanism Univer's own reference-range service (`RefRangeService`), formulas, data
 * validation and conditional formatting use. The interceptor runs before the command's
 * own mutations, so names and positions are read as they were; the feature's redo/undo
 * mutations are executed with the structural mutation and pushed onto the same undo
 * entry, so Ctrl+Z restores both. A collaborator receives the structural mutation and the
 * feature mutation as ordinary mutations (mutations never reach the interceptor), so
 * nothing is worked out twice.
 *
 * Commands followed: insert/remove rows and columns, move rows/columns, move range
 * (cut and paste), insert cells shifting down/right, delete cells shifting up/left,
 * reorder (sort), rename sheet, remove sheet, rename table (table settings), and
 * typing a new column name over a table header. Cell shifts and reorders use Univer's
 * own rules (`handleDefaultRangeChangeWithEffectRefCommands`), so stored references
 * move exactly as Univer's own reference ranges do.
 *
 * src/util/follow-structure.ts is the older, narrower form of this (inserts, removals,
 * renames) still used by risk, Solver, what-if and linked data.
 */
import type { ICommandInfo, IDisposable, IMutationInfo, Injector, Workbook } from '@univerjs/presets'
import { IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { handleDefaultRangeChangeWithEffectRefCommands, SheetInterceptorService } from '@univerjs/sheets'
import { editsOf, headerRenames } from '../tables/header-renames'
import { tableLayout } from '../tables/layout'
import type { Area, MoverContext, RefChange } from './mover'

export interface FollowMutations {
  redos: IMutationInfo[]
  undos: IMutationInfo[]
}

export interface RefChangeEvent {
  unitId: string
  workbook: Workbook
  /** In order; usually one. */
  changes: RefChange[]
  /** How references are read, with unqualified ones belonging to `homeSheetId`. */
  context(homeSheetId: string | null): MoverContext
}

const AXIS: Record<string, { kind: 'insert' | 'remove'; axis: 'row' | 'column' }> = {
  'sheet.command.insert-row': { kind: 'insert', axis: 'row' },
  'sheet.command.insert-col': { kind: 'insert', axis: 'column' },
  'sheet.command.remove-row': { kind: 'remove', axis: 'row' },
  'sheet.command.remove-col': { kind: 'remove', axis: 'column' },
}
const MOVE_LINES: Record<string, 'row' | 'column'> = {
  'sheet.command.move-rows': 'row',
  'sheet.command.move-cols': 'column',
}
const MOVE_RANGE = 'sheet.command.move-range'
/** Cell moves worked out by Univer's reference-range rules. */
const CELL_SHIFTS = new Set([
  'sheet.command.insert-range-move-down',
  'sheet.command.insert-range-move-right',
  'sheet.command.delete-range-move-up',
  'sheet.command.delete-range-move-left',
  'sheet.command.reorder-range',
])
const RENAME_SHEET = 'sheet.command.set-worksheet-name'
const REMOVE_SHEET = 'sheet.command.remove-sheet'
const SET_TABLE_CONFIG = 'sheet.command.set-table-config'
const SET_RANGE_VALUES = 'sheet.command.set-range-values'

interface Params {
  unitId?: string
  subUnitId?: string
  range?: Area
  fromRange?: Area
  toRange?: Area
  name?: string
  tableId?: string
  oldTableName?: string
  cellValue?: Record<string, Record<string, unknown>>
}

const isArea = (value: unknown): value is Area => {
  const a = value as Area | undefined
  return !!a && [a.startRow, a.endRow, a.startColumn, a.endColumn].every((n) => Number.isInteger(n) && n >= 0) && a.endRow >= a.startRow && a.endColumn >= a.startColumn
}

/** The structural changes a command makes (empty for any other command). */
export function refChangesOf(command: ICommandInfo, instances: IUniverInstanceService): { unitId: string; workbook: Workbook; changes: RefChange[] } | null {
  const id = command.id
  const params = (command.params ?? {}) as Params
  const relevant = AXIS[id] || MOVE_LINES[id] || id === MOVE_RANGE || CELL_SHIFTS.has(id) || id === RENAME_SHEET || id === REMOVE_SHEET || id === SET_TABLE_CONFIG || id === SET_RANGE_VALUES
  if (!relevant) return null
  const workbook = (params.unitId ? instances.getUnit<Workbook>(params.unitId, UniverInstanceType.UNIVER_SHEET) : instances.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)) ?? null
  if (!workbook) return null
  const unitId = workbook.getUnitId()
  const sheet = params.subUnitId ? workbook.getSheetBySheetId(params.subUnitId) : workbook.getActiveSheet()
  const sheetId = sheet?.getSheetId()
  const out = (changes: RefChange[]) => (changes.length ? { unitId, workbook, changes } : null)

  if (AXIS[id]) {
    if (!sheetId || !isArea(params.range)) return null
    const { kind, axis } = AXIS[id]
    const [at, last] = axis === 'row' ? [params.range.startRow, params.range.endRow] : [params.range.startColumn, params.range.endColumn]
    return out([{ kind, axis, sheetId, at, count: last - at + 1 }])
  }
  if (MOVE_LINES[id]) {
    if (!sheetId || !isArea(params.fromRange) || !params.toRange) return null
    const axis = MOVE_LINES[id]
    // Univer moves the selected rows (`range`, when given) starting at `fromRange`.
    const from = isArea(params.range) ? params.range : params.fromRange
    const [at, last, to] = axis === 'row' ? [from.startRow, from.endRow, params.toRange.startRow] : [from.startColumn, from.endColumn, params.toRange.startColumn]
    if (!Number.isInteger(to) || to < 0 || (to >= at && to <= last + 1)) return null
    return out([{ kind: 'move', axis, sheetId, at, count: last - at + 1, to }])
  }
  if (id === MOVE_RANGE) {
    if (!sheetId || !isArea(params.fromRange) || !isArea(params.toRange)) return null
    return out([{ kind: 'move-range', sheetId, from: { ...params.fromRange }, to: { ...params.toRange } }])
  }
  if (CELL_SHIFTS.has(id)) {
    if (!sheetId) return null
    const info = { id, params: command.params }
    return out([{
      kind: 'cells',
      sheetId,
      map: (area) => {
        const next = handleDefaultRangeChangeWithEffectRefCommands({ ...area }, info as ICommandInfo)
        return next && isArea(next) ? { startRow: next.startRow, endRow: next.endRow, startColumn: next.startColumn, endColumn: next.endColumn } : next ? area : null
      },
    }])
  }
  if (id === RENAME_SHEET) {
    if (!sheet || typeof params.name !== 'string' || params.name === sheet.getName()) return null
    return out([{ kind: 'rename-sheet', sheetId: sheet.getSheetId(), oldName: sheet.getName(), newName: params.name }])
  }
  if (id === REMOVE_SHEET) {
    if (!sheet) return null
    return out([{ kind: 'remove-sheet', sheetId: sheet.getSheetId(), name: sheet.getName() }])
  }
  const layout = tableLayout().tables.filter((table) => table.unitId === unitId)
  if (id === SET_TABLE_CONFIG) {
    const name = params.name
    const old = params.oldTableName ?? layout.find((table) => table.id === params.tableId)?.name
    if (typeof name !== 'string' || !name || !old || name === old) return null
    return out([{ kind: 'rename-table', oldName: old, newName: name }])
  }
  // SET_RANGE_VALUES: a new name typed over a table's header cell.
  if (!sheetId || !params.cellValue) return null
  const onSheet = layout.filter((table) => table.sheetId === sheetId)
  if (!onSheet.length) return null
  return out(headerRenames(onSheet, editsOf(params.cellValue)).map((rename) => ({ kind: 'rename-column', table: rename.table.name, oldName: rename.old, newName: rename.name })))
}

/** The context to read references of a workbook by. */
export function contextOf(workbook: Workbook, homeSheetId: string | null): MoverContext {
  return { homeSheetId, sheets: workbook.getSheets().map((sheet) => ({ id: sheet.getSheetId(), name: sheet.getName() })) }
}

/**
 * Registers `handler` with the command interceptor: for every structural change it may
 * return mutations (new state, and the old state for undo) that join the change's undo
 * step. The sheets plugin creates the interceptor with the first workbook, so registration
 * waits for one if needed.
 */
export function followReferences(injector: Injector, handler: (event: RefChangeEvent) => FollowMutations | null): IDisposable {
  const instances = injector.get(IUniverInstanceService)
  const disposables: IDisposable[] = []
  let registered = false
  const register = () => {
    if (registered || !injector.has(SheetInterceptorService)) return
    registered = true
    disposables.push(injector.get(SheetInterceptorService).interceptCommand({
      getMutations: (command) => {
        const empty = { redos: [], undos: [] }
        try {
          const found = refChangesOf(command, instances)
          if (!found) return empty
          const { workbook } = found
          return handler({ ...found, context: (home) => contextOf(workbook, home) }) ?? empty
        } catch (error) {
          console.warn('[references] could not follow the change:', error)
          return empty
        }
      },
    }))
  }
  register()
  if (!registered) {
    const subscription = instances.getTypeOfUnitAdded$(UniverInstanceType.UNIVER_SHEET).subscribe(() => register())
    disposables.push({ dispose: () => subscription.unsubscribe() })
  }
  return { dispose: () => disposables.splice(0).forEach((d) => d.dispose()) }
}
