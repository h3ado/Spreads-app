/**
 * Lets stored references follow inserted and deleted rows and columns, renamed
 * and deleted sheets, inside the same undo step as the change itself.
 *
 * It hooks Univer's command interceptor (the mechanism Univer's own formula,
 * validation and hyperlink references use): when an insert/remove row/column,
 * rename-sheet or remove-sheet command runs, `handler` returns the feature's
 * resource mutations (new value, and the old value for undo). They are executed
 * with the structural mutation and pushed onto the same undo entry, so undo and
 * redo move references back and forth exactly, including ones a deletion made
 * invalid. They are ordinary feature mutations, so collaboration sends them like
 * any other edit; a remote client applies the structural mutation and the
 * resource mutation as received (mutations, not commands, never reach the
 * interceptor), so nothing is recomputed or applied twice.
 */
import type { ICommandInfo, IDisposable, IMutationInfo, Injector, Workbook } from '@univerjs/presets'
import { IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { SheetInterceptorService } from '@univerjs/sheets'
import type { InsertRemove } from './ref-shift'

export type StructureEvent =
  | (InsertRemove & { unitId: string })
  | { kind: 'rename'; unitId: string; sheetId: string; oldName: string; newName: string }
  | { kind: 'remove-sheet'; unitId: string; sheetId: string; name: string }

export interface FollowMutations {
  redos: IMutationInfo[]
  undos: IMutationInfo[]
}

const AXIS_COMMANDS: Record<string, Pick<InsertRemove, 'kind' | 'axis'>> = {
  'sheet.command.insert-row': { kind: 'insert', axis: 'row' },
  'sheet.command.insert-col': { kind: 'insert', axis: 'column' },
  'sheet.command.remove-row': { kind: 'remove', axis: 'row' },
  'sheet.command.remove-col': { kind: 'remove', axis: 'column' },
}

interface RangeParams {
  unitId?: string
  subUnitId?: string
  range?: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  name?: string
}

/** The structural change a command makes, or null for any other command. */
export function structureEvent(command: ICommandInfo, instances: IUniverInstanceService): StructureEvent | null {
  const params = (command.params ?? {}) as RangeParams
  const axis = AXIS_COMMANDS[command.id]
  const isRename = command.id === 'sheet.command.set-worksheet-name'
  const isRemoveSheet = command.id === 'sheet.command.remove-sheet'
  if (!axis && !isRename && !isRemoveSheet) return null
  const workbook = (params.unitId ? instances.getUnit<Workbook>(params.unitId, UniverInstanceType.UNIVER_SHEET) : instances.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)) ?? null
  if (!workbook) return null
  const unitId = workbook.getUnitId()
  const sheet = params.subUnitId ? workbook.getSheetBySheetId(params.subUnitId) : workbook.getActiveSheet()
  if (!sheet) return null
  const sheetId = sheet.getSheetId()
  if (isRename) {
    if (typeof params.name !== 'string' || params.name === sheet.getName()) return null
    return { kind: 'rename', unitId, sheetId, oldName: sheet.getName(), newName: params.name }
  }
  if (isRemoveSheet) return { kind: 'remove-sheet', unitId, sheetId, name: sheet.getName() }
  if (!params.range) return null
  const [at, last] = axis.axis === 'row' ? [params.range.startRow, params.range.endRow] : [params.range.startColumn, params.range.endColumn]
  if (!(at >= 0) || !(last >= at)) return null
  return { ...axis, unitId, sheetId, at, count: last - at + 1 }
}

/**
 * Registers `handler` with the command interceptor. The sheets plugin creates the
 * interceptor service with the first workbook, so registration waits for one if needed.
 */
export function followStructure(injector: Injector, handler: (event: StructureEvent) => FollowMutations | null): IDisposable {
  const instances = injector.get(IUniverInstanceService)
  const disposables: IDisposable[] = []
  let registered = false
  const register = () => {
    if (registered || !injector.has(SheetInterceptorService)) return
    registered = true
    disposables.push(injector.get(SheetInterceptorService).interceptCommand({
      getMutations: (command) => {
        const empty = { redos: [], undos: [] }
        const event = structureEvent(command, instances)
        if (!event) return empty
        try {
          return handler(event) ?? empty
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
