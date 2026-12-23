/**
 * The height of a new row, as in Excel: that of the row above when someone set it, otherwise the
 * normal height. Univer copies the height of the row the new one is inserted above (or below), so a
 * row over a paragraph of wrapped text came out as tall as the paragraph, and stayed so.
 */
import { getSheetCommandTarget, type IInsertRowMutationParams, InsertRowByRangeCommand, InsertRowMutation } from '@univerjs/sheets'
import { type FUniver, ICommandService, type IDisposable, IUniverInstanceService, type Univer } from '@univerjs/presets'

export function installInsertRowHeight({ univer }: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = univer.__getInjector()
  let inserting = false
  const before: IDisposable = injector.get(ICommandService).beforeCommandExecuted((command) => {
    if (command.id === InsertRowByRangeCommand.id) inserting = true
    if (command.id !== InsertRowMutation.id || !inserting) return
    // Only the insertion itself: undoing a deletion brings the deleted rows' own heights.
    inserting = false
    const params = command.params as IInsertRowMutationParams
    const sheet = getSheetCommandTarget(injector.get(IUniverInstanceService), params)?.worksheet
    const above = sheet?.getRowManager().getRow(params.range.startRow - 1)
    const set = above?.h !== undefined && (above.ia === 0 || above.ah === undefined)
    if (set) params.rowInfo = Array.from({ length: params.range.endRow - params.range.startRow + 1 }, () => ({ h: above.h, ia: 0, hd: 0 })) as IInsertRowMutationParams['rowInfo']
    else delete params.rowInfo
  })
  return () => before.dispose()
}
