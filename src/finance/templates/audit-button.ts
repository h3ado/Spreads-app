/**
 * The "Audit this model" button the valuation builders put on their sheets: a form-control button
 * (src/objects) whose action is the Audit Model command (Formulas › AI Review › Audit Model,
 * src/ai/index.ts `AUDIT_MODEL_COMMAND`). Inserted with the objects controller's own insert, so it
 * joins the build's undo step and saves with the workbook like any other control.
 */
import type { FUniver } from '@univerjs/presets'
import { createControl } from '../../objects/model'
import type { AuditButtonInserter } from './valuation-kit'

const ROW_HEADER = 46
const COLUMN_HEADER = 20

export function auditButtonInserter(api: FUniver): AuditButtonInserter {
  return async ({ unitId, sheetId, row, column, caption, command }) => {
    const { loadObjectsController } = await import('../../objects')
    const controller = await loadObjectsController()
    const sheet = api.getWorkbook(unitId)?.getSheetBySheetId(sheetId)?.getSheet()
    if (!controller || !sheet) return false
    let left = ROW_HEADER
    for (let c = 0; c < column; c++) left += sheet.getColumnWidth(c)
    let top = COLUMN_HEADER
    for (let r = 0; r < row; r++) top += sheet.getRowHeight(r)
    const spec = { ...createControl('button', caption), label: caption, macro: command }
    return controller.insert(spec, { left, top: top - 4, width: 150, height: 30 }, { sheetId, select: false }) !== null
  }
}
