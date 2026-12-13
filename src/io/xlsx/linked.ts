import { LINKED_RESOURCE, readLinkedState, parseCellKey, isLinkedValue } from '../../linked/model'
import { fromExcelFieldValues, toExcelFieldValues } from '../../linked/rewrite'
import type { ICellData } from '@univerjs/presets'
import type { ExportContext, ImportContext } from './context'

/**
 * Linked data types (Stocks, Geography; src/linked) in .xlsx files.
 *
 * Excel keeps the entities in rich-value parts (`xl/richData/*`), which this app
 * neither writes nor reads yet. On export a linked cell is written as its text
 * ("Microsoft Corp (XNAS:MSFT)", "France") and the export report says Excel will
 * see plain text; a formula using the dot syntax is written the way Excel stores
 * it, `_FV(A2,"Price")`, with its last value cached. On import `_FV(...)` becomes
 * the dot form again (`A2.Price`); the cells it reads come in as text, so the
 * formulas show #VALUE! until those cells are converted again (Data > Stocks /
 * Geography), which the import report says.
 */

/** The formula text written to the file for a formula typed with dot syntax. */
export const linkedFormulaOut = (formula: string): string => toExcelFieldValues(formula)

export function exportLinkedData(ctx: ExportContext): void {
  const state = readLinkedState(ctx.resources[LINKED_RESOURCE])
  let count = 0
  for (const sheet of ctx.sheets) {
    for (const [key, entity] of Object.entries(state.sheets[sheet.id] ?? {})) {
      const at = parseCellKey(key)
      if (at && isLinkedValue(entity, sheet.data.cellData?.[at.row]?.[at.column]?.v)) count++
    }
  }
  if (count) ctx.report.approximated('Linked data types', `${count} linked data cell${count === 1 ? '' : 's'} saved as text; Excel will not see them as Stocks/Geography`)
}

export function importLinkedData(ctx: ImportContext): void {
  let count = 0
  for (const sheet of ctx.sheets) {
    for (const row of Object.values(sheet.data.cellData ?? {})) {
      for (const cell of Object.values((row ?? {}) as Record<string, ICellData | null | undefined>)) {
        if (!cell || typeof cell.f !== 'string' || !/_FV\s*\(/i.test(cell.f)) continue
        cell.f = fromExcelFieldValues(cell.f)
        count++
      }
    }
  }
  if (count) {
    ctx.report.approximated('Linked data types', `${count} formula${count === 1 ? '' : 's'} read fields of Stocks/Geography cells (=A2.Price); those cells came in as text, so the formulas show #VALUE! until the cells are converted again with Data > Stocks or Data > Geography`)
  }
}
