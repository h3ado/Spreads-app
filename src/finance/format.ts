/**
 * Finance formatting: number-format quick buttons and "Colour by type".
 *
 * Both change cell styles through one SetRangeValuesMutation per sheet, pushed as a
 * single undo step, so a multi-range selection is formatted (and undone) at once.
 * The mutation merges the style it is given into each cell's style, so only the
 * number format or the font colour changes.
 */
import type { ICellData, IMutationInfo, Injector, IRange, Nullable, Workbook, Worksheet } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, type ISetRangeValuesMutationParams } from '@univerjs/sheets'
import { tokenize } from '../audit/formula/parse'

export interface FinanceFormat {
  id: string
  label: string
  tooltip: string
  pattern: string
}

/** Excel's own patterns, so they export to .xlsx unchanged. */
export const FINANCE_FORMATS: FinanceFormat[] = [
  { id: 'accounting', label: 'Accounting $', tooltip: 'Accounting with a currency symbol: $ 1,234.00, ($ 1,234.00), $ -', pattern: '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)' },
  { id: 'accounting-plain', label: 'Accounting', tooltip: 'Accounting without a symbol: 1,234.00, (1,234.00), -', pattern: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)' },
  { id: 'thousands', label: 'Thousands (K)', tooltip: 'Thousands: 1,234,567 shows as 1,235K', pattern: '#,##0,"K"' },
  { id: 'millions', label: 'Millions (M)', tooltip: 'Millions: 1,234,567 shows as 1.2M', pattern: '#,##0.0,,"M"' },
  { id: 'multiple', label: 'Multiple (x)', tooltip: 'Multiples: 8.5 shows as 8.5x', pattern: '0.0"x"' },
  { id: 'percent', label: 'Percent 0.0%', tooltip: 'Percent with one decimal: 0.125 shows as 12.5%', pattern: '0.0%' },
  { id: 'negative-parens', label: 'Negatives (1,234)', tooltip: 'Whole numbers with negatives in parentheses: (1,234)', pattern: '#,##0_);(#,##0)' },
]

/** Font colours of the usual model convention. */
export const TYPE_COLOURS = {
  input: '#0000FF',
  formula: '#000000',
  link: '#008000',
} as const

export type CellKind = keyof typeof TYPE_COLOURS

/** Cells formatted at most in one go; larger selections are cut to the used part of the sheet. */
const MAX_CELLS = 250_000

/** What a cell is in the colour convention: a typed number (input), a formula, or a formula that reads another sheet (link). Null for text, empty cells and the rest. */
export function cellKind(cell: Nullable<ICellData>, formula: string | null): CellKind | null {
  if (formula) {
    // A reference token with a sheet prefix reads another sheet (or another workbook).
    const link = tokenize(formula).some((token) => token.kind === 'ref' && token.text.includes('!'))
    return link ? 'link' : 'formula'
  }
  if (!cell) return null
  return typeof cell.v === 'number' && cell.t !== 1 && cell.t !== 4 ? 'input' : null
}

/** The selection, or (with `expandSingle`) the used part of the sheet when the selection is one cell. Whole rows and columns are cut to the used area. */
export function targetRanges(worksheet: Worksheet, selection: IRange[], expandSingle = true): IRange[] {
  const used = worksheet.getCellMatrix().getDataRange()
  const usedRange: IRange = { startRow: 0, startColumn: 0, endRow: Math.max(0, used.endRow), endColumn: Math.max(0, used.endColumn) }
  const single = selection.length === 1 && selection[0].startRow === selection[0].endRow && selection[0].startColumn === selection[0].endColumn
  const ranges = !selection.length || (single && expandSingle) ? [usedRange] : selection
  // Whole rows and columns (anything longer than these) stop at the last used row or column.
  const clip = (start: number, end: number, usedEnd: number, limit: number) => (end - start + 1 > limit ? Math.max(start, Math.min(end, usedEnd)) : end)
  return ranges.map((range) => ({
    startRow: range.startRow,
    startColumn: range.startColumn,
    endRow: clip(range.startRow, range.endRow, usedRange.endRow, 5000),
    endColumn: clip(range.startColumn, range.endColumn, usedRange.endColumn, 200),
  }))
}

type CellValues = Record<number, Record<number, ICellData>>

function commit(injector: Injector, unitId: string, sheetId: string, cellValue: CellValues): boolean {
  if (!Object.keys(cellValue).length) return false
  const redo: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetId, cellValue }
  const undo = injector.invoke(SetRangeValuesUndoMutationFactory, redo)
  const commands = injector.get(ICommandService)
  if (!commands.syncExecuteCommand(SetRangeValuesMutation.id, redo)) return false
  injector.get(IUndoRedoService).pushUndoRedo({
    unitID: unitId,
    redoMutations: [{ id: SetRangeValuesMutation.id, params: redo } as IMutationInfo],
    undoMutations: [{ id: SetRangeValuesMutation.id, params: undo } as IMutationInfo],
  })
  return true
}

function sheetOf(injector: Injector, unitId: string, sheetId: string): { workbook: Workbook; worksheet: Worksheet } | null {
  const workbook = injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
  const worksheet = workbook?.getSheetBySheetId(sheetId)
  return workbook && worksheet ? { workbook, worksheet } : null
}

/** Applies a number format to ranges of one sheet as one undo step. Returns how many cells changed. */
export function applyNumberFormat(injector: Injector, unitId: string, sheetId: string, ranges: IRange[], pattern: string): number {
  const cellValue: CellValues = {}
  let count = 0
  for (const range of ranges) {
    for (let row = range.startRow; row <= range.endRow && count < MAX_CELLS; row++) {
      for (let column = range.startColumn; column <= range.endColumn && count < MAX_CELLS; column++) {
        ;(cellValue[row] ??= {})[column] = { s: { n: { pattern } } }
        count++
      }
    }
  }
  return commit(injector, unitId, sheetId, cellValue) ? count : 0
}

/**
 * Colours numbers typed in (inputs) blue, formulas black and formulas that read other
 * sheets green, over ranges of one sheet, as one undo step. Text and empty cells keep
 * their colour. Returns how many cells of each kind were coloured.
 */
export function colourByType(injector: Injector, unitId: string, sheetId: string, ranges: IRange[], formulaOf: (row: number, column: number) => string | null): Record<CellKind, number> {
  const counts: Record<CellKind, number> = { input: 0, formula: 0, link: 0 }
  const found = sheetOf(injector, unitId, sheetId)
  if (!found) return counts
  const cellValue: CellValues = {}
  let seen = 0
  for (const range of ranges) {
    for (let row = range.startRow; row <= range.endRow && seen < MAX_CELLS; row++) {
      for (let column = range.startColumn; column <= range.endColumn && seen < MAX_CELLS; column++) {
        seen++
        const cell = found.worksheet.getCellRaw(row, column)
        if (!cell) continue
        const kind = cellKind(cell, formulaOf(row, column))
        if (!kind) continue
        counts[kind]++
        ;(cellValue[row] ??= {})[column] = { s: { cl: { rgb: TYPE_COLOURS[kind] } } }
      }
    }
  }
  commit(injector, unitId, sheetId, cellValue)
  return counts
}
