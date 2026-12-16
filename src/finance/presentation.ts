/**
 * Finance › Number Format › Presentation Style: one click that makes a block of
 * figures look like a board or investor table, as ONE undo step:
 *
 * - one font (Arial 10) for the whole block, so it prints with the PDF's Helvetica;
 * - the first row is the header: bold on a light shaded fill with a rule under it;
 * - rows whose label says "total" are bold with a rule above, and the last of them
 *   is double-underlined (bottom double border), the accounting convention;
 * - numbers that still show as General get the whole-number style with negatives in
 *   parentheses and zero as "-" (`#,##0_);(#,##0);"-"_)`); cells with a format of
 *   their own (percentages, dates, scaled presets) keep it;
 * - gridlines off on screen and in print, and the block becomes the print area when
 *   the sheet has none.
 *
 * `planPresentationStyle` is pure over a cell reader, so tests can check it without
 * a grid; `applyPresentationStyle` writes it through Univer mutations.
 */
import type { ICellData, IMutationInfo, Injector, IRange, IStyleData, Nullable, Workbook } from '@univerjs/presets'
import { IUndoRedoService, ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, ToggleGridlinesMutation, type ISetRangeValuesMutationParams } from '@univerjs/sheets'
import { areaRef, type PrintSettings } from '../print/model'
import { SET_PRINT_SETTINGS_MUTATION } from '../print/store'

export const PRESENTATION_FONT = 'Arial'
export const PRESENTATION_SIZE = 10
export const HEADER_FILL = '#D9E1F2'
export const RULE_COLOUR = '#000000'
export const PRESENTATION_NUMBER = '#,##0_);(#,##0);"-"_)'

type Border = { s: number; cl: { rgb: string } }
const THIN: Border = { s: 1, cl: { rgb: RULE_COLOUR } }
const DOUBLE: Border = { s: 7, cl: { rgb: RULE_COLOUR } }

export interface PresentationReader {
  /** Raw cell (value and type) or null. */
  cell(row: number, column: number): Nullable<ICellData>
  /** The cell's own style (merged with nothing). */
  style(row: number, column: number): Nullable<IStyleData>
}

export interface PresentationPlan {
  /** Style patches per cell (merged into each cell's style). */
  cells: Record<number, Record<number, ICellData>>
  headerRow: number | null
  totalRows: number[]
  numbersFormatted: number
}

const isGeneral = (pattern: string | undefined) => !pattern || /^general$/i.test(pattern.trim())

function rowLabel(reader: PresentationReader, row: number, range: IRange): string {
  for (let c = range.startColumn; c <= range.endColumn; c++) {
    const v = reader.cell(row, c)?.v
    if (typeof v === 'string' && v.trim()) return v
  }
  return ''
}

/** Rows that hold a total: a text label in the row says "total" (Total revenue, Subtotal, Net total…). */
export function isTotalLabel(label: string): boolean {
  return /\b(sub)?totals?\b/i.test(label)
}

export function planPresentationStyle(reader: PresentationReader, range: IRange): PresentationPlan {
  const cells: PresentationPlan['cells'] = {}
  const patch = (row: number, column: number, style: IStyleData) => {
    const at = ((cells[row] ??= {})[column] ??= { s: {} })
    at.s = { ...(at.s as IStyleData), ...style }
  }
  // The header: the first row, when it has text and is not a row of numbers.
  let headerRow: number | null = null
  {
    let texts = 0
    let numbers = 0
    for (let c = range.startColumn; c <= range.endColumn; c++) {
      const cell = reader.cell(range.startRow, c)
      if (typeof cell?.v === 'string' && cell.v.trim()) texts++
      else if (typeof cell?.v === 'number') numbers++
    }
    if (texts > 0 && texts >= numbers && range.endRow > range.startRow) headerRow = range.startRow
  }
  const totalRows: number[] = []
  for (let r = range.startRow; r <= range.endRow; r++) if (r !== headerRow && isTotalLabel(rowLabel(reader, r, range))) totalRows.push(r)
  const lastTotal = totalRows.at(-1)
  let numbersFormatted = 0
  const borderOf = (row: number, column: number) => ({ ...(reader.style(row, column)?.bd ?? {}) }) as Record<string, unknown>
  for (let r = range.startRow; r <= range.endRow; r++) {
    for (let c = range.startColumn; c <= range.endColumn; c++) {
      patch(r, c, { ff: PRESENTATION_FONT, fs: PRESENTATION_SIZE })
      const cell = reader.cell(r, c)
      const own = reader.style(r, c)
      if (typeof cell?.v === 'number' && cell.t !== 1 && isGeneral(own?.n?.pattern)) {
        patch(r, c, { n: { pattern: PRESENTATION_NUMBER } })
        numbersFormatted++
      }
      if (r === headerRow) patch(r, c, { bl: 1, bg: { rgb: HEADER_FILL }, bd: { ...borderOf(r, c), b: THIN } as IStyleData['bd'] })
      else if (totalRows.includes(r)) patch(r, c, { bl: 1, bd: { ...borderOf(r, c), t: THIN, ...(r === lastTotal ? { b: DOUBLE } : {}) } as IStyleData['bd'] })
    }
  }
  return { cells, headerRow, totalRows, numbersFormatted }
}

export interface PresentationResult extends PresentationPlan {
  range: IRange
  printArea: string | null
}

/**
 * Applies the plan to one sheet, plus gridlines off (screen and print) and the print
 * area (only when the sheet has none), as one undo step.
 */
export function applyPresentationStyle(injector: Injector, unitId: string, sheetId: string, range: IRange, print: { current: PrintSettings | null } | null): PresentationResult | null {
  const workbook = injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
  const worksheet = workbook?.getSheetBySheetId(sheetId)
  if (!workbook || !worksheet) return null
  const styles = workbook.getStyles()
  const plan = planPresentationStyle({
    cell: (row, column) => worksheet.getCellRaw(row, column),
    style: (row, column) => styles.getStyleByCell(worksheet.getCellRaw(row, column)),
  }, range)
  const redo: IMutationInfo[] = []
  const undo: IMutationInfo[] = []
  const valueRedo: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetId, cellValue: plan.cells }
  redo.push({ id: SetRangeValuesMutation.id, params: valueRedo })
  undo.push({ id: SetRangeValuesMutation.id, params: injector.invoke(SetRangeValuesUndoMutationFactory, valueRedo) })
  const shown = worksheet.getConfig().showGridlines ?? 1
  if (shown) {
    redo.push({ id: ToggleGridlinesMutation.id, params: { unitId, subUnitId: sheetId, showGridlines: 0 } })
    undo.push({ id: ToggleGridlinesMutation.id, params: { unitId, subUnitId: sheetId, showGridlines: shown } })
  }
  let printArea: string | null = null
  if (print) {
    const before = print.current
    const next: PrintSettings = { ...(before ?? {}) }
    delete next.gridLines
    if (!next.printArea?.length) next.printArea = [printArea = areaRef(range)]
    if (JSON.stringify(next) !== JSON.stringify(before ?? {})) {
      redo.push({ id: SET_PRINT_SETTINGS_MUTATION, params: { unitId, subUnitId: sheetId, settings: next } })
      undo.push({ id: SET_PRINT_SETTINGS_MUTATION, params: { unitId, subUnitId: sheetId, settings: before } })
    }
  }
  const commands = injector.get(ICommandService)
  for (const mutation of redo) {
    if (!commands.syncExecuteCommand(mutation.id, mutation.params)) return null
  }
  injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, redoMutations: redo, undoMutations: undo.reverse() })
  return { ...plan, range, printArea }
}
