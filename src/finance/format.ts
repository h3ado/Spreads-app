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
import { INPUT_FONT } from './convention'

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

/** A preset of Finance › Number Format › More Formats (presentation output). */
export interface FormatPreset extends FinanceFormat {
  group: 'Scale' | 'Negatives' | 'Ratios' | 'Currency'
  /** Shown after applying (e.g. a reminder to label the header). */
  note?: string
}

/**
 * Presentation presets, all plain Excel patterns (they export to .xlsx unchanged):
 * scaled values keep their underlying number and only show divided (a comma after
 * the digits divides by 1,000 each), negatives in parentheses with the positive
 * section padded by `_)` so digits line up, zero as "-".
 *
 * Basis points: Excel formats cannot multiply, so `bps` shows a number that is
 * already in basis points (25 → "25 bps"); a percentage such as 0.25% must be
 * converted first (=A1*10000). Documented here rather than hidden in a command.
 */
export const FORMAT_PRESETS: FormatPreset[] = [
  { group: 'Scale', id: 'thousands-k', label: 'Thousands (1,235K)', tooltip: 'Thousands with a K: 1,234,567 shows as 1,235K, negatives as (1,235K)', pattern: '#,##0,"K"_);(#,##0,"K");"-"_)' },
  { group: 'Scale', id: 'thousands-000s', label: 'Thousands, $000s style (1,235)', tooltip: 'Thousands without a suffix, as in accounts "in $000s": 1,234,567 shows as 1,235. Label the header "(in 000s)".', pattern: '#,##0,_);(#,##0,);"-"_)', note: 'Values now show in thousands: label the header "(in 000s)".' },
  { group: 'Scale', id: 'millions-m', label: 'Millions (1.2M)', tooltip: 'Millions with an M: 1,234,567 shows as 1.2M, negatives as (1.2M)', pattern: '#,##0.0,,"M"_);(#,##0.0,,"M");"-"_)' },
  { group: 'Scale', id: 'millions-plain', label: 'Millions, $m style (1.2)', tooltip: 'Millions without a suffix: 1,234,567 shows as 1.2. Label the header "(in millions)".', pattern: '#,##0.0,,_);(#,##0.0,,);"-"_)', note: 'Values now show in millions: label the header "(in millions)".' },
  { group: 'Scale', id: 'billions-b', label: 'Billions (1.2B)', tooltip: 'Billions with a B: 1,234,567,890 shows as 1.2B', pattern: '#,##0.0,,,"B"_);(#,##0.0,,,"B");"-"_)' },
  { group: 'Negatives', id: 'neg-black', label: '(1,234) black', tooltip: 'Whole numbers, negatives in black parentheses, zero as -', pattern: '#,##0_);(#,##0);"-"_)' },
  { group: 'Negatives', id: 'neg-red', label: '(1,234) red', tooltip: 'Whole numbers, negatives in red parentheses, zero as -', pattern: '#,##0_);[Red](#,##0);"-"_)' },
  { group: 'Negatives', id: 'neg-black-1dp', label: '(1,234.5) black', tooltip: 'One decimal, negatives in black parentheses, zero as -', pattern: '#,##0.0_);(#,##0.0);"-"_)' },
  { group: 'Negatives', id: 'neg-red-1dp', label: '(1,234.5) red', tooltip: 'One decimal, negatives in red parentheses, zero as -', pattern: '#,##0.0_);[Red](#,##0.0);"-"_)' },
  { group: 'Ratios', id: 'multiple-x', label: 'Multiple (8.5x)', tooltip: 'Multiples such as EV/EBITDA: 8.5 shows as 8.5x, negatives as (2.0x)', pattern: '0.0"x"_);(0.0"x");"-"_)' },
  { group: 'Ratios', id: 'bps', label: 'Basis points (25 bps)', tooltip: 'For values already in basis points: 25 shows as 25 bps. A format cannot multiply, so convert a percentage first (=A1*10000).', pattern: '#,##0" bps";-#,##0" bps";"0 bps"' },
  { group: 'Ratios', id: 'pct-signed', label: 'Percent with sign (+5.3%)', tooltip: 'Changes with a sign: 0.0525 shows as +5.3%, -0.0525 as -5.3%', pattern: '+0.0%;-0.0%;0.0%' },
  ...(['USD', 'EUR', 'GBP', 'CHF', 'CAD', 'AUD'] as const).map((code) => ({
    group: 'Currency' as const, id: `iso-${code.toLowerCase()}`, label: `${code} 1,234.00`, tooltip: `Currency with the ISO code: ${code} 1,234.00, negatives as (${code} 1,234.00)`,
    pattern: `"${code} "#,##0.00_);("${code} "#,##0.00);"${code} -"_)`,
  })),
  { group: 'Currency', id: 'iso-jpy', label: 'JPY 1,234', tooltip: 'Yen with the ISO code, no decimals: JPY 1,234, negatives as (JPY 1,234)', pattern: '"JPY "#,##0_);("JPY "#,##0);"JPY -"_)' },
]

/** A preset or a quick-button format by id. */
export function formatById(id: string): FinanceFormat | FormatPreset | null {
  return FINANCE_FORMATS.find((f) => f.id === id) ?? FORMAT_PRESETS.find((f) => f.id === id) ?? null
}

/** Font colours of the usual model convention. */
export const TYPE_COLOURS = {
  input: INPUT_FONT,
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
