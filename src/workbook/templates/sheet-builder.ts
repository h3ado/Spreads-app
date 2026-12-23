/**
 * Helpers for templates built in code: a worksheet from A1-addressed cells, a workbook from
 * sheets, the shared styles, and the extras a sheet can carry: dropdown lists, tick boxes and
 * number limits (data validation), conditional formats and floating drawings (charts, built in
 * template-charts.ts so this file stays small). Pure.
 *
 * Layout rules for a template (the background error checks, src/audit/errors/rules.ts, must
 * find nothing on a fresh one; e2e everyday-templates.spec.ts opens every template):
 *  - Headers next to a range that a function reads are text, never numbers or dates.
 *  - A number right beyond either end of a one-row or one-column range that a function reads
 *    is "omitted": keep totals a blank row away from data that other formulas also read.
 *  - A formula between two neighbours that share another pattern is "inconsistent": no odd
 *    formula inside a row of sums, and no A-B-A runs of sample formulas such as =TODAY()+n.
 *  - No text that looks like a number ("12", "50%") or like a date with a two-digit year.
 */
import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import { parseCell } from '../../io/a1'

export type Cell = string | number | { v?: string | number; f?: string; s?: IStyleData }

export const HEAD: IStyleData = { bl: 1, cl: { rgb: '#FFFFFF' }, bg: { rgb: '#4472C4' } }
export const TITLE: IStyleData = { bl: 1, fs: 18, cl: { rgb: '#44546A' } }
export const SUB: IStyleData = { it: 1, cl: { rgb: '#595959' } }
export const INPUT: IStyleData = { cl: { rgb: '#3F3F76' }, bg: { rgb: '#FFF2CC' } }
export const TOTAL: IStyleData = { bl: 1, bd: { t: { s: 1, cl: { rgb: '#4472C4' } }, b: { s: 7, cl: { rgb: '#4472C4' } } } }
export const LABEL: IStyleData = { bl: 1 }
export const KPI: IStyleData = { bl: 1, fs: 13, bg: { rgb: '#E2EFDA' } }
export const NOTE: IStyleData = { it: 1, cl: { rgb: '#595959' } }
export const SECTION: IStyleData = { bl: 1, fs: 12, cl: { rgb: '#1D6F42' }, bd: { b: { s: 1, cl: { rgb: '#1D6F42' } } } }
export const MONEY = '#,##0.00_);(#,##0.00)'
export const DATE = 'yyyy-mm-dd'
export const TIME = 'h:mm'

export const PCT: IStyleData = { n: { pattern: '0%' } }
export const PCT1: IStyleData = { n: { pattern: '0.0%' } }
export const NUM: IStyleData = { n: { pattern: '#,##0' } }
export const DEC: IStyleData = { n: { pattern: '0.00' } }
export const money = (s: IStyleData = {}): IStyleData => ({ ...s, n: { pattern: MONEY } })
export const dateIn: IStyleData = { ...INPUT, n: { pattern: DATE } }
export const dateOut: IStyleData = { n: { pattern: DATE } }
export const pctIn = (pattern = '0%'): IStyleData => ({ ...INPUT, n: { pattern } })

/** Conditional-format looks, as Excel's Good, Bad and Neutral cell styles (all pass 4.5:1). */
export const GOOD: IStyleData = { bg: { rgb: '#C6EFCE' }, cl: { rgb: '#006100' } }
export const BAD: IStyleData = { bg: { rgb: '#FFC7CE' }, cl: { rgb: '#9C0006' } }
export const WARN: IStyleData = { bg: { rgb: '#FFEB9C' }, cl: { rgb: '#9C5700' } }
/** Finished rows: grey and struck through. */
export const DONE: IStyleData = { cl: { rgb: '#595959' }, st: { s: 1 } }

/** Day serial numbers: 2026-01-01 is 46023 (2025-01-01 is 45658). */
export const JAN1 = 46023

/** Spreadsheet column letters: 0 → A, 26 → AA. */
export function col(n: number): string {
  let s = ''
  for (let x = n + 1; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s
  return s
}

/** A header row from `first` (column index) at `row`. */
export function header(cells: Record<string, Cell>, row: number, labels: string[], first = 0): void {
  labels.forEach((label, i) => (cells[`${col(first + i)}${row}`] = { v: label, s: HEAD }))
}

/** A string literal inside a formula ("" for each "). */
export const str = (text: string): string => `"${text.replace(/"/g, '""')}"`

export interface SheetRange { startRow: number; endRow: number; startColumn: number; endColumn: number }

/** "B5:D20" (or one cell) as a zero-based range. */
export function rangeOf(a1: string): SheetRange {
  const [from, to = from] = a1.split(':')
  const a = parseCell(from)!
  const b = parseCell(to)!
  return { startRow: Math.min(a.row, b.row), endRow: Math.max(a.row, b.row), startColumn: Math.min(a.column, b.column), endColumn: Math.max(a.column, b.column) }
}

/** A conditional format: where it applies and Univer's rule. */
export interface CfRule { range: string; rule: Record<string, unknown> }

/** Cells whose text is exactly `text`. */
export const textIs = (range: string, text: string, style: IStyleData): CfRule => ({ range, rule: { type: 'highlightCell', subType: 'text', operator: 'equal', value: text, style } })
/** Cells for which `formula` (written for the range's top-left cell, as in Excel) is true. */
export const formulaIs = (range: string, formula: string, style: IStyleData): CfRule => ({ range, rule: { type: 'highlightCell', subType: 'formula', value: formula, style } })
/** Cells whose number compares to `value`. */
export const numberIs = (range: string, operator: 'greaterThan' | 'greaterThanOrEqual' | 'lessThan' | 'lessThanOrEqual' | 'equal', value: number, style: IStyleData): CfRule => ({ range, rule: { type: 'highlightCell', subType: 'number', operator, value, style } })
/** A bar in each cell, from `min` to `max` (the range's own smallest and largest when left out). */
export const dataBar = (range: string, color = '#63BE7B', min?: number, max?: number): CfRule => ({
  range,
  rule: { type: 'dataBar', isShowValue: true, config: { min: min === undefined ? { type: 'min' } : { type: 'num', value: min }, max: max === undefined ? { type: 'max' } : { type: 'num', value: max }, isGradient: false, positiveColor: color, nativeColor: '#F8696B' } },
})
/** Two or three colours from the smallest value to the largest. */
export const colorScale = (range: string, colors: string[]): CfRule => ({
  range,
  rule: { type: 'colorScale', config: colors.map((color, index) => ({ index, color, value: index === 0 ? { type: 'min' } : index === colors.length - 1 ? { type: 'max' } : { type: 'percentile', value: 50 } })) },
})

/** A floating object on a sheet (a chart): anchored at a cell, sized in pixels. */
export interface Drawing { id: string; componentKey: string; data: unknown; description: string; at: string; width: number; height: number }

/** What a sheet carries besides its cells. */
export interface SheetExtras {
  /** Dropdown lists: the items, or a range to take them from ("=$K$5:$K$9", "=Team!$A$5:$A$14"). Strict lists refuse other entries. */
  lists?: Array<[range: string, items: string[] | string, strict?: boolean]>
  /** Tick boxes: the cell holds 1 when ticked. */
  checks?: string[]
  /** Whole numbers from min to max. */
  numbers?: Array<[range: string, min: number, max: number]>
  /** Conditional formats; the first wins where two set the same property. */
  formats?: CfRule[]
  drawings?: Drawing[]
}

const EXTRAS = new WeakMap<object, { extras: SheetExtras; widths: Record<number, number>; heights: Record<number, number> }>()

export function sheet(id: string, name: string, cells: Record<string, Cell>, widths: Record<number, number> = {}, frozen?: { rows: number; columns: number }, extras?: SheetExtras): Partial<IWorksheetData> {
  const cellData: Record<number, Record<number, ICellData>> = {}
  // Rows of large type (the title): Univer opens a row at its normal height, which cut the letters' tops off.
  const heights: Record<number, number> = {}
  let maxRow = 0
  let maxColumn = 0
  for (const [address, spec] of Object.entries(cells)) {
    const { row, column } = parseCell(address)!
    maxRow = Math.max(maxRow, row)
    maxColumn = Math.max(maxColumn, column)
    const cell: ICellData = {}
    const value = typeof spec === 'object' ? spec : { v: spec }
    if (value.f) cell.f = value.f
    else if (typeof value.v === 'number') {
      cell.v = value.v
      cell.t = 2
    } else if (value.v !== undefined) {
      cell.v = value.v
      cell.t = 1
    }
    if (typeof spec === 'object' && spec.s) cell.s = spec.s
    const size = (value.s as IStyleData | undefined)?.fs ?? 0
    if (size >= 16) heights[row] = Math.max(heights[row] ?? 0, Math.ceil(size * 1.7))
    ;(cellData[row] ??= {})[column] = cell
  }
  const columnData = Object.fromEntries(Object.entries(widths).map(([c, w]) => [c, { w }]))
  const built: Partial<IWorksheetData> = {
    id,
    name,
    rowCount: Math.max(100, maxRow + 50),
    columnCount: Math.max(26, maxColumn + 5),
    cellData,
    columnData,
    ...(Object.keys(heights).length ? { rowData: Object.fromEntries(Object.entries(heights).map(([r, h]) => [r, { h, ia: 0 }])) } : {}),
    ...(frozen ? { freeze: { xSplit: frozen.columns, ySplit: frozen.rows, startRow: frozen.rows, startColumn: frozen.columns } } : {}),
  }
  if (extras) EXTRAS.set(built, { extras, widths, heights })
  return built
}

/** Univer's defaults, which the templates keep: the pixel position of a drawing follows from them. */
const ROW_HEADER = 46
const COLUMN_HEADER = 20
const COLUMN_WIDTH = 88
const ROW_HEIGHT = 24

/** A drawing as Univer's SHEET_DRAWING_PLUGIN stores it (as the dashboard templates do). */
function floating(sheetId: string, drawing: Drawing, widths: Record<number, number>, heights: Record<number, number>) {
  const anchor = parseCell(drawing.at)!
  let left = ROW_HEADER
  for (let c = 0; c < anchor.column; c++) left += widths[c] ?? COLUMN_WIDTH
  let top = COLUMN_HEADER
  for (let r = 0; r < anchor.row; r++) top += heights[r] ?? ROW_HEIGHT
  const marker = (x: number, y: number) => {
    let column = 0
    let gx = x - ROW_HEADER
    while (gx >= (widths[column] ?? COLUMN_WIDTH)) gx -= widths[column++] ?? COLUMN_WIDTH
    let row = 0
    let gy = y - COLUMN_HEADER
    while (gy >= (heights[row] ?? ROW_HEIGHT)) gy -= heights[row++] ?? ROW_HEIGHT
    return { column, columnOffset: Math.round(gx), row, rowOffset: Math.round(gy) }
  }
  return {
    subUnitId: sheetId,
    drawingId: drawing.id,
    drawingType: 8,
    componentKey: drawing.componentKey,
    description: drawing.description,
    data: drawing.data,
    allowTransform: true,
    anchorType: '0',
    transform: { left, top, width: drawing.width, height: drawing.height, angle: 0, flipX: false, flipY: false },
    axisAlignSheetTransform: { from: marker(left, top), to: marker(left + drawing.width, top + drawing.height) },
  }
}

export function book(name: string, sheets: Array<Partial<IWorksheetData>>): Partial<IWorkbookData> {
  const validations: Record<string, unknown[]> = {}
  const formats: Record<string, unknown[]> = {}
  const drawings: Record<string, { data: Record<string, unknown>; order: string[] }> = {}
  for (const built of sheets) {
    const entry = EXTRAS.get(built)
    if (!entry) continue
    const id = built.id!
    const { extras, widths, heights } = entry
    const rules: unknown[] = []
    const uid = () => `dv-${id}-${rules.length + 1}`
    for (const [range, items, strict] of extras.lists ?? []) {
      rules.push({
        uid: uid(), type: 'list', ranges: [rangeOf(range)], formula1: typeof items === 'string' ? items : JSON.stringify(items), showDropDown: true, allowBlank: true,
        // 1 refuses other entries; 2 warns and lets them through (a category list the user may extend by typing).
        showErrorMessage: true, errorStyle: strict === false ? 2 : 1, error: strict === false ? 'This is not in the list.' : 'Pick one from the list.',
      })
    }
    for (const range of extras.checks ?? []) rules.push({ uid: uid(), type: 'checkbox', ranges: [rangeOf(range)] })
    for (const [range, min, max] of extras.numbers ?? []) {
      rules.push({ uid: uid(), type: 'whole', ranges: [rangeOf(range)], operator: 'between', formula1: String(min), formula2: String(max), allowBlank: true, showErrorMessage: true, errorStyle: 1, error: `Enter a whole number from ${min} to ${max}.` })
    }
    if (rules.length) validations[id] = rules
    if (extras.formats?.length) formats[id] = extras.formats.map((format, i) => ({ cfId: `cf-${id}-${i + 1}`, ranges: [rangeOf(format.range)], stopIfTrue: false, rule: format.rule }))
    if (extras.drawings?.length) {
      drawings[id] = { data: Object.fromEntries(extras.drawings.map((d) => [d.id, floating(id, d, widths, heights)])), order: extras.drawings.map((d) => d.id) }
    }
  }
  const resources = [
    ...(Object.keys(validations).length ? [{ name: 'SHEET_DATA_VALIDATION_PLUGIN', data: JSON.stringify(validations) }] : []),
    ...(Object.keys(formats).length ? [{ name: 'SHEET_CONDITIONAL_FORMATTING_PLUGIN', data: JSON.stringify(formats) }] : []),
    ...(Object.keys(drawings).length ? [{ name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify(drawings) }] : []),
  ]
  return {
    name,
    sheetOrder: sheets.map((s) => s.id!),
    sheets: Object.fromEntries(sheets.map((s) => [s.id!, s])) as IWorkbookData['sheets'],
    ...(resources.length ? { resources } : {}),
  }
}
