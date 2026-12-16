/**
 * Write tools. A call never changes the workbook by itself: `prepareChange` checks
 * the input and describes the change in plain words (with a cell-by-cell before and
 * after for writes) so the user can approve it, and `applyChanges` makes the
 * approved ones as one undo step. Everything goes through Univer's facade and
 * commands, so undo, the unsaved-changes mark and collaboration see normal edits.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import type { FRange, FWorksheet } from '@univerjs/sheets/facade'
import { BorderStyleTypes, BorderType, IUndoRedoService } from '@univerjs/presets'
import { type A1Range, cellAddress, columnIndex, formatRange, parseA1, rangeSize } from '../a1'
import type { CellPosition, SheetRange } from './features'
import type { ToolContext } from './read'
import type { WriteToolName } from './schemas'
import { a1, activeWorkbook, type CellScalar, readCell, resolveRange, sheetByName, spillsOf, ToolError } from './workbook'
import {
  applyBuild, applyCellStyle, applyFix, applyFreezeChange, applyWidths, createBuildSheets, prepareBuild, prepareCellStyle, prepareFix,
  prepareFreeze, prepareWidths, previewFix,
} from './build'
import { localRange } from './validate'
import { applyQueryChange, isQueryTool, prepareQueryChange, previewQueryChange, queryResultOf } from '../agent/query-tools'

type Input = Record<string, unknown>

export const MAX_WRITE_CELLS = 10_000
/** Writes up to this many cells list every cell's before and after in the proposal. */
export const MAX_DETAIL_CELLS = 300
const MAX_RESULT_CELLS = 200

export interface CellDiff {
  address: string
  before: string
  after: string
}

export interface Change {
  /** The tool_use id this change answers. */
  id: string
  tool: WriteToolName
  input: Input
  /** One line, e.g. "Write 12 formulas to Model!C2:C13". */
  summary: string
  /** Extra lines for the expandable detail. */
  lines: string[]
  /** Cell-by-cell before/after for writes, when small enough to list. */
  cells: CellDiff[] | null
  /** Ranges to outline on the grid while the proposal waits. */
  targets: SheetRange[]
  /** Proposed cell text for the grid preview (writes only). */
  preview: Array<CellPosition & { text: string }>
  /**
   * Values the change would produce, worked out before approval without writing anything
   * (fix_formula: the cell, its spill area and its dependents). Absent when not computed.
   */
  values?: ValuePreview[]
  /** Why `values` could not be computed. */
  valuesError?: string
}

/** One cell's value now and after the change, as text. */
export interface ValuePreview {
  address: string
  before: string
  after: string
  kind: 'cell' | 'spill' | 'dependent' | 'cleared'
}

const show = (value: CellScalar | undefined): string => (value === null || value === undefined ? '' : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value))

function plural(n: number, word: string): string {
  return `${n} ${word}${n === 1 ? '' : 's'}`
}

function sheetRange(sheet: FWorksheet, range: Omit<A1Range, 'sheet'>): SheetRange {
  return { sheetId: sheet.getSheetId(), startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }
}

function positiveInt(value: unknown, what: string, max: number): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 1 || value > max) throw new ToolError(`${what} must be a whole number from 1 to ${max}.`)
  return value
}

function columnOf(value: unknown, what: string): number {
  if (typeof value !== 'string' || !/^[A-Za-z]{1,3}$/.test(value.trim())) throw new ToolError(`${what} must be a column letter such as "C".`)
  return columnIndex(value.trim())
}

const HEX = /^#(?:[0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/
function color(value: unknown, what: string): string | undefined {
  if (value === undefined) return undefined
  if (typeof value !== 'string' || !HEX.test(value)) throw new ToolError(`${what} must be a hex colour such as "#1f6feb".`)
  return value
}

// ------------------------------------------------------------------ prepare

function prepareWrite(ctx: ToolContext, id: string, input: Input): Change {
  const values = input.values as CellScalar[][]
  if (!values.length || values.some((row) => !row.length)) throw new ToolError('values must have at least one row and one column.')
  const width = Math.max(...values.map((row) => row.length))
  const { sheet, range } = resolveRange(ctx.univerAPI, String(input.range))
  const height = values.length
  const single = range.startRow === range.endRow && range.startColumn === range.endColumn
  const rangeHeight = range.endRow - range.startRow + 1
  const rangeWidth = range.endColumn - range.startColumn + 1
  if (!single && (rangeHeight !== height || rangeWidth !== width)) {
    throw new ToolError(`values is ${height}×${width} but ${input.range} is ${rangeHeight}×${rangeWidth}. Match the range, or give only its top-left cell.`)
  }
  const target = { ...range, endRow: range.startRow + height - 1, endColumn: range.startColumn + width - 1 }
  const model = sheet.getSheet()
  if (target.endRow >= model.getRowCount() || target.endColumn >= model.getColumnCount()) throw new ToolError('The values run past the end of the sheet.')
  if (rangeSize(target) > MAX_WRITE_CELLS) throw new ToolError(`At most ${MAX_WRITE_CELLS} cells per write; split it up.`)

  let formulas = 0
  let constants = 0
  let clears = 0
  const spills = spillsOf(ctx.univerAPI, sheet)
  const diffs: CellDiff[] = []
  const preview: Change['preview'] = []
  values.forEach((row, r) => {
    for (let c = 0; c < width; c++) {
      const value = row[c] ?? null
      if (typeof value === 'string' && value.startsWith('=')) formulas++
      else if (value === null || value === '') clears++
      else constants++
      const at = { row: target.startRow + r, column: target.startColumn + c }
      const before = readCell(sheet, at.row, at.column, spills)
      preview.push({ sheetId: sheet.getSheetId(), ...at, text: show(value) })
      if (diffs.length < MAX_DETAIL_CELLS) diffs.push({ address: cellAddress(at.row, at.column), before: before.formula ?? show(before.value), after: show(value) })
    }
  })
  const parts = [formulas && plural(formulas, 'formula'), constants && plural(constants, 'value')].filter(Boolean) as string[]
  const where = a1(sheet, target)
  const summary = parts.length
    ? `Write ${parts.join(' and ')} to ${where}${clears ? ` (and clear ${plural(clears, 'cell')})` : ''}`
    : `Clear ${plural(clears, 'cell')} in ${where}`
  const overwritten = diffs.filter((d) => d.before !== '' && d.before !== d.after).length
  return {
    id, tool: 'write_range', input: { ...input, range: where }, summary,
    lines: overwritten ? [`Replaces ${plural(overwritten, 'non-empty cell')}.`] : [],
    cells: rangeSize(target) <= MAX_DETAIL_CELLS ? diffs : null,
    targets: [sheetRange(sheet, target)],
    preview: rangeSize(target) <= 2000 ? preview : [],
  }
}

function prepareFormat(ctx: ToolContext, id: string, input: Input): Change {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(input.range))
  const lines: string[] = []
  if (typeof input.number_format === 'string') lines.push(`Number format ${input.number_format}`)
  if (typeof input.bold === 'boolean') lines.push(input.bold ? 'Bold' : 'Not bold')
  if (typeof input.italic === 'boolean') lines.push(input.italic ? 'Italic' : 'Not italic')
  const font = color(input.font_color, 'font_color')
  const fill = color(input.fill_color, 'fill_color')
  if (font) lines.push(`Font colour ${font}`)
  if (fill) lines.push(`Fill ${fill}`)
  if (typeof input.horizontal_alignment === 'string') lines.push(`Align ${input.horizontal_alignment}`)
  if (typeof input.borders === 'string') lines.push(input.borders === 'none' ? 'Remove borders' : `Borders: ${input.borders}`)
  if (!lines.length) throw new ToolError('Give at least one format to change.')
  const where = a1(sheet, range)
  return { id, tool: 'format_range', input: { ...input, range: where }, summary: `Format ${where}: ${lines.join(', ').toLowerCase()}`, lines, cells: null, targets: [sheetRange(sheet, range)], preview: [] }
}

function prepareRowsColumns(ctx: ToolContext, id: string, tool: WriteToolName, input: Input): Change {
  const sheet = sheetByName(ctx.univerAPI, input.sheet as string | undefined)
  const model = sheet.getSheet()
  const name = sheet.getSheetName()
  const rows = tool === 'insert_rows' || tool === 'delete_rows'
  const count = positiveInt(input.count, 'count', rows ? 1000 : 100)
  let start: number
  if (tool === 'insert_rows') start = positiveInt(input.before_row, 'before_row', model.getRowCount()) - 1
  else if (tool === 'delete_rows') start = positiveInt(input.start_row, 'start_row', model.getRowCount()) - 1
  else if (tool === 'insert_columns') start = columnOf(input.before_column, 'before_column')
  else start = columnOf(input.start_column, 'start_column')
  const limit = rows ? model.getRowCount() : model.getColumnCount()
  if (start >= limit) throw new ToolError('That is past the end of the sheet.')
  if (tool.startsWith('delete') && start + count > limit) throw new ToolError('That deletes past the end of the sheet.')
  const end = start + count - 1
  const label = rows ? `${start + 1}:${end + 1}` : `${formatRange({ sheet: null, startRow: 0, endRow: 0, startColumn: start, endColumn: start }).replace(/\d+/g, '')}:${formatRange({ sheet: null, startRow: 0, endRow: 0, startColumn: end, endColumn: end }).replace(/\d+/g, '')}`
  const target: SheetRange = rows
    ? { sheetId: sheet.getSheetId(), startRow: start, endRow: end, startColumn: 0, endColumn: model.getColumnCount() - 1 }
    : { sheetId: sheet.getSheetId(), startRow: 0, endRow: model.getRowCount() - 1, startColumn: start, endColumn: end }
  const summaries: Record<string, string> = {
    insert_rows: `Insert ${plural(count, 'row')} above row ${start + 1} in ${name}`,
    delete_rows: `Delete ${plural(count, 'row')} (${label}) in ${name}`,
    insert_columns: `Insert ${plural(count, 'column')} left of column ${label.split(':')[0]} in ${name}`,
    delete_columns: `Delete ${plural(count, 'column')} (${label}) in ${name}`,
  }
  let lines: string[] = []
  if (tool.startsWith('delete')) {
    let filled = 0
    const spills = spillsOf(ctx.univerAPI, sheet)
    model.getCellMatrix().forValue((row, column) => {
      if (row >= target.startRow && row <= target.endRow && column >= target.startColumn && column <= target.endColumn) {
        if (readCell(sheet, row, column, spills).value !== null) filled++
      }
    })
    lines = [filled ? `Removes ${plural(filled, 'non-empty cell')}.` : 'The deleted cells are empty.']
  }
  return { id, tool, input: { ...input, sheet: name }, summary: summaries[tool], lines, cells: null, targets: [target], preview: [] }
}

function prepareSheet(ctx: ToolContext, id: string, tool: WriteToolName, input: Input): Change {
  const workbook = activeWorkbook(ctx.univerAPI)
  const names = workbook.getSheets().map((s) => s.getSheetName().toLowerCase())
  const checkName = (name: unknown) => {
    if (typeof name !== 'string' || !name.trim() || name.length > 31 || /[\\/?*[\]:]/.test(name)) throw new ToolError('Sheet names need 1-31 characters and none of \\ / ? * [ ] :')
    if (names.includes(name.trim().toLowerCase())) throw new ToolError(`A sheet named "${name}" already exists.`)
    return name.trim()
  }
  if (tool === 'add_sheet') {
    const name = checkName(input.name)
    return { id, tool, input: { name }, summary: `Add a sheet named "${name}"`, lines: [], cells: null, targets: [], preview: [] }
  }
  const sheet = sheetByName(ctx.univerAPI, String(input.sheet ?? ''))
  const next = checkName(input.new_name)
  return { id, tool, input: { sheet: sheet.getSheetName(), new_name: next }, summary: `Rename sheet "${sheet.getSheetName()}" to "${next}"`, lines: [], cells: null, targets: [], preview: [] }
}

function prepareChart(ctx: ToolContext, id: string, input: Input): Change {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(input.source_range))
  const where = a1(sheet, range)
  const title = typeof input.title === 'string' && input.title.trim() ? input.title.trim() : null
  return {
    id, tool: 'create_chart', input: { ...input, source_range: where },
    summary: `Create a ${input.chart_type} chart of ${where}${title ? ` titled "${title}"` : ''}`,
    lines: [], cells: null, targets: [sheetRange(sheet, range)], preview: [],
  }
}

function preparePivot(ctx: ToolContext, id: string, input: Input): Change {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(input.source_range))
  if (range.endRow <= range.startRow) throw new ToolError('The source needs a header row and at least one row of data.')
  const spills = spillsOf(ctx.univerAPI, sheet)
  const headers: string[] = []
  for (let c = range.startColumn; c <= range.endColumn; c++) headers.push(show(readCell(sheet, range.startRow, c, spills).value))
  const fields = [...(input.rows as string[]), ...(input.columns as string[]), ...(input.values as Array<{ column: string }>).map((v) => v.column)]
  const missing = fields.filter((f) => !headers.some((h) => h.toLowerCase() === f.toLowerCase()))
  if (missing.length) throw new ToolError(`No column headed ${missing.map((m) => `"${m}"`).join(', ')} in ${a1(sheet, range)}. Headers: ${headers.join(', ')}.`)
  if (!(input.values as unknown[]).length) throw new ToolError('Give at least one value field.')
  let destination = 'a new sheet'
  if (typeof input.destination === 'string' && input.destination) {
    const dest = resolveRange(ctx.univerAPI, input.destination)
    destination = a1(dest.sheet, { ...dest.range, endRow: dest.range.startRow, endColumn: dest.range.startColumn })
  }
  const where = a1(sheet, range)
  const values = (input.values as Array<{ column: string; aggregate: string }>).map((v) => `${v.aggregate} of ${v.column}`)
  return {
    id, tool: 'create_pivot', input: { ...input, source_range: where },
    summary: `Create a pivot table of ${where} on ${destination}`,
    lines: [`Rows: ${(input.rows as string[]).join(', ') || '(none)'}`, `Columns: ${(input.columns as string[]).join(', ') || '(none)'}`, `Values: ${values.join(', ')}`],
    cells: null, targets: [sheetRange(sheet, range)], preview: [],
  }
}

function prepareName(_ctx: ToolContext, id: string, input: Input): Change {
  const name = String(input.name ?? '').trim()
  if (!/^[A-Za-z_\\][A-Za-z0-9_.]*$/.test(name) || /^[A-Za-z]{1,3}[0-9]+$/.test(name) || /^[rRcC]$/.test(name)) {
    throw new ToolError(`"${name}" is not a valid name: start with a letter or _, no spaces, and it must not look like a cell address.`)
  }
  let refersTo = String(input.refers_to ?? '').trim()
  if (!refersTo.startsWith('=')) refersTo = `=${refersTo}`
  return {
    id, tool: 'define_name', input: { ...input, name, refers_to: refersTo },
    summary: `Define the name ${name} as ${refersTo}`,
    lines: typeof input.comment === 'string' && input.comment ? [`Comment: ${input.comment}`] : [],
    cells: null, targets: [], preview: [],
  }
}

function prepareConditional(ctx: ToolContext, id: string, input: Input): Change {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(input.range))
  const rule = String(input.rule)
  const needsNumber = ['greater_than', 'less_than', 'between', 'equal_to', 'top_n'].includes(rule)
  if (needsNumber && !Number.isFinite(Number(input.value))) throw new ToolError(`${rule} needs a numeric value.`)
  if (rule === 'between' && !Number.isFinite(Number(input.value2))) throw new ToolError('between needs value and value2.')
  if (rule === 'text_contains' && (typeof input.value !== 'string' || !input.value)) throw new ToolError('text_contains needs the text in value.')
  color(input.fill_color, 'fill_color')
  color(input.font_color, 'font_color')
  const where = a1(sheet, range)
  const descriptions: Record<string, string> = {
    greater_than: `values greater than ${input.value}`,
    less_than: `values less than ${input.value}`,
    between: `values between ${input.value} and ${input.value2}`,
    equal_to: `values equal to ${input.value}`,
    text_contains: `text containing "${input.value}"`,
    duplicate_values: 'duplicate values',
    top_n: `the top ${input.value} values`,
    color_scale: 'a colour scale',
    data_bar: 'data bars',
  }
  const style = [input.fill_color && `fill ${input.fill_color}`, input.font_color && `font ${input.font_color}`].filter(Boolean).join(', ')
  return {
    id, tool: 'add_conditional_format', input: { ...input, range: where },
    summary: `Highlight ${descriptions[rule]} in ${where}${style ? ` (${style})` : ''}`,
    lines: [], cells: null, targets: [sheetRange(sheet, range)], preview: [],
  }
}

function prepareSort(ctx: ToolContext, id: string, input: Input): Change {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(input.range))
  const keys = input.keys as Array<{ column: string; ascending: boolean }>
  if (!keys.length) throw new ToolError('Give at least one sort key.')
  for (const key of keys) {
    const column = columnOf(key.column, 'Sort column')
    if (column < range.startColumn || column > range.endColumn) throw new ToolError(`Column ${key.column} is outside ${input.range}.`)
  }
  const where = a1(sheet, range)
  return {
    id, tool: 'sort_range', input: { ...input, range: where },
    summary: `Sort ${where} by ${keys.map((k) => `${k.column.toUpperCase()} ${k.ascending ? 'ascending' : 'descending'}`).join(', then ')}${input.has_header ? ' (keeping the header row)' : ''}`,
    lines: [], cells: null, targets: [sheetRange(sheet, range)], preview: [],
  }
}

/**
 * Checks a write call and describes it. Throws ToolError for input that cannot be applied.
 * `batch` holds the changes prepared before it in the same turn (a query created there can be loaded).
 */
export function prepareChange(ctx: ToolContext, id: string, tool: WriteToolName, input: Input, batch: readonly Change[] = []): Change {
  if (isQueryTool(tool)) return prepareQueryChange(ctx, id, tool, input, batch)
  switch (tool) {
    case 'write_range': return prepareWrite(ctx, id, input)
    case 'format_range': return prepareFormat(ctx, id, input)
    case 'insert_rows':
    case 'insert_columns':
    case 'delete_rows':
    case 'delete_columns': return prepareRowsColumns(ctx, id, tool, input)
    case 'add_sheet':
    case 'rename_sheet': return prepareSheet(ctx, id, tool, input)
    case 'create_chart': return prepareChart(ctx, id, input)
    case 'create_pivot': return preparePivot(ctx, id, input)
    case 'define_name': return prepareName(ctx, id, input)
    case 'add_conditional_format': return prepareConditional(ctx, id, input)
    case 'sort_range': return prepareSort(ctx, id, input)
    case 'build_sheet': return prepareBuild(ctx, id, input)
    case 'set_column_widths': return prepareWidths(ctx, id, input)
    case 'freeze_panes': return prepareFreeze(ctx, id, input)
    case 'apply_cell_style': return prepareCellStyle(ctx, id, input)
    case 'fix_formula': return prepareFix(ctx, id, input)
  }
}

/**
 * Work done after a change is prepared and before the user sees it that needs the
 * engine (asynchronous): the before/after values of a fix. A failure leaves the change
 * as it is, with the reason.
 */
export async function previewChange(ctx: ToolContext, change: Change): Promise<void> {
  // A query that cannot run is not proposed: the ToolError goes back to Claude.
  if (isQueryTool(change.tool)) return previewQueryChange(ctx, change)
  if (change.tool !== 'fix_formula') return
  try {
    change.values = await previewFix(ctx, change)
  } catch (error) {
    change.valuesError = error instanceof Error ? error.message : String(error)
  }
}

// ------------------------------------------------------------------ apply

type Mixins = {
  setNumberFormat?: (pattern: string) => unknown
  sort?: (spec: Array<{ column: number; ascending: boolean }>) => unknown
}

function rangeOf(ctx: ToolContext, text: unknown): { sheet: FWorksheet; fRange: FRange; range: A1Range } {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(text))
  return { sheet, range, fRange: sheet.getRange(range.startRow, range.startColumn, range.endRow - range.startRow + 1, range.endColumn - range.startColumn + 1) }
}

function applyOne(ctx: ToolContext, change: Change): Promise<string | void> | string | void {
  const input = change.input
  const api = ctx.univerAPI
  switch (change.tool) {
    case 'write_range': {
      const values = input.values as CellScalar[][]
      const width = Math.max(...values.map((row) => row.length))
      const parsed = parseA1(String(input.range))!
      const sheet = sheetByName(api, parsed.sheet)
      const cells = values.map((row) => Array.from({ length: width }, (_, c) => {
        const value = row[c] ?? null
        if (value === null || value === '') return { v: null, f: null, si: null }
        if (typeof value === 'string' && value.startsWith('=')) return { f: value, v: null, si: null }
        return { v: value, f: null, si: null }
      }))
      sheet.getRange(parsed.startRow, parsed.startColumn, values.length, width).setValues(cells as never)
      return
    }
    case 'format_range': {
      const { fRange } = rangeOf(ctx, input.range)
      if (typeof input.number_format === 'string') {
        const mixin = fRange as unknown as Mixins
        if (!mixin.setNumberFormat) throw new ToolError('Number formats are not available here.')
        mixin.setNumberFormat(input.number_format)
      }
      if (typeof input.bold === 'boolean') fRange.setFontWeight(input.bold ? 'bold' : 'normal')
      if (typeof input.italic === 'boolean') fRange.setFontStyle(input.italic ? 'italic' : 'normal')
      if (typeof input.font_color === 'string') fRange.setFontColor(input.font_color)
      if (typeof input.fill_color === 'string') fRange.setBackgroundColor(input.fill_color)
      // The facade's name for right alignment is 'normal'.
      if (typeof input.horizontal_alignment === 'string') fRange.setHorizontalAlignment(input.horizontal_alignment === 'right' ? 'normal' : input.horizontal_alignment as 'left' | 'center')
      if (typeof input.borders === 'string') {
        const type = { all: BorderType.ALL, outside: BorderType.OUTSIDE, bottom: BorderType.BOTTOM, none: BorderType.NONE }[input.borders as 'all']
        fRange.setBorder(type, BorderStyleTypes.THIN, '#000000')
      }
      return
    }
    case 'insert_rows': {
      sheetByName(api, input.sheet as string).insertRowsBefore((input.before_row as number) - 1, input.count as number)
      return
    }
    case 'delete_rows': {
      sheetByName(api, input.sheet as string).deleteRows((input.start_row as number) - 1, input.count as number)
      return
    }
    case 'insert_columns': {
      sheetByName(api, input.sheet as string).insertColumnsBefore(columnIndex(String(input.before_column)), input.count as number)
      return
    }
    case 'delete_columns': {
      sheetByName(api, input.sheet as string).deleteColumns(columnIndex(String(input.start_column)), input.count as number)
      return
    }
    case 'add_sheet': {
      const workbook = activeWorkbook(api)
      const active = workbook.getActiveSheet()
      workbook.insertSheet(String(input.name))
      // Adding a sheet switches to it; stay where the user was so later changes land as described.
      workbook.setActiveSheet(active)
      return
    }
    case 'rename_sheet': {
      sheetByName(api, String(input.sheet)).setName(String(input.new_name))
      return
    }
    case 'define_name': {
      const workbook = activeWorkbook(api)
      const existing = workbook.getDefinedName(String(input.name))
      if (existing) {
        existing.setFormula(String(input.refers_to).replace(/^=/, ''))
        if (typeof input.comment === 'string') existing.setComment(input.comment)
        return
      }
      // The builder adds the leading "=" itself.
      let builder = workbook.newDefinedNameBuilder().setName(String(input.name)).setFormula(String(input.refers_to).replace(/^=/, ''))
      if (typeof input.comment === 'string') builder = builder.setComment(input.comment)
      workbook.insertDefinedNameBuilder(builder.build())
      return
    }
    case 'sort_range': {
      const { fRange, range, sheet } = rangeOf(ctx, input.range)
      const body = input.has_header ? sheet.getRange(range.startRow + 1, range.startColumn, range.endRow - range.startRow, range.endColumn - range.startColumn + 1) : fRange
      const mixin = body as unknown as Mixins
      if (!mixin.sort) throw new ToolError('Sorting is not available here.')
      mixin.sort((input.keys as Array<{ column: string; ascending: boolean }>).map((k) => ({ column: columnIndex(k.column), ascending: k.ascending })))
      return
    }
    case 'add_conditional_format': {
      const { sheet, range } = rangeOf(ctx, input.range)
      const cf = sheet as unknown as { newConditionalFormattingRule?: () => any; addConditionalFormattingRule?: (rule: unknown) => unknown }
      if (!cf.newConditionalFormattingRule || !cf.addConditionalFormattingRule) throw new ToolError('Conditional formatting is not available here.')
      const ranges = [{ startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }]
      // Univer 1.6.3: the generic builder (newConditionalFormattingRule()) has no setRanges; the
      // typed builder its rule methods return (colour scale, data bar, highlight) does. Ranges go last.
      let builder = cf.newConditionalFormattingRule()
      const value = Number(input.value)
      switch (input.rule) {
        case 'color_scale':
          builder = builder.setColorScale([
            { index: 0, color: '#f8696b', value: { type: 'min' } },
            { index: 1, color: '#ffeb84', value: { type: 'percentile', value: 50 } },
            { index: 2, color: '#63be7b', value: { type: 'max' } },
          ])
          break
        case 'data_bar':
          builder = builder.setDataBar({ min: { type: 'min' }, max: { type: 'max' }, isGradient: true, positiveColor: input.fill_color ?? '#638ec6', nativeColor: '#ff0000', isShowValue: true })
          break
        default: {
          if (input.rule === 'greater_than') builder = builder.whenNumberGreaterThan(value)
          else if (input.rule === 'less_than') builder = builder.whenNumberLessThan(value)
          else if (input.rule === 'between') builder = builder.whenNumberBetween(value, Number(input.value2))
          else if (input.rule === 'equal_to') builder = builder.whenNumberEqualTo(value)
          else if (input.rule === 'text_contains') builder = builder.whenTextContains(String(input.value))
          else if (input.rule === 'duplicate_values') builder = builder.setDuplicateValues()
          else if (input.rule === 'top_n') builder = builder.setRank({ isBottom: false, isPercent: false, value })
          builder = builder.setBackground(input.fill_color ?? (input.font_color ? undefined : '#ffc7ce'))
          if (input.font_color || !input.fill_color) builder = builder.setFontColor(input.font_color ?? '#9c0006')
        }
      }
      if (typeof builder.setRanges !== 'function') throw new ToolError('Conditional formatting is not available here.')
      cf.addConditionalFormattingRule(builder.setRanges(ranges).build())
      return
    }
    case 'create_chart': {
      if (!ctx.features) throw new ToolError('Charts are not available here.')
      const { sheet, range } = resolveRange(api, String(input.source_range))
      return ctx.features.createChart(String(input.chart_type), sheetRange(sheet, range), (input.title as string | undefined) ?? null).then((id) => `chart ${id}`)
    }
    case 'create_pivot': {
      if (!ctx.features) throw new ToolError('Pivot tables are not available here.')
      const { sheet, range } = resolveRange(api, String(input.source_range))
      let destination: CellPosition | null = null
      if (typeof input.destination === 'string' && input.destination) {
        const dest = resolveRange(api, input.destination)
        destination = { sheetId: dest.sheet.getSheetId(), row: dest.range.startRow, column: dest.range.startColumn }
      }
      return ctx.features.createPivot({
        source: sheetRange(sheet, range),
        rows: input.rows as string[],
        columns: input.columns as string[],
        values: input.values as Array<{ column: string; aggregate: string }>,
        destination,
      })
    }
    case 'build_sheet': return applyBuild(ctx, change)
    case 'set_column_widths': return applyWidths(ctx, change)
    case 'freeze_panes': return applyFreezeChange(ctx, change)
    case 'apply_cell_style': return applyCellStyle(ctx, change)
    case 'fix_formula': return applyFix(ctx, change)
    case 'create_query':
    case 'add_query_steps':
    case 'load_query': return applyQueryChange(ctx, change)
  }
}

function injectorOf(ctx: ToolContext): Injector {
  return ctx.injector ?? (ctx.univerAPI as unknown as { _injector: Injector })._injector
}

let proposalCount = 0

export interface ApplyOutcome {
  id: string
  ok: boolean
  /** What happened, for the tool_result: an error, or a note from the feature. */
  message: string
}

/**
 * Applies the approved changes in order as ONE undo step: Univer's undo service
 * merges everything pushed while a group is open, so a single Cmd/Ctrl+Z reverts
 * the whole proposal. A change that fails is reported and the rest still apply.
 */
export async function applyChanges(ctx: ToolContext, changes: Change[]): Promise<ApplyOutcome[]> {
  const workbook = activeWorkbook(ctx.univerAPI)
  const undo = injectorOf(ctx).get(IUndoRedoService)
  // A group id that is reused joins the earlier group, so every proposal gets a new one.
  const group = undo.beginUndoRedoGroup(workbook.getId(), `ai-proposal-${++proposalCount}`, 'append')
  const outcomes: ApplyOutcome[] = []
  try {
    // Sheets a build creates exist before any cell is written, so formulas between them resolve.
    createBuildSheets(ctx, changes)
    for (const change of changes) {
      try {
        const note = await applyOne(ctx, change)
        outcomes.push({ id: change.id, ok: true, message: note ? `Applied (${note}).` : 'Applied.' })
      } catch (error) {
        outcomes.push({ id: change.id, ok: false, message: `Not applied: ${error instanceof Error ? error.message : String(error)}` })
      }
    }
  } finally {
    group.dispose()
  }
  return outcomes
}

/** Waits for the formula engine to finish recalculating, but never for long. */
export async function settle(api: FUniver, timeoutMs = 3000): Promise<void> {
  const formula = api.getFormula() as unknown as { onCalculationResultApplied?: () => Promise<void> }
  if (!formula.onCalculationResultApplied) return
  await Promise.race([formula.onCalculationResultApplied(), new Promise((resolve) => setTimeout(resolve, timeoutMs))])
}

/** The values a write left behind (formulas recalculated), for Claude to check its work. */
export function resultingValues(ctx: ToolContext, change: Change): Record<string, unknown> | null {
  if (change.tool === 'build_sheet') return builtValues(ctx, change)
  if (isQueryTool(change.tool)) return queryResultOf(change)
  if (change.tool === 'fix_formula') {
    try {
      const { sheet, range } = resolveRange(ctx.univerAPI, String(change.input.cell))
      return { values: [[cellAddress(range.startRow, range.startColumn), readCell(sheet, range.startRow, range.startColumn, spillsOf(ctx.univerAPI, sheet)).value]] }
    } catch {
      return null
    }
  }
  if (change.tool !== 'write_range' && change.tool !== 'sort_range') return null
  try {
    const { sheet, range } = resolveRange(ctx.univerAPI, String(change.input.range))
    const spills = spillsOf(ctx.univerAPI, sheet)
    const cells: Array<[string, CellScalar]> = []
    let truncated = false
    for (let row = range.startRow; row <= range.endRow; row++) {
      for (let column = range.startColumn; column <= range.endColumn; column++) {
        if (cells.length >= MAX_RESULT_CELLS) {
          truncated = true
          break
        }
        cells.push([cellAddress(row, column), readCell(sheet, row, column, spills).value])
      }
    }
    return { values: cells, ...(truncated ? { truncated: true, note: 'Read the range for the rest.' } : {}) }
  } catch {
    return null
  }
}

const ERROR_VALUE = /^#(?:N\/A|NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|SPILL!|CALC!|CYCLE!)/

/** After a build: the values of its output sections, and every cell of the build that shows an error. */
function builtValues(ctx: ToolContext, change: Change): Record<string, unknown> | null {
  try {
    const sheet = sheetByName(ctx.univerAPI, String(change.input.sheet))
    const spills = spillsOf(ctx.univerAPI, sheet)
    const outputs: Array<[string, CellScalar]> = []
    const errors: Array<[string, CellScalar, string | null]> = []
    for (const section of change.input.sections as Array<{ range: string; role: string; values: unknown[][] }>) {
      const box = localRange(section.range)
      if (!box) continue
      const width = Math.max(...section.values.map((row) => row.length))
      for (let r = 0; r < section.values.length; r++) {
        for (let c = 0; c < width; c++) {
          const cell = readCell(sheet, box.startRow + r, box.startColumn + c, spills)
          const at = cellAddress(box.startRow + r, box.startColumn + c)
          if (typeof cell.value === 'string' && ERROR_VALUE.test(cell.value) && errors.length < 50) errors.push([at, cell.value, cell.formula])
          if (section.role === 'output' && cell.formula && outputs.length < MAX_RESULT_CELLS) outputs.push([at, cell.value])
        }
      }
    }
    return { sheet: sheet.getSheetName(), outputs, errors, ...(errors.length ? { note: 'Some cells of the build show errors; fix them.' } : {}) }
  } catch {
    return null
  }
}
