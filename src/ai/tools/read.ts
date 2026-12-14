/**
 * Read tools. They run as soon as Claude calls them and change nothing. Results are
 * compact JSON text and capped, so one call cannot fill the context window; a
 * truncated result says which range to ask for next.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { cellAddress, formatRange, rangeSize } from '../a1'
import { checksApi, plainResults } from '../../checks/current'
import type { Features, SheetRange } from './features'
import type { ReadToolName } from './schemas'
import { summarizeModel } from './model'
import { rememberRefs } from '../review/links'
import { buildExplainPayload } from '../review/payload'
import { a1, activeWorkbook, type Bounds, type CellScalar, readCell, resolveRange, sheetByName, spillsOf, ToolError, usedRange } from './workbook'

export const MAX_READ_CELLS = 2000
const MAX_FIND = 200
const MAX_QUERY_ROWS = 200
const MAX_TEXT = 500

export interface ToolContext {
  univerAPI: FUniver
  features?: Features
  /** Univer's injector, for the undo service; the facade's own is used when absent (headless tests). */
  injector?: Injector
}

type Input = Record<string, unknown>

const clip = (value: CellScalar): CellScalar => (typeof value === 'string' && value.length > MAX_TEXT ? `${value.slice(0, MAX_TEXT)}…` : value)

function needFeatures(ctx: ToolContext, what: string): Features {
  if (!ctx.features) throw new ToolError(`${what} is not available here.`)
  return ctx.features
}

function sheetName(ctx: ToolContext, sheetId: string): string {
  return activeWorkbook(ctx.univerAPI).getSheetBySheetId(sheetId)?.getSheetName() ?? sheetId
}

function describeRange(ctx: ToolContext, range: SheetRange): string {
  return formatRange({ sheet: sheetName(ctx, range.sheetId), ...range })
}

/**
 * Cells of a block as rows of [address, value, formula?, format?], skipping empty cells.
 * Reads whole rows up to the cell cap and reports the rest as the next range to read.
 */
export function readBlock(ctx: ToolContext, text: string, options: { formulas?: boolean; formats?: boolean; cap?: number } = {}) {
  const { sheet, range } = resolveRange(ctx.univerAPI, text)
  const cap = options.cap ?? MAX_READ_CELLS
  // An open-ended reference (A:A) reads only as far as the sheet has data.
  const used = usedRange(ctx.univerAPI, sheet)
  const bounds: Bounds = {
    startRow: range.startRow,
    endRow: Math.min(range.endRow, used ? Math.max(used.endRow, range.startRow) : range.startRow),
    startColumn: range.startColumn,
    endColumn: Math.min(range.endColumn, used ? Math.max(used.endColumn, range.startColumn) : range.startColumn),
  }
  if (rangeSize(range) <= cap) Object.assign(bounds, { endRow: range.endRow, endColumn: range.endColumn })
  const width = bounds.endColumn - bounds.startColumn + 1
  const rowsPerCall = Math.max(1, Math.floor(cap / width))
  const lastRow = Math.min(bounds.endRow, bounds.startRow + rowsPerCall - 1)
  const lastColumn = Math.min(bounds.endColumn, bounds.startColumn + cap - 1)
  const spills = spillsOf(ctx.univerAPI, sheet)
  const cells: Array<[string, CellScalar, string?, string?]> = []
  for (let row = bounds.startRow; row <= lastRow; row++) {
    for (let column = bounds.startColumn; column <= lastColumn; column++) {
      const cell = readCell(sheet, row, column, spills)
      const formula = options.formulas !== false ? cell.formula : null
      const format = options.formats ? cell.format : null
      if (cell.value === null && !formula && !format) continue
      const entry: [string, CellScalar, string?, string?] = [cellAddress(row, column), clip(cell.value)]
      if (formula || format) entry.push(formula ?? '')
      if (format) entry.push(format)
      cells.push(entry)
    }
  }
  const read: Bounds = { startRow: bounds.startRow, endRow: lastRow, startColumn: bounds.startColumn, endColumn: lastColumn }
  const result: Record<string, unknown> = {
    range: a1(sheet, read),
    layout: options.formats ? '[address, value, formula, number format]' : '[address, value, formula]',
    cells,
  }
  if (!cells.length) result.note = 'All cells in this range are empty.'
  if (lastRow < bounds.endRow) {
    result.truncated = true
    result.next = a1(sheet, { ...read, startRow: lastRow + 1, endRow: bounds.endRow })
  } else if (lastColumn < bounds.endColumn) {
    result.truncated = true
    result.next = a1(sheet, { ...read, startColumn: lastColumn + 1, endColumn: bounds.endColumn })
  }
  return result
}

async function listSheets(ctx: ToolContext) {
  const workbook = activeWorkbook(ctx.univerAPI)
  const features = ctx.features
  const charts = features?.charts() ?? []
  const pivots = features?.pivots() ?? []
  const tables = features?.tables() ?? []
  const active = workbook.getActiveSheet().getSheetId()
  const sheets = workbook.getSheets().map((sheet) => {
    const id = sheet.getSheetId()
    const used = usedRange(ctx.univerAPI, sheet)
    const entry: Record<string, unknown> = { name: sheet.getSheetName(), used_range: used ? a1(sheet, used, false) : null }
    if (id === active) entry.active = true
    if (sheet.isSheetHidden?.()) entry.hidden = true
    const sheetCharts = charts.filter((c) => c.sheetId === id).map((c) => ({ type: c.type, title: c.title || null, source: describeRange(ctx, c.source) }))
    if (sheetCharts.length) entry.charts = sheetCharts
    const sheetPivots = pivots.filter((p) => p.sheetId === id).map((p) => ({ name: p.name, at: cellAddress(p.row, p.column) }))
    if (sheetPivots.length) entry.pivots = sheetPivots
    const sheetTables = tables.filter((t) => t.sheetId === id).map((t) => ({ name: t.name, range: describeRange(ctx, t.range) }))
    if (sheetTables.length) entry.tables = sheetTables
    return entry
  })
  const result: Record<string, unknown> = { workbook: workbook.getName(), sheets }
  const dataTables = features ? await features.dataTables() : []
  if (dataTables.length) result.data_tables = dataTables
  // Relationships and measures (read-only); calculated columns are queryable like any column.
  const dataModel = features?.dataModel ? await features.dataModel() : null
  if (dataModel) result.data_model = dataModel
  return result
}

function find(ctx: ToolContext, input: Input) {
  const query = String(input.query ?? '').trim().toLowerCase()
  if (!query) throw new ToolError('Give some text to find.')
  const exact = input.match === 'exact'
  const inFormulas = input.look_in === 'formulas'
  const workbook = activeWorkbook(ctx.univerAPI)
  let scope: { sheets: ReturnType<typeof workbook.getSheets>; bounds: Bounds | null }
  if (typeof input.range === 'string' && input.range) {
    const { sheet, range } = resolveRange(ctx.univerAPI, input.range)
    scope = { sheets: [sheet], bounds: range }
  } else if (typeof input.sheet === 'string' && input.sheet) {
    scope = { sheets: [sheetByName(ctx.univerAPI, input.sheet)], bounds: null }
  } else {
    scope = { sheets: workbook.getSheets(), bounds: null }
  }
  const matches: Array<[string, CellScalar, string?]> = []
  let more = false
  for (const sheet of scope.sheets) {
    const spills = spillsOf(ctx.univerAPI, sheet)
    const hit = (row: number, column: number) => {
      const b = scope.bounds
      if (b && (row < b.startRow || row > b.endRow || column < b.startColumn || column > b.endColumn)) return
      const cell = readCell(sheet, row, column, spills)
      const haystack = (inFormulas ? cell.formula ?? '' : cell.value === null ? '' : String(cell.value)).toLowerCase()
      if (!haystack || (exact ? haystack !== query : !haystack.includes(query))) return
      if (matches.length >= MAX_FIND) {
        more = true
        return
      }
      const entry: [string, CellScalar, string?] = [a1(sheet, { startRow: row, endRow: row, startColumn: column, endColumn: column }), clip(cell.value)]
      if (cell.formula) entry.push(cell.formula)
      matches.push(entry)
    }
    sheet.getSheet().getCellMatrix().forValue((row, column) => {
      hit(row, column)
    })
    if (!inFormulas) for (const [row, columns] of Object.entries(spills?.cells ?? {})) for (const column of Object.keys(columns)) hit(Number(row), Number(column))
  }
  return { query: input.query, matches, ...(more ? { truncated: true, note: `Only the first ${MAX_FIND} matches are listed; narrow the search.` } : {}) }
}

function describeSelection(ctx: ToolContext) {
  const workbook = activeWorkbook(ctx.univerAPI)
  const sheet = workbook.getActiveSheet()
  const selection = sheet.getSelection()
  const active = selection?.getActiveRange() ?? workbook.getActiveRange()
  const current = selection?.getCurrentCell()
  if (!active) return { sheet: sheet.getSheetName(), selection: null }
  const range = active.getRange()
  const model = sheet.getSheet()
  const around: Bounds = {
    startRow: Math.max(0, range.startRow - 2),
    endRow: Math.min(model.getRowCount() - 1, range.endRow + 2),
    startColumn: Math.max(0, range.startColumn - 2),
    endColumn: Math.min(model.getColumnCount() - 1, range.endColumn + 2),
  }
  const ranges = selection?.getActiveRangeList().map((r) => a1(sheet, r.getRange())) ?? [a1(sheet, range)]
  return {
    sheet: sheet.getSheetName(),
    selection: ranges,
    active_cell: current ? cellAddress(current.actualRow, current.actualColumn) : cellAddress(range.startRow, range.startColumn),
    neighbourhood: readBlock(ctx, a1(sheet, around), { formulas: true, formats: true, cap: 400 }),
  }
}

function listNames(ctx: ToolContext) {
  const workbook = activeWorkbook(ctx.univerAPI)
  const names = workbook.getDefinedNames().map((name) => {
    const entry: Record<string, unknown> = { name: name.getName(), refers_to: name.getFormulaOrRefString() }
    const comment = name.getComment()
    if (comment) entry.comment = comment
    const scope = (name as unknown as { getLocalSheetId?: () => string | undefined }).getLocalSheetId?.()
    // Workbook-level names carry a placeholder sheet id rather than none.
    entry.scope = scope && activeWorkbook(ctx.univerAPI).getSheetBySheetId(scope) ? sheetName(ctx, scope) : 'Workbook'
    return entry
  })
  return { names }
}

async function listTestResults(ctx: ToolContext) {
  const checks = checksApi()
  if (!checks) throw new ToolError('Spreadsheet tests are not available here.')
  const summary = (await checks.runAll()) ?? checks.results()
  return plainResults(summary, (sheetId) => sheetName(ctx, sheetId))
}

function oneCell(ctx: ToolContext, text: unknown) {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(text ?? ''))
  if (rangeSize(range) !== 1) throw new ToolError('Give a single cell such as "B7".')
  return { sheet, row: range.startRow, column: range.startColumn }
}

async function trace(ctx: ToolContext, input: Input, direction: 'precedents' | 'dependents') {
  const features = needFeatures(ctx, 'Tracing')
  const { sheet, row, column } = oneCell(ctx, input.cell)
  const ranges = await features.related({ sheetId: sheet.getSheetId(), row, column }, direction, input.all_levels === true)
  const list = ranges.slice(0, 300).map((r) => describeRange(ctx, r))
  return {
    cell: a1(sheet, { startRow: row, endRow: row, startColumn: column, endColumn: column }),
    [direction]: list,
    ...(ranges.length > list.length ? { truncated: true } : {}),
    ...(ranges.length === 0 ? { note: direction === 'precedents' ? 'This cell reads no other cells.' : 'No formula reads this cell.' } : {}),
  }
}

async function evaluateFormula(ctx: ToolContext, input: Input) {
  const features = needFeatures(ctx, 'Evaluate Formula')
  const { sheet, row, column } = oneCell(ctx, input.cell)
  const ref = a1(sheet, { startRow: row, endRow: row, startColumn: column, endColumn: column })
  const cell = readCell(sheet, row, column, spillsOf(ctx.univerAPI, sheet))
  if (!cell.formula) throw new ToolError(`${ref} does not hold a formula.`)
  const { steps, text } = await features.evaluateSteps(ref)
  return { cell: ref, formula: cell.formula, steps: steps.slice(0, 60), result: text }
}

async function queryData(ctx: ToolContext, input: Input) {
  const features = needFeatures(ctx, 'Data tables')
  const sql = String(input.sql ?? '')
  if (!/^\s*(select|with)\b/i.test(sql)) throw new ToolError('Only a SELECT (or WITH ... SELECT) query is allowed.')
  const { columns, rows } = await features.query(sql, MAX_QUERY_ROWS + 1)
  return {
    columns,
    rows: rows.slice(0, MAX_QUERY_ROWS).map((r) => r.map(clip)),
    ...(rows.length > MAX_QUERY_ROWS ? { truncated: true, note: `Only the first ${MAX_QUERY_ROWS} rows are shown; aggregate or filter in SQL.` } : {}),
  }
}

/** explain_cell: the precedent chain of one cell (src/ai/review/payload.ts); its cells become links in the reply. */
async function explainCell(ctx: ToolContext, input: Input) {
  const { sheet, row, column } = oneCell(ctx, input.cell)
  const { payload, refs } = await buildExplainPayload(ctx, { sheetId: sheet.getSheetId(), row, column })
  rememberRefs(activeWorkbook(ctx.univerAPI).getId(), sheet.getSheetName(), refs)
  return payload
}

/** Runs a read tool; the result is the text of the tool_result. */
export async function runReadTool(ctx: ToolContext, name: ReadToolName, input: Input): Promise<string> {
  let result: unknown
  switch (name) {
    case 'list_sheets': result = await listSheets(ctx); break
    case 'read_range': result = readBlock(ctx, String(input.range ?? ''), { formulas: input.include_formulas !== false, formats: input.include_formats === true }); break
    case 'find': result = find(ctx, input); break
    case 'describe_selection': result = describeSelection(ctx); break
    case 'list_names': result = listNames(ctx); break
    case 'list_test_results': result = await listTestResults(ctx); break
    case 'trace_precedents': result = await trace(ctx, input, 'precedents'); break
    case 'trace_dependents': result = await trace(ctx, input, 'dependents'); break
    case 'evaluate_formula': result = await evaluateFormula(ctx, input); break
    case 'query_data_table': result = await queryData(ctx, input); break
    case 'summarize_model': result = await summarizeModel(ctx, input); break
    case 'explain_cell': result = await explainCell(ctx, input); break
  }
  return JSON.stringify(result)
}

/** Short label for the step list in the panel, e.g. "Read Model!A1:F40". */
export function describeReadCall(name: string, input: Input): string {
  switch (name) {
    case 'list_sheets': return 'Listed the sheets'
    case 'read_range': return `Read ${String(input.range ?? '')}`
    case 'find': return `Searched for "${String(input.query ?? '')}"`
    case 'describe_selection': return 'Looked at the selection'
    case 'list_names': return 'Listed defined names'
    case 'list_test_results': return 'Read the spreadsheet test results'
    case 'trace_precedents': return `Traced precedents of ${String(input.cell ?? '')}`
    case 'trace_dependents': return `Traced dependents of ${String(input.cell ?? '')}`
    case 'evaluate_formula': return `Evaluated the formula in ${String(input.cell ?? '')}`
    case 'query_data_table': return 'Queried a data table'
    case 'summarize_model': return input.sheet ? `Summarised the model on ${String(input.sheet)}` : 'Summarised the model'
    case 'explain_cell': return `Traced how ${String(input.cell ?? '')} is worked out`
    default: return name
  }
}

