/**
 * The write tools of the guided actions: build_sheet (a whole sheet in one proposal),
 * set_column_widths, freeze_panes, apply_cell_style and fix_formula. Like the other
 * write tools, `prepare*` checks and describes a change and `apply*` makes it through
 * Univer's facade and commands, inside the proposal's single undo group (write.ts).
 *
 * build_sheet styles each section by its role with the finance colour convention
 * (src/finance: inputs blue on cream, formulas black, links to other sheets green),
 * and refuses functions the engine does not calculate (functions.ts).
 */
import type { ICellData, IStyleData } from '@univerjs/presets'
import type { FWorksheet } from '@univerjs/sheets/facade'
import { ICommandService } from '@univerjs/presets'
import type { EvalValue } from '../../audit/engine'
import { INPUT_FILL } from '../../finance/convention'
import { TYPE_COLOURS } from '../../finance/format'
import { applyNamedStyle, BUILTIN_STYLE_NAMES, builtinStyles } from '../../workbook/styles/catalog'
import { DEFAULT_THEME_ID, themeById } from '../../workbook/themes/catalog'
import { cellAddress, columnIndex, quoteSheet } from '../a1'
import type { SheetRange } from './features'
import { checkFormula, describeCheck, supportedFunctionNames } from './functions'
import { dependentsOf, evaluateIn, injectorOf, scalarOf, whatIf } from './engine'
import type { ToolContext } from './read'
import { type Box, localRange } from './validate'
import { activeWorkbook, type CellScalar, readCell, resolveRange, sheetByName, spillsOf, ToolError } from './workbook'
import type { Change, CellDiff, ValuePreview } from './write'

type Input = Record<string, unknown>

const MAX_DETAIL = 300
const MAX_PREVIEW = 20
/** A sheet the build creates gets at least this size. */
const NEW_ROWS = 1000
const NEW_COLUMNS = 26
const APPLY_STYLE_COMMAND = 'workbook.command.apply-cell-style'

const show = (value: CellScalar | undefined): string => (value === null || value === undefined ? '' : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value))
const plural = (n: number, word: string) => `${n} ${word}${n === 1 ? '' : 's'}`

interface Section {
  range: string
  role: string
  values: CellScalar[][]
  number_format?: string
  bold?: boolean
}

function findSheet(ctx: ToolContext, name: string): FWorksheet | null {
  const sheets = activeWorkbook(ctx.univerAPI).getSheets()
  return sheets.find((s) => s.getSheetName() === name) ?? sheets.find((s) => s.getSheetName().toLowerCase() === name.toLowerCase()) ?? null
}

function definedNames(ctx: ToolContext): string[] {
  return activeWorkbook(ctx.univerAPI).getDefinedNames().map((n) => n.getName())
}

/** Every formula must parse and call only supported functions; returns the problems by cell. */
function formulaProblems(ctx: ToolContext, formulas: Array<{ at: string; formula: string }>, extraNames: string[] = []): string[] {
  const supported = supportedFunctionNames(injectorOf(ctx))
  if (!supported.size) return []
  const names = [...definedNames(ctx), ...extraNames]
  const problems: string[] = []
  for (const { at, formula } of formulas) {
    const check = checkFormula(formula, supported, names)
    if (!check.ok) problems.push(`${at}: ${describeCheck(check)}`)
    if (problems.length >= 10) break
  }
  return problems
}

const linkFormula = (formula: string) => /(^|[^A-Za-z0-9_."])('[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!/.test(formula.replace(/"(?:[^"]|"")*"/g, '""'))

/** The style a cell of a section gets. */
export function roleStyle(role: string, value: CellScalar, section: Pick<Section, 'number_format' | 'bold'>): IStyleData {
  const style: IStyleData = {}
  const formula = typeof value === 'string' && value.startsWith('=')
  switch (role) {
    case 'title': Object.assign(style, { bl: 1, fs: 14 }); break
    case 'header': Object.assign(style, { bl: 1, bg: { rgb: '#DDE6F0' } }); break
    case 'note': Object.assign(style, { it: 1, cl: { rgb: '#666666' } }); break
    case 'input': Object.assign(style, formula ? { cl: { rgb: TYPE_COLOURS.formula } } : { cl: { rgb: TYPE_COLOURS.input }, bg: { rgb: INPUT_FILL } }); break
    case 'output': Object.assign(style, { bl: 1, bd: { t: { s: 1, cl: { rgb: '#000000' } } } })
    // falls through: an output is a calculation
    case 'calculation': style.cl = { rgb: formula && linkFormula(value as string) ? TYPE_COLOURS.link : TYPE_COLOURS.formula }; break
  }
  if (section.number_format && role !== 'title' && role !== 'header' && role !== 'label' && role !== 'note') style.n = { pattern: section.number_format }
  if (typeof section.bold === 'boolean') style.bl = section.bold ? 1 : 0
  return style
}

// ------------------------------------------------------------------ build_sheet

export function prepareBuild(ctx: ToolContext, id: string, input: Input): Change {
  const name = String(input.sheet)
  const existing = findSheet(ctx, name)
  const sections = (input.sections as Section[]).map((s) => ({ ...s, box: localRange(s.range)! }))
  const model = existing?.getSheet()
  let maxRow = 0
  let maxColumn = 0
  let formulas = 0
  let inputs = 0
  const formulaCells: Array<{ at: string; formula: string }> = []
  const diffs: CellDiff[] = []
  const spills = existing ? spillsOf(ctx.univerAPI, existing) : undefined
  const preview: Change['preview'] = []
  const lines: string[] = []
  const boxes: Box[] = []
  for (const section of sections) {
    const height = section.values.length
    const width = Math.max(...section.values.map((row) => row.length))
    const box = { ...section.box, endRow: section.box.startRow + height - 1, endColumn: section.box.startColumn + width - 1 }
    boxes.push(box)
    maxRow = Math.max(maxRow, box.endRow)
    maxColumn = Math.max(maxColumn, box.endColumn)
    let sectionFormulas = 0
    section.values.forEach((row, r) => {
      for (let c = 0; c < width; c++) {
        const value = row[c] ?? null
        const at = cellAddress(box.startRow + r, box.startColumn + c)
        if (typeof value === 'string' && value.startsWith('=')) {
          formulas++
          sectionFormulas++
          formulaCells.push({ at, formula: value })
        } else if (section.role === 'input' && value !== null && value !== '') inputs++
        if (diffs.length < MAX_DETAIL && value !== null && value !== '') {
          const before = existing ? readCell(existing, box.startRow + r, box.startColumn + c, spills) : null
          diffs.push({ address: at, before: before ? before.formula ?? show(before.value) : '', after: show(value) })
        }
        if (existing) preview.push({ sheetId: existing.getSheetId(), row: box.startRow + r, column: box.startColumn + c, text: show(value) })
      }
    })
    const range = `${cellAddress(box.startRow, box.startColumn)}${height * width > 1 ? `:${cellAddress(box.endRow, box.endColumn)}` : ''}`
    lines.push(`${section.role[0].toUpperCase()}${section.role.slice(1)} ${range}${sectionFormulas ? ` (${plural(sectionFormulas, 'formula')})` : ''}${section.number_format ? `, format ${section.number_format}` : ''}`)
  }
  if (existing && model && (maxRow >= model.getRowCount() || maxColumn >= model.getColumnCount())) {
    throw new ToolError(`The build runs past the end of ${name} (${model.getRowCount()} rows, ${model.getColumnCount()} columns).`)
  }
  const names = (input.names as Array<{ name: string; cell: string; comment?: string }> | undefined) ?? []
  const functions = supportedFunctionNames(injectorOf(ctx))
  const clashes = names.filter((n) => functions.has(n.name.toUpperCase())).map((n) => `"${n.name}" (the ${n.name.toUpperCase()} function)`)
  if (clashes.length) throw new ToolError(`Defined names must not be function names: ${clashes.join(', ')}. Choose another name, e.g. ${names.find((n) => functions.has(n.name.toUpperCase()))!.name}Rate or Input${names.find((n) => functions.has(n.name.toUpperCase()))!.name}.`)
  const problems = formulaProblems(ctx, formulaCells, names.map((n) => n.name))
  if (problems.length) throw new ToolError(`Formulas the app cannot calculate: ${problems.join('; ')}`)

  for (const entry of names) {
    const box = localRange(entry.cell)!
    lines.push(`Name ${entry.name} = ${quoteSheet(name)}!${absolute(box)}`)
  }
  const widths = (input.column_widths as Array<{ column: string; width: number }> | undefined) ?? []
  if (widths.length) lines.push(`Column widths: ${widths.map((w) => `${w.column.toUpperCase()} ${w.width}px`).join(', ')}`)
  const freeze = input.freeze as { rows: number; columns: number } | undefined
  if (freeze) lines.push(freeze.rows || freeze.columns ? `Freeze ${plural(freeze.rows, 'row')} and ${plural(freeze.columns, 'column')}` : 'Unfreeze panes')
  const chart = input.chart as { chart_type: string; range: string; title?: string } | undefined
  if (chart) lines.push(`${chart.chart_type[0].toUpperCase()}${chart.chart_type.slice(1)} chart of ${chart.range.toUpperCase()}${chart.title ? ` titled "${chart.title}"` : ''}`)

  const parts = [formulas && plural(formulas, 'formula'), inputs && plural(inputs, 'input'), names.length && plural(names.length, 'name'), chart && 'a chart'].filter(Boolean)
  const summary = `${existing ? 'Build on' : 'Create'} sheet "${existing?.getSheetName() ?? name}"${parts.length ? `: ${parts.join(', ')}` : ''}`
  const cellCount = boxes.reduce((n, b) => n + (b.endRow - b.startRow + 1) * (b.endColumn - b.startColumn + 1), 0)
  const targets: SheetRange[] = existing ? boxes.map((b) => ({ sheetId: existing.getSheetId(), ...b })) : []
  return {
    id, tool: 'build_sheet',
    input: { ...input, sheet: existing?.getSheetName() ?? name, rows: Math.max(NEW_ROWS, maxRow + 50), columns: Math.max(NEW_COLUMNS, maxColumn + 5) },
    summary,
    lines,
    cells: diffs.length && cellCount <= MAX_DETAIL ? diffs : null,
    targets,
    preview: preview.length <= 2000 ? preview : [],
  }
}

function absolute(box: Box): string {
  const a = cellAddress(box.startRow, box.startColumn).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2')
  if (box.startRow === box.endRow && box.startColumn === box.endColumn) return a
  return `${a}:${cellAddress(box.endRow, box.endColumn).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2')}`
}

/** Creates the sheets the build_sheet changes need, before any cell is written, so formulas across them resolve. */
export function createBuildSheets(ctx: ToolContext, changes: Change[]): void {
  const workbook = activeWorkbook(ctx.univerAPI)
  const active = workbook.getActiveSheet()
  let created = false
  for (const change of changes) {
    if (change.tool !== 'build_sheet' || findSheet(ctx, String(change.input.sheet))) continue
    workbook.insertSheet(String(change.input.sheet), {
      index: workbook.getSheets().length,
      sheet: { rowCount: Number(change.input.rows) || NEW_ROWS, columnCount: Number(change.input.columns) || NEW_COLUMNS },
    })
    created = true
  }
  // Adding a sheet switches to it; stay where the user was until the build is written.
  if (created) workbook.setActiveSheet(active)
}

export async function applyBuild(ctx: ToolContext, change: Change): Promise<string | void> {
  const input = change.input
  const sheet = sheetByName(ctx.univerAPI, String(input.sheet))
  for (const section of input.sections as Section[]) {
    const box = localRange(section.range)!
    const width = Math.max(...section.values.map((row) => row.length))
    const cells: ICellData[][] = section.values.map((row) => Array.from({ length: width }, (_, c) => {
      const value = row[c] ?? null
      const s = roleStyle(section.role, value, section)
      if (value === null || value === '') return { v: null, f: null, si: null, s } as ICellData
      if (typeof value === 'string' && value.startsWith('=')) return { f: value, v: null, si: null, s } as ICellData
      return { v: value, f: null, si: null, s } as ICellData
    }))
    sheet.getRange(box.startRow, box.startColumn, section.values.length, width).setValues(cells as never)
  }
  for (const entry of (input.column_widths as Array<{ column: string; width: number }> | undefined) ?? []) {
    const [a, b = a] = entry.column.trim().split(':')
    const start = columnIndex(a)
    const end = columnIndex(b)
    sheet.setColumnWidths(Math.min(start, end), Math.abs(end - start) + 1, entry.width)
  }
  const freeze = input.freeze as { rows: number; columns: number } | undefined
  if (freeze) applyFreeze(sheet, freeze.rows, freeze.columns)
  const workbook = activeWorkbook(ctx.univerAPI)
  for (const entry of (input.names as Array<{ name: string; cell: string; comment?: string }> | undefined) ?? []) {
    defineName(workbook, entry.name, `${quoteSheet(sheet.getSheetName())}!${absolute(localRange(entry.cell)!)}`, entry.comment)
  }
  const chart = input.chart as { chart_type: string; range: string; title?: string } | undefined
  if (chart) {
    if (!ctx.features) return 'no chart: charts are not available here'
    const box = localRange(chart.range)!
    try {
      const chartId = await ctx.features.createChart(chart.chart_type, { sheetId: sheet.getSheetId(), ...box }, chart.title ?? null)
      return `chart ${chartId}`
    } catch (error) {
      return `no chart: ${error instanceof Error ? error.message : String(error)}`
    }
  }
}

function defineName(workbook: ReturnType<typeof activeWorkbook>, name: string, refersTo: string, comment?: string): void {
  const existing = workbook.getDefinedName(name)
  if (existing) {
    existing.setFormula(refersTo)
    if (comment) existing.setComment(comment)
    return
  }
  let builder = workbook.newDefinedNameBuilder().setName(name).setFormula(refersTo)
  if (comment) builder = builder.setComment(comment)
  workbook.insertDefinedNameBuilder(builder.build())
}

function applyFreeze(sheet: FWorksheet, rows: number, columns: number): void {
  if (!rows && !columns) sheet.cancelFreeze()
  else sheet.setFreeze({ xSplit: columns, ySplit: rows, startRow: rows, startColumn: columns })
}

// ------------------------------------------------------------------ layout tools

export function prepareWidths(ctx: ToolContext, id: string, input: Input): Change {
  const sheet = sheetByName(ctx.univerAPI, input.sheet as string | undefined)
  const columns = input.columns as Array<{ column: string; width: number }>
  const lines = columns.map((w) => `${w.column.toUpperCase()}: ${w.width}px`)
  return { id, tool: 'set_column_widths', input: { ...input, sheet: sheet.getSheetName() }, summary: `Set column widths in ${sheet.getSheetName()} (${lines.join(', ')})`, lines: [], cells: null, targets: [], preview: [] }
}

export function applyWidths(ctx: ToolContext, change: Change): void {
  const sheet = sheetByName(ctx.univerAPI, String(change.input.sheet))
  for (const entry of change.input.columns as Array<{ column: string; width: number }>) {
    const [a, b = a] = entry.column.trim().split(':')
    const start = columnIndex(a)
    const end = columnIndex(b)
    sheet.setColumnWidths(Math.min(start, end), Math.abs(end - start) + 1, entry.width)
  }
}

export function prepareFreeze(ctx: ToolContext, id: string, input: Input): Change {
  const sheet = sheetByName(ctx.univerAPI, input.sheet as string | undefined)
  const rows = Number(input.rows)
  const columns = Number(input.columns)
  const summary = rows || columns ? `Freeze ${plural(rows, 'row')} and ${plural(columns, 'column')} in ${sheet.getSheetName()}` : `Unfreeze panes in ${sheet.getSheetName()}`
  return { id, tool: 'freeze_panes', input: { ...input, sheet: sheet.getSheetName() }, summary, lines: [], cells: null, targets: [], preview: [] }
}

export function applyFreezeChange(ctx: ToolContext, change: Change): void {
  applyFreeze(sheetByName(ctx.univerAPI, String(change.input.sheet)), Number(change.input.rows), Number(change.input.columns))
}

/** Built-in cell style names (the workbook's own custom styles are applied by name too when the app has them). */
export const CELL_STYLE_NAMES: readonly string[] = BUILTIN_STYLE_NAMES

export function prepareCellStyle(ctx: ToolContext, id: string, input: Input): Change {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(input.range))
  const style = CELL_STYLE_NAMES.find((name) => name.toLowerCase() === String(input.style).trim().toLowerCase())!
  const where = `${quoteSheet(sheet.getSheetName())}!${cellAddress(range.startRow, range.startColumn)}:${cellAddress(range.endRow, range.endColumn)}`
  return {
    id, tool: 'apply_cell_style', input: { ...input, range: where, style },
    summary: `Apply the "${style}" cell style to ${where}`,
    lines: [], cells: null, targets: [{ sheetId: sheet.getSheetId(), ...range }], preview: [],
  }
}

export function applyCellStyle(ctx: ToolContext, change: Change): void {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(change.input.range))
  const rows = range.endRow - range.startRow + 1
  const columns = range.endColumn - range.startColumn + 1
  const commands = injectorOf(ctx).get(ICommandService)
  if (commands.hasCommand(APPLY_STYLE_COMMAND)) {
    // The workbook feature applies styles to the selection, follows the workbook theme and records the style for export.
    const workbook = activeWorkbook(ctx.univerAPI)
    workbook.setActiveSheet(sheet)
    sheet.getRange(range.startRow, range.startColumn, rows, columns).activate()
    void commands.syncExecuteCommand(APPLY_STYLE_COMMAND, { name: change.input.style })
    return
  }
  const named = builtinStyles(themeById(DEFAULT_THEME_ID).palette).find((s) => s.name === change.input.style)
  if (!named) throw new ToolError(`There is no cell style named "${String(change.input.style)}".`)
  const model = sheet.getSheet()
  const cells: ICellData[][] = []
  for (let r = 0; r < rows; r++) {
    const row: ICellData[] = []
    for (let c = 0; c < columns; c++) row.push({ s: applyNamedStyle(model.getCellStyle(range.startRow + r, range.startColumn + c) as IStyleData | null, named) ?? {} })
    cells.push(row)
  }
  sheet.getRange(range.startRow, range.startColumn, rows, columns).setValues(cells as never)
}

// ------------------------------------------------------------------ fix_formula

export function prepareFix(ctx: ToolContext, id: string, input: Input): Change {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(input.cell))
  if (range.startRow !== range.endRow || range.startColumn !== range.endColumn) throw new ToolError('Give a single cell such as "C7".')
  const formula = String(input.formula).trim()
  const problems = formulaProblems(ctx, [{ at: cellAddress(range.startRow, range.startColumn), formula }])
  if (problems.length) throw new ToolError(problems.join('; '))
  const spills = spillsOf(ctx.univerAPI, sheet)
  const at = cellAddress(range.startRow, range.startColumn)
  const before = readCell(sheet, range.startRow, range.startColumn, spills)
  const where = `${quoteSheet(sheet.getSheetName())}!${at}`
  const diffs: CellDiff[] = [{ address: at, before: before.formula ?? show(before.value), after: formula }]
  const targets: SheetRange[] = [{ sheetId: sheet.getSheetId(), startRow: range.startRow, endRow: range.startRow, startColumn: range.startColumn, endColumn: range.startColumn }]
  let clear: string | undefined
  if (typeof input.clear === 'string' && input.clear.trim()) {
    const box = localRange(input.clear.split('!').pop()!.trim())!
    if (box.startRow <= range.startRow && range.startRow <= box.endRow && box.startColumn <= range.startColumn && range.startColumn <= box.endColumn) {
      throw new ToolError('clear must not include the cell being fixed.')
    }
    clear = `${cellAddress(box.startRow, box.startColumn)}:${cellAddress(box.endRow, box.endColumn)}`
    for (let row = box.startRow; row <= box.endRow; row++) {
      for (let column = box.startColumn; column <= box.endColumn; column++) {
        const cell = readCell(sheet, row, column, spills)
        if (cell.value !== null || cell.formula) diffs.push({ address: cellAddress(row, column), before: cell.formula ?? show(cell.value), after: '' })
      }
    }
    targets.push({ sheetId: sheet.getSheetId(), ...box })
  }
  return {
    id, tool: 'fix_formula',
    input: { ...input, cell: where, formula, ...(clear ? { clear } : {}) },
    summary: `Fix ${where}: ${before.formula ?? show(before.value)} → ${formula}${clear ? `, and empty ${clear.split(':')[0] === clear.split(':')[1] ? clear.split(':')[0] : clear}` : ''}`,
    lines: [String(input.explanation ?? '').trim(), ...(clear ? [`Empties ${clear} first (it blocks the result).`] : [])].filter(Boolean),
    cells: diffs.slice(0, MAX_DETAIL),
    targets,
    preview: [{ sheetId: sheet.getSheetId(), row: range.startRow, column: range.startColumn, text: formula }],
  }
}

export function applyFix(ctx: ToolContext, change: Change): void {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(change.input.cell))
  if (typeof change.input.clear === 'string') {
    const box = localRange(change.input.clear)!
    const rows = box.endRow - box.startRow + 1
    const columns = box.endColumn - box.startColumn + 1
    sheet.getRange(box.startRow, box.startColumn, rows, columns).setValues(Array.from({ length: rows }, () => Array.from({ length: columns }, () => ({ v: null, f: null, si: null }))) as never)
  }
  sheet.getRange(range.startRow, range.startColumn).setValues([[{ f: String(change.input.formula), v: null, si: null }]] as never)
}

const showEval = (value: EvalValue | CellScalar): string => {
  if (value === null || typeof value !== 'object') return show(value as CellScalar)
  if (value.type === 'array') return `{${value.rows}×${value.columns} array}`
  if (value.type === 'lambda') return '(LAMBDA)'
  return show(scalarOf(value))
}

/**
 * The values a fix_formula change would produce, worked out before the user decides: the new
 * formula evaluated in its cell (and, when it returns an array, the area it spills over), then
 * the cells that depend on it recalculated with the new value by the what-if scratch evaluator.
 * Nothing is written.
 */
export async function previewFix(ctx: ToolContext, change: Change): Promise<ValuePreview[]> {
  const { sheet, range } = resolveRange(ctx.univerAPI, String(change.input.cell))
  const cell = { sheetId: sheet.getSheetId(), row: range.startRow, column: range.startColumn }
  const spills = spillsOf(ctx.univerAPI, sheet)
  const current = (row: number, column: number, on = sheet) => show(readCell(on, row, column, on === sheet ? spills : spillsOf(ctx.univerAPI, on)).value)
  const [result] = await evaluateIn(ctx, cell, [String(change.input.formula).replace(/^=/, '')])
  const out: ValuePreview[] = []
  const cleared = typeof change.input.clear === 'string' ? localRange(change.input.clear) : null
  if (result?.type === 'array') {
    // The anchor and the cells it spills over, row by row (the evaluator returns the first items).
    let index = 0
    for (let r = 0; r < result.rows && out.length < MAX_PREVIEW; r++) {
      for (let c = 0; c < result.columns && out.length < MAX_PREVIEW; c++) {
        const item = result.items[index++]
        if (!item) break
        out.push({ address: cellAddress(range.startRow + r, range.startColumn + c), before: current(range.startRow + r, range.startColumn + c), after: show(scalarOf(item)), kind: r || c ? 'spill' : 'cell' })
      }
    }
    if (result.rows * result.columns > out.length) out.push({ address: `${cellAddress(range.startRow, range.startColumn)}#`, before: '', after: `${result.rows}×${result.columns} values in all`, kind: 'spill' })
  } else {
    out.push({ address: cellAddress(range.startRow, range.startColumn), before: current(range.startRow, range.startColumn), after: showEval(result ?? null), kind: 'cell' })
    if (result && result.type !== 'lambda') {
      const dependents = (await dependentsOf(ctx, cell, 60)).slice(0, MAX_PREVIEW - 1)
      const after = dependents.length ? await whatIf(ctx, [{ cell, value: scalarOf(result) }], dependents) : null
      const workbook = activeWorkbook(ctx.univerAPI)
      dependents.forEach((dep, i) => {
        const on = workbook.getSheetBySheetId(dep.sheetId) ?? sheet
        const prefix = dep.sheetId === sheet.getSheetId() ? '' : `${quoteSheet(on.getSheetName())}!`
        out.push({ address: `${prefix}${cellAddress(dep.row, dep.column)}`, before: current(dep.row, dep.column, on), after: after ? show(after[i]) : '?', kind: 'dependent' })
      })
    }
  }
  if (cleared) {
    for (let row = cleared.startRow; row <= cleared.endRow; row++) {
      for (let column = cleared.startColumn; column <= cleared.endColumn; column++) {
        const at = cellAddress(row, column)
        if (out.some((p) => p.address === at)) continue
        const before = current(row, column)
        if (before !== '' && out.length < MAX_PREVIEW * 2) out.push({ address: at, before, after: '', kind: 'cleared' })
      }
    }
  }
  return out
}
