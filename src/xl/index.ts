/**
 * Excel's ribbon buttons that this app had no command for: Home (indent, the Underline, Merge &
 * Centre and Currency menus, Row Height, Column Width, Tab Colour, Move or Copy Sheet, Fill Up,
 * Left and Series, Clear Comments and Hyperlinks), Insert (the chart families, Recommended
 * PivotTables, Screenshot, WordArt, Equation, Symbol), Page Layout (headings), Formulas (Recently
 * Used, More Functions), Data (one Refresh All, connection Properties), Review (comment Delete,
 * Previous, Next and Show/Hide, Workbook Statistics, Always Open Read-Only) and View (Page Layout,
 * Zoom to Selection, New Window, the Show ticks). Buttons Excel has that are not built are in
 * their Excel place, greyed, saying so (`NOT_AVAILABLE` in src/univer/ribbon-layout.ts).
 *
 * Installed just before src/univer/ribbon-arrange.ts, which puts every button in Excel's place.
 * The dialogs are a lazy chunk (./dialogs.tsx).
 */
import { IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import { SheetsThreadCommentPopupService } from '@univerjs/preset-sheets-thread-comment'
import type { FUniver, IDisposable, IRange, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IContextService, IUndoRedoService } from '@univerjs/presets'
import { IDescriptionService } from '@univerjs/engine-formula'
import { BehaviorSubject, Observable, of } from 'rxjs'
import { appActions, onDocumentEvent } from '../app/documents'
import { testHooks } from '../app/test-hooks'
import { getController as getChartsController } from '../charts/current'
import { connectionsController } from '../connections'
import { loadDataController } from '../data'
import { loadObjectsController } from '../objects'
import { createShape, defaultText, nextName } from '../objects/model'
import { CHART_FAMILY_IDS, NOT_AVAILABLE } from '../univer/ribbon-layout'
import { ReadOnlyFlag } from './flags'
import { indentOf, indentPadding } from './indent'
import { type Entry, ribbonNodes } from './nodes'
import { readRecent, withRecent, writeRecent } from './recent'
import { recommendPivots } from './recommend-pivots'
import { seriesValues } from './series'
import { workbookStatistics } from './stats'
import { adoptWindowCopy, openWindowCopy } from './window'

export const NOT_AVAILABLE_TOOLTIP = 'Not available in Spreads yet'

const SET_STYLE = 'sheet.command.set-style'
const INSERT_FUNCTION = 'formula-ui.operation.insert-function'
/** Univer's TextDecoration.DOUBLE and HorizontalAlign.CENTER. */
const DOUBLE = 10
const CENTER = 2
/** Cells changed at once by Increase/Decrease Indent before it keeps to the cells with content. */
const INDENT_CELLS_MAX = 20_000

/** Home › Currency ▾: the symbol and its format (two decimals, none for the yen). */
export const CURRENCIES: ReadonlyArray<[key: string, label: string, format: string]> = [
  ['usd', '$ Dollar', '"$"#,##0.00'],
  ['gbp', '£ Pound', '"£"#,##0.00'],
  ['eur', '€ Euro', '"€"#,##0.00'],
  ['jpy', '¥ Yen', '"¥"#,##0'],
  ['chf', 'CHF Swiss Franc', '"CHF" #,##0.00'],
]

/** Insert › Charts: the entries of each family dropdown, [type, subtype, name]. */
export const CHART_FAMILIES: Record<string, { title: string; tooltip: string; icon: string; entries: Array<[type: string, subtype: string, label: string]> }> = {
  'xl.chart.column': { title: 'Column or Bar', tooltip: 'Insert a column or bar chart', icon: 'xl-chart-column-icon', entries: [
    ['column', 'clustered', 'Clustered Column'], ['column', 'stacked', 'Stacked Column'], ['column', 'percent', '100% Stacked Column'],
    ['bar', 'clustered', 'Clustered Bar'], ['bar', 'stacked', 'Stacked Bar'], ['bar', 'percent', '100% Stacked Bar'],
  ] },
  'xl.chart.hierarchy': { title: 'Hierarchy', tooltip: 'Insert a treemap or sunburst chart', icon: 'xl-chart-hierarchy-icon', entries: [['treemap', 'default', 'Treemap'], ['sunburst', 'default', 'Sunburst']] },
  'xl.chart.waterfall': { title: 'Waterfall, Funnel or Stock', tooltip: 'Insert a waterfall, funnel or stock chart', icon: 'xl-chart-waterfall-icon', entries: [
    ['waterfall', 'default', 'Waterfall'], ['funnel', 'default', 'Funnel'],
    ['stock', 'hlc', 'Stock: High-Low-Close'], ['stock', 'ohlc', 'Stock: Open-High-Low-Close'], ['stock', 'vhlc', 'Stock: Volume-High-Low-Close'], ['stock', 'vohlc', 'Stock: Volume-Open-High-Low-Close'],
  ] },
  'xl.chart.line': { title: 'Line or Area', tooltip: 'Insert a line or area chart', icon: 'xl-chart-line-icon', entries: [
    ['line', 'plain', 'Line'], ['line', 'markers', 'Line with Markers'], ['line', 'smooth', 'Smooth Line'], ['line', 'stacked', 'Stacked Line'], ['line', 'step', 'Step Line'],
    ['area', 'plain', 'Area'], ['area', 'stacked', 'Stacked Area'], ['area', 'percent', '100% Stacked Area'],
  ] },
  'xl.chart.statistical': { title: 'Statistical', tooltip: 'Insert a histogram, Pareto, box and whisker or heatmap chart', icon: 'xl-chart-statistical-icon', entries: [
    ['histogram', 'histogram', 'Histogram'], ['histogram', 'pareto', 'Pareto'], ['boxplot', 'default', 'Box and Whisker'], ['heatmap', 'default', 'Heatmap'],
  ] },
  'xl.chart.combo': { title: 'Combo', tooltip: 'Insert a combo chart: columns and a line', icon: 'xl-chart-combo-icon', entries: [['combo', 'default', 'Clustered Column and Line']] },
  'xl.chart.pie': { title: 'Pie or Doughnut', tooltip: 'Insert a pie, doughnut or gauge chart', icon: 'xl-chart-pie-icon', entries: [['pie', 'pie', 'Pie'], ['pie', 'doughnut', 'Doughnut'], ['gauge', 'default', 'Gauge']] },
  'xl.chart.scatter': { title: 'X Y (Scatter) or Bubble', tooltip: 'Insert a scatter or bubble chart', icon: 'xl-chart-scatter-icon', entries: [
    ['scatter', 'markers', 'Scatter'], ['scatter', 'lines', 'Scatter with Straight Lines'], ['bubble', 'default', 'Bubble'],
  ] },
  'xl.chart.map': { title: 'Map or Radar', tooltip: 'Insert a filled map or a radar chart', icon: 'xl-chart-map-icon', entries: [
    ['map', 'world', 'Filled Map (Countries)'], ['map', 'us', 'Filled Map (US States)'], ['radar', 'line', 'Radar'], ['radar', 'filled', 'Filled Radar'],
  ] },
}

/** Insert › WordArt: large styled text in a box with no fill or outline. */
export const WORDART: ReadonlyArray<{ key: string; label: string; font: string; color: string; bold: boolean; italic: boolean }> = [
  { key: 'blue', label: 'Fill: Blue, Bold', font: 'Arial', color: '#1f5fbf', bold: true, italic: false },
  { key: 'orange', label: 'Fill: Orange, Bold', font: 'Arial', color: '#d9601a', bold: true, italic: false },
  { key: 'green', label: 'Fill: Green, Italic', font: 'Georgia', color: '#1a7f37', bold: true, italic: true },
  { key: 'black', label: 'Fill: Black, Serif', font: 'Georgia', color: '#1f2329', bold: false, italic: false },
  { key: 'grey', label: 'Fill: Grey, Light', font: 'Arial', color: '#7a7f87', bold: false, italic: false },
  { key: 'purple', label: 'Fill: Purple, Bold Italic', font: 'Arial', color: '#7030a0', bold: true, italic: true },
]
export const WORDART_TEXT = 'Your text here'

/** Insert › Equation: common equations as plain Unicode maths, in a text box. */
export const EQUATIONS: ReadonlyArray<[key: string, label: string, text: string]> = [
  ['circle', 'Area of Circle', 'A = πr²'],
  ['binomial', 'Binomial Theorem', '(x + a)ⁿ = Σₖ₌₀ⁿ (n k) xᵏ aⁿ⁻ᵏ'],
  ['expansion', 'Expansion of a Sum', '(1 + x)ⁿ = 1 + nx/1! + n(n − 1)x²/2! + …'],
  ['fourier', 'Fourier Series', 'f(x) = a₀ + Σₙ₌₁^∞ (aₙ cos(nπx/L) + bₙ sin(nπx/L))'],
  ['pythagoras', 'Pythagorean Theorem', 'a² + b² = c²'],
  ['quadratic', 'Quadratic Formula', 'x = (−b ± √(b² − 4ac)) / 2a'],
  ['taylor', 'Taylor Expansion', 'eˣ = 1 + x/1! + x²/2! + x³/3! + …, −∞ < x < ∞'],
  ['trig', 'Trig Identity', 'sin α ± sin β = 2 sin ½(α ± β) cos ½(α ∓ β)'],
]

/** Formulas › More Functions: the categories (Univer's FunctionType) not on the ribbon themselves. */
const MORE_CATEGORIES: ReadonlyArray<[key: string, label: string, type: number]> = [
  ['statistical', 'Statistical', 3], ['engineering', 'Engineering', 9], ['information', 'Information', 8], ['database', 'Database', 5],
  ['compatibility', 'Compatibility', 11], ['web', 'Web', 12], ['cube', 'Cube', 10],
]

type Handler = (params?: Record<string, unknown>) => unknown

export function installExcelCommands({ univer, univerAPI }: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = univer.__getInjector()
  const menus = injector.get(IMenuManagerService)
  const commands = injector.get(ICommandService)
  const contexts = injector.get(IContextService)
  const disposables: IDisposable[] = []

  const workbook = () => univerAPI.getActiveWorkbook()
  const sheet = () => workbook()?.getActiveSheet() ?? null
  const target = () => ({ unitId: workbook()?.getId(), subUnitId: sheet()?.getSheetId() })
  const selected = (): IRange[] => (sheet()?.getSelection()?.getActiveRangeList() ?? []).map((range) => range.getRange())
  const notify = (content: string, type: 'info' | 'success' | 'warning' | 'error' = 'info') => univerAPI.showMessage({ content, type: type as never, duration: type === 'error' ? 6000 : 3000 })
  const dialogs = () => import('./dialogs')
  const exec = (id: string, params?: object) => commands.executeCommand(id, params)
  const { button, menu } = ribbonNodes({ commands, contexts, disposables, target })

  /** Emits `read()` now, when the selection or the sheet in view changes, and after every change to the workbook. */
  const watch = <T,>(read: () => T) => new Observable<T>((subscriber) => {
    let last: string | undefined
    let queued = false
    const emit = () => {
      queued = false
      let value: T
      try {
        value = read()
      } catch {
        return
      }
      const key = JSON.stringify(value)
      if (key === last) return
      last = key
      subscriber.next(value)
    }
    const later = () => {
      if (queued) return
      queued = true
      queueMicrotask(emit)
    }
    emit()
    const stops = [
      univerAPI.addEvent(univerAPI.Event.SelectionChanged, later),
      univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, later),
      commands.onCommandExecuted((command) => { if (command.type === CommandType.MUTATION) later() }),
    ]
    return () => stops.forEach((stop) => stop.dispose())
  })

  // ------------------------------------------------------------------ Home

  const activeStyle = () => (sheet()?.getActiveRange()?.getCellStyleData() ?? null) as { ul?: { s?: number; t?: number }; pd?: object; ht?: number } | null
  const underlineOf = () => {
    const ul = activeStyle()?.ul
    return !ul?.s ? 'none' : ul.t === DOUBLE ? 'double' : 'single'
  }
  let lastUnderline: 'single' | 'double' = 'single'
  const underline$ = new BehaviorSubject<string>(lastUnderline)

  /** The cells of the selection as rows and columns to restyle (whole rows or columns keep to the used area). */
  const cellsOf = (range: IRange): IRange => {
    const fSheet = sheet()
    if (!fSheet) return range
    const cells = (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1)
    if (cells <= INDENT_CELLS_MAX) return range
    return { ...range, endRow: Math.min(range.endRow, Math.max(range.startRow, fSheet.getLastRow())), endColumn: Math.min(range.endColumn, Math.max(range.startColumn, fSheet.getLastColumn())) }
  }

  const changeIndent = (delta: 1 | -1) => {
    const fWorkbook = workbook()
    const fSheet = sheet()
    if (!fWorkbook || !fSheet) return
    const worksheet = fSheet.getSheet()
    const styles = fWorkbook.getWorkbook().getStyles()
    for (const given of selected()) {
      const range = cellsOf(given)
      const value: Array<Array<ReturnType<typeof indentPadding>>> = []
      for (let r = range.startRow; r <= range.endRow; r++) {
        const row: Array<ReturnType<typeof indentPadding>> = []
        for (let c = range.startColumn; c <= range.endColumn; c++) {
          const style = styles.getStyleByCell(worksheet.getCellRaw(r, c)) as { pd?: object; ht?: number } | undefined | null
          row.push(indentPadding(indentOf(style) + delta, style?.ht))
        }
        value.push(row)
      }
      commands.syncExecuteCommand(SET_STYLE, { ...target(), range, style: { type: 'pd', value } })
    }
  }

  const eachRowSpan = (run: (start: number, count: number) => void) => selected().forEach((r) => run(r.startRow, r.endRow - r.startRow + 1))
  const eachColumnSpan = (run: (start: number, count: number) => void) => selected().forEach((r) => run(r.startColumn, r.endColumn - r.startColumn + 1))
  /** Excel shows row heights in points and column widths in characters of the default font. */
  const toPoints = (px: number) => Math.round(px * 0.75 * 100) / 100
  const toChars = (px: number) => Math.max(0, Math.round(((px - 5) / 7) * 100) / 100)

  const fill = async (direction: 'up' | 'left') => {
    const range = selected()[0]
    const fSheet = sheet()
    if (!range || !fSheet) return
    const rows = direction === 'up'
    const single = rows ? range.startRow === range.endRow : range.startColumn === range.endColumn
    // One row (or column) selected: it takes the one after it, as Excel does.
    const last = rows ? range.endRow + (single ? 1 : 0) : range.endColumn + (single ? 1 : 0)
    if (last >= (rows ? fSheet.getMaxRows() : fSheet.getMaxColumns())) return
    const sourceRange = rows ? { ...range, startRow: last, endRow: last } : { ...range, startColumn: last, endColumn: last }
    const targetRange = rows ? { ...range, endRow: last } : { ...range, endColumn: last }
    await exec('sheet.command.auto-fill', { ...target(), sourceRange, targetRange, applyType: 'COPY' })
  }

  const fillSeries = async () => {
    const fSheet = sheet()
    const range = selected()[0]
    if (!fSheet || !range) return
    const first = fSheet.getRange(range.startRow, range.startColumn)
    const start = first.getValue()
    if (typeof start !== 'number') return void notify('Fill › Series starts from a number or a date: type one in the first selected cell.', 'warning')
    const format = first.getNumberFormat?.() ?? ''
    const isDate = /[dmy]/i.test(String(format).replace(/"[^"]*"|\[[^\]]*\]/g, '')) && !/^General$/i.test(String(format))
    const wide = range.endColumn > range.startColumn && range.endRow === range.startRow
    const { askSeries } = await dialogs()
    const choice = await askSeries({ along: wide ? 'rows' : 'columns', date: isDate })
    if (!choice) return
    const along = choice.along
    if (choice.type === 'autofill') {
      const sourceRange = { ...range, endRow: range.startRow, endColumn: range.startColumn }
      await exec('sheet.command.auto-fill', { ...target(), sourceRange: along === 'rows' ? { ...sourceRange, endRow: range.endRow } : { ...sourceRange, endColumn: range.endColumn }, targetRange: range, applyType: 'SERIES' })
      return
    }
    const room = along === 'rows' ? range.endColumn - range.startColumn + 1 : range.endRow - range.startRow + 1
    const limit = along === 'rows' ? fSheet.getMaxColumns() - range.startColumn : fSheet.getMaxRows() - range.startRow
    // One cell selected and a stop value: the series runs on until the stop value, as in Excel.
    const count = room > 1 || choice.stop === null ? room : limit
    const values = seriesValues({ start, step: choice.step, stop: choice.stop, count, type: choice.type, dateUnit: choice.dateUnit })
    if (values.length < 2) return void notify('The series has no further values: check the step and stop values.', 'warning')
    const lines = along === 'rows' ? range.endRow - range.startRow + 1 : range.endColumn - range.startColumn + 1
    // Each row (or column) of the selection is its own series, from its own first cell.
    for (let line = 0; line < (room > 1 ? lines : 1); line++) {
      const head = line === 0 ? start : (along === 'rows' ? fSheet.getRange(range.startRow + line, range.startColumn) : fSheet.getRange(range.startRow, range.startColumn + line)).getValue()
      const own = line === 0 ? values : typeof head === 'number' ? seriesValues({ start: head, step: choice.step, stop: choice.stop, count, type: choice.type, dateUnit: choice.dateUnit }) : []
      if (own.length < 2) continue
      const area = along === 'rows' ? fSheet.getRange(range.startRow + line, range.startColumn, 1, own.length) : fSheet.getRange(range.startRow, range.startColumn + line, own.length, 1)
      area.setValues(along === 'rows' ? [own] : own.map((v) => [v]))
      if (isDate && format) area.setNumberFormat(String(format))
    }
  }

  const clearComments = async () => {
    const fSheet = sheet()
    if (!fSheet) return
    const ranges = sheet()?.getSelection()?.getActiveRangeList() ?? []
    const notes = (fSheet as unknown as { getNotes?: () => Array<{ row: number; col: number }> }).getNotes?.() ?? []
    let cleared = 0
    for (const fRange of ranges) {
      const r = fRange.getRange()
      const comments = (fRange as unknown as { getComments?: () => unknown[] }).getComments?.() ?? []
      cleared += comments.length
      if (comments.length) await (fRange as unknown as { clearCommentsAsync(): Promise<boolean> }).clearCommentsAsync()
      for (const note of notes) {
        if (note.row < r.startRow || note.row > r.endRow || note.col < r.startColumn || note.col > r.endColumn) continue
        ;(fSheet.getRange(note.row, note.col) as unknown as { deleteNote(): unknown }).deleteNote()
        cleared++
      }
    }
    notify(cleared ? `Cleared ${cleared} comment${cleared === 1 ? '' : 's'} and notes.` : 'The selection has no comments or notes.')
  }

  const clearHyperlinks = () => {
    const fSheet = sheet()
    if (!fSheet) return
    let cleared = 0
    for (const given of selected()) {
      const range = cellsOf({ ...given, endRow: Math.min(given.endRow, fSheet.getLastRow()), endColumn: Math.min(given.endColumn, fSheet.getLastColumn()) })
      for (let r = range.startRow; r <= range.endRow; r++) {
        for (let c = range.startColumn; c <= range.endColumn; c++) {
          const cell = fSheet.getRange(r, c) as unknown as { getHyperLinks?: () => object[]; cancelHyperLink(link: object): boolean }
          for (const link of cell.getHyperLinks?.() ?? []) if (cell.cancelHyperLink(link)) cleared++
        }
      }
    }
    notify(cleared ? `Cleared ${cleared} hyperlink${cleared === 1 ? '' : 's'}.` : 'The selection has no hyperlinks.')
  }

  const home: Record<string, Handler> = {
    // Single or double underline; choosing the kind the cell already has takes it off.
    'xl.underline': (params) => {
      const kind = params?.value === 'double' ? 'double' : params?.value === 'single' ? 'single' : lastUnderline
      lastUnderline = kind
      underline$.next(kind)
      const value = underlineOf() === kind ? { s: 0 } : kind === 'double' ? { s: 1, t: DOUBLE } : { s: 1 }
      return exec(SET_STYLE, { ...target(), style: { type: 'ul', value } })
    },
    'xl.indent.increase': () => changeIndent(1),
    'xl.indent.decrease': () => changeIndent(-1),
    // Merge the cells, then centre what is left in them.
    'xl.merge-centre': async () => {
      if (await exec('sheet.command.add-worksheet-merge-all', target())) await exec('sheet.command.set-horizontal-text-align', { ...target(), value: CENTER })
    },
    'xl.currency': (params) => {
      const format = CURRENCIES.find(([key]) => key === params?.value)?.[2] ?? CURRENCIES[0][2]
      for (const range of sheet()?.getSelection()?.getActiveRangeList() ?? []) range.setNumberFormat(format)
    },
    'xl.row-height': async () => {
      const fSheet = sheet()
      const first = selected()[0]
      if (!fSheet || !first) return
      const { askNumber } = await dialogs()
      const points = await askNumber({ title: 'Row Height', label: 'Row height', initial: toPoints(fSheet.getRowHeight(first.startRow)), min: 0, max: 409, unit: 'Points' })
      if (points === null) return
      const px = Math.round(points / 0.75)
      eachRowSpan((start, count) => (px === 0 ? fSheet.hideRows(start, count) : fSheet.setRowHeightsForced(start, count, px)))
    },
    'xl.column-width': async () => {
      const fSheet = sheet()
      const first = selected()[0]
      if (!fSheet || !first) return
      const { askNumber } = await dialogs()
      const chars = await askNumber({ title: 'Column Width', label: 'Column width', initial: toChars(fSheet.getColumnWidth(first.startColumn)), min: 0, max: 255, unit: 'Characters of the standard font' })
      if (chars === null) return
      const px = chars === 0 ? 0 : Math.round(chars * 7 + 5)
      eachColumnSpan((start, count) => (px === 0 ? fSheet.hideColumns(start, count) : fSheet.setColumnWidths(start, count, px)))
    },
    'xl.tab-colour': async () => {
      const fSheet = sheet()
      if (!fSheet) return
      const { askColour } = await dialogs()
      const colour = await askColour('Tab Colour', fSheet.getTabColor() || undefined)
      if (colour !== null) fSheet.setTabColor(colour)
    },
    'xl.move-copy-sheet': async () => {
      const fWorkbook = workbook()
      const fSheet = sheet()
      if (!fWorkbook || !fSheet) return
      const sheets = fWorkbook.getSheets()
      const { askMoveCopy } = await dialogs()
      const choice = await askMoveCopy(sheets.map((s) => s.getSheetName()), fSheet.getSheetName())
      if (!choice) return
      const from = fSheet.getIndex()
      if (choice.copy) {
        // The copy appears after the original and becomes the sheet in view; then it goes to its place.
        fWorkbook.duplicateSheet(fSheet)
        const copy = fWorkbook.getActiveSheet()
        const at = copy.getIndex()
        const to = choice.before > at ? choice.before - 1 : choice.before
        if (to !== at) fWorkbook.moveSheet(copy, to)
        return
      }
      const to = choice.before > from ? choice.before - 1 : choice.before
      if (to !== from) fWorkbook.moveSheet(fSheet, to)
    },
    // Univer's own rename works on the sheet tab only; from the ribbon the name is asked for.
    'xl.rename-sheet': async () => {
      const fWorkbook = workbook()
      const fSheet = sheet()
      if (!fWorkbook || !fSheet) return
      const { askText } = await import('../app/ask-text')
      const name = await askText({ title: 'Rename Sheet', label: 'Sheet name', initial: fSheet.getSheetName(), okLabel: 'Rename' })
      if (!name || name === fSheet.getSheetName()) return
      if (name.length > 31 || /[\\/?*[\]:]/.test(name)) return void notify('A sheet name has at most 31 characters and none of \\ / ? * [ ] :', 'warning')
      if (fWorkbook.getSheets().some((other) => other.getSheetName().toLowerCase() === name.toLowerCase())) return void notify(`There is already a sheet named “${name}”.`, 'warning')
      fSheet.setName(name)
    },
    'xl.fill-up': () => fill('up'),
    'xl.fill-left': () => fill('left'),
    'xl.fill-series': fillSeries,
    'xl.clear-comments': clearComments,
    'xl.clear-hyperlinks': clearHyperlinks,
  }

  // ------------------------------------------------------------------ Insert

  /** A text box with large styled text and no fill or outline (WordArt), or an equation. */
  const insertTextBox = async (base: string, text: string, look: { font: string; size: number; color: string; bold: boolean; italic: boolean }, size: { width: number; height: number }) => {
    const controller = await loadObjectsController()
    const unitId = workbook()?.getId()
    if (!controller || !unitId) return null
    const name = nextName(base, controller.objects(unitId).map((o) => o.spec.name))
    const spec = { ...createShape('textbox', name), fill: null, line: null, text: { ...defaultText('textbox'), ...look, underline: false, text, align: 'center' as const, vAlign: 'middle' as const } }
    const at = controller.placeFor(spec)
    return controller.insert(spec, { left: at.left, top: at.top, ...size })
  }

  const insert: Record<string, Handler> = {
    'xl.recommended-pivots': async () => {
      const controller = await loadDataController()
      const unitId = workbook()?.getId()
      const source = controller.pivots.selectionSource()
      if (!unitId || !source || source.kind !== 'range') return void notify('Select a cell in a block of data with a header row, then choose Recommended PivotTables.', 'info')
      const { rows, isDate } = controller.pivots.readCells(unitId, source)
      const ideas = recommendPivots(rows, isDate)
      if (!ideas.length) return void notify('No PivotTable to recommend: the data needs a header row and a column of labels that repeat.', 'info')
      const { askPivotIdea } = await dialogs()
      const pick = await askPivotIdea(ideas)
      if (pick === null) return
      const idea = ideas[pick]
      await controller.pivots.create(source, undefined, {
        rows: idea.rows.map((column) => ({ column })),
        columns: idea.columns.map((column) => ({ column })),
        values: idea.values.map((value) => ({ column: value.column, aggregate: value.aggregate })),
      })
    },
    // A picture of the selected cells (of the sheet's used area when one cell is selected), as they look now.
    'xl.screenshot': async () => {
      const fWorkbook = workbook()
      const fSheet = sheet()
      const active = fWorkbook?.getActiveRange()
      if (!fWorkbook || !fSheet || !active) return
      let rect = active.getRange()
      if (rect.startRow === rect.endRow && rect.startColumn === rect.endColumn) {
        rect = { ...rect, startRow: 0, startColumn: 0, endRow: Math.max(0, fSheet.getLastRow()), endColumn: Math.max(0, fSheet.getLastColumn()) }
      }
      const [{ rangeLayout, layoutPng }, controller] = await Promise.all([import('../present/picture'), loadObjectsController()])
      const layout = rangeLayout(injector, fWorkbook.getWorkbook(), fSheet.getSheet(), rect)
      const png = await layoutPng(layout, 2)
      if (!png || !controller) return void notify('The picture could not be drawn.', 'error')
      let binary = ''
      for (let i = 0; i < png.length; i += 0x8000) binary += String.fromCharCode(...png.subarray(i, i + 0x8000))
      // Points to pixels, like a linked picture of the same cells.
      const id = controller.insertImage(`data:image/png;base64,${btoa(binary)}`, { width: layout.width / 0.75, height: layout.height / 0.75 }, 'Screenshot')
      if (!id) notify('The picture could not be inserted.', 'error')
    },
    'xl.wordart': async (params) => {
      const style = WORDART.find((item) => item.key === params?.value) ?? WORDART[0]
      await insertTextBox('WordArt', WORDART_TEXT, { font: style.font, size: 36, color: style.color, bold: style.bold, italic: style.italic }, { width: 380, height: 70 })
    },
    'xl.equation': async (params) => {
      const equation = EQUATIONS.find(([key]) => key === params?.value) ?? EQUATIONS[0]
      await insertTextBox('Equation', equation[2], { font: 'Cambria Math', size: 16, color: '#000000', bold: false, italic: true }, { width: Math.max(160, equation[2].length * 11 + 30), height: 44 })
    },
    // Into the cell being edited (it is committed first), else the active cell: added to its text.
    'xl.symbol': async () => {
      const fWorkbook = workbook()
      if (fWorkbook?.isCellEditing?.()) await fWorkbook.endEditingAsync(true)
      const { openSymbols } = await dialogs()
      await openSymbols((symbol) => {
        const cell = workbook()?.getActiveSheet()?.getSelection()?.getCurrentCell()
        const fSheet = sheet()
        if (!cell || !fSheet) return
        const range = fSheet.getRange(cell.actualRow, cell.actualColumn)
        const formula = range.getFormula()
        if (formula) return void notify('The cell holds a formula: the symbol was not added. Choose a cell with text, or an empty one.', 'warning')
        const before = range.getValue()
        range.setValue(`${before === null || before === undefined ? '' : String(before)}${symbol}`)
      })
    },
  }

  // ------------------------------------------------------------------ Page Layout and View

  const SET_HEADINGS = 'xl.mutation.set-headings'
  const headingsHidden = (fSheet = sheet()) => {
    const config = fSheet?.getSheet().getConfig()
    return !!(config?.rowHeader?.hidden || config?.columnHeader?.hidden)
  }
  disposables.push(commands.registerCommand({
    id: SET_HEADINGS,
    type: CommandType.MUTATION,
    handler: (_accessor, params?: { unitId: string; subUnitId: string; hidden: boolean }) => {
      const fSheet = params ? univerAPI.getWorkbook(params.unitId)?.getSheetBySheetId(params.subUnitId) : null
      if (!fSheet || !params) return false
      const config = fSheet.getSheet().getConfig()
      config.rowHeader = { ...config.rowHeader, hidden: params.hidden ? 1 : 0 }
      config.columnHeader = { ...config.columnHeader, hidden: params.hidden ? 1 : 0 }
      // The canvas follows through Univer's own header-size commands (they move the viewports).
      const sized = fSheet as unknown as { setRowHeaderWidth?(size: number): unknown; setColumnHeaderHeight?(size: number): unknown }
      try {
        sized.setRowHeaderWidth?.(params.hidden ? 0 : config.rowHeader.width || 46)
        sized.setColumnHeaderHeight?.(params.hidden ? 0 : config.columnHeader.height || 20)
      } catch {
        // No canvas (a workbook not on screen): the setting alone is enough.
      }
      return true
    },
  }))
  const headings$ = watch(() => !headingsHidden())

  const view: Record<string, Handler> = {
    'xl.toggle-headings': () => {
      const { unitId, subUnitId } = target()
      if (!unitId || !subUnitId) return
      const hidden = !headingsHidden()
      const redo = { id: SET_HEADINGS, params: { unitId, subUnitId, hidden } }
      const undo = { id: SET_HEADINGS, params: { unitId, subUnitId, hidden: !hidden } }
      if (commands.syncExecuteCommand(redo.id, redo.params)) injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    },
    // The zoom at which the selected cells fill the window (10% to 400%), scrolled to them.
    'xl.zoom-selection': async () => {
      const fSheet = sheet()
      const range = selected()[0]
      const { unitId, subUnitId } = target()
      const canvas = unitId ? document.getElementById(`univer-sheet-main-canvas_${unitId}`) : null
      const skeleton = fSheet?.getSkeleton() as unknown as { rowHeaderWidth: number; columnHeaderHeight: number; rowHeightAccumulation: number[]; columnWidthAccumulation: number[] } | null | undefined
      if (!fSheet || !range || !canvas || !skeleton?.columnWidthAccumulation) return
      const span = (acc: number[], from: number, to: number) => (acc[Math.min(to, acc.length - 1)] ?? 0) - (from > 0 ? acc[from - 1] ?? 0 : 0)
      const width = span(skeleton.columnWidthAccumulation, range.startColumn, range.endColumn)
      const height = span(skeleton.rowHeightAccumulation, range.startRow, range.endRow)
      const box = canvas.getBoundingClientRect()
      const current = fSheet.getZoom()
      // Room for the cells: the canvas less the headings (drawn at the zoom) and the scroll bars.
      const fit = (zoom: number) => Math.min((box.width - skeleton.rowHeaderWidth * zoom - 24) / width, (box.height - skeleton.columnHeaderHeight * zoom - 24) / height)
      let zoom = fit(current)
      zoom = Math.max(0.1, Math.min(4, Math.floor(fit(zoom) * 100) / 100))
      await exec('sheet.command.set-zoom-ratio', { unitId, subUnitId, zoomRatio: zoom })
      fSheet.scrollToCell(range.startRow, range.startColumn)
    },
    // The print preview is the nearest thing to Excel's Page Layout view (the status bar opens it too).
    'xl.view.page-layout': () => exec('print.open-preview'),
    'xl.new-window': () => openWindowCopy(univerAPI, notify),
  }

  // ------------------------------------------------------------------ Formulas

  const recent$ = new BehaviorSubject<string[]>(readRecent())
  disposables.push(commands.onCommandExecuted((command) => {
    if (command.id !== INSERT_FUNCTION) return
    const name = (command.params as { value?: unknown } | undefined)?.value
    if (typeof name !== 'string') return
    const next = withRecent(recent$.value, name)
    writeRecent(next)
    recent$.next(next)
  }))
  const recentOptions$ = new Observable<Array<{ label: string; value: string }>>((subscriber) => {
    const subscription = recent$.subscribe((list) => subscriber.next(list.map((name) => ({ label: name, value: name }))))
    return () => subscription.unsubscribe()
  })

  const formulas: Record<string, Handler> = {
    'xl.fx.category': async (params) => {
      const category = MORE_CATEGORIES.find(([key]) => key === params?.value)
      if (!category) return
      const descriptions = injector.get(IDescriptionService) as unknown as { getSearchListByType(type: number): Array<{ name: string; desc?: string }> }
      const items = descriptions.getSearchListByType(category[2]).map((item) => ({ name: item.name, description: typeof item.desc === 'string' ? item.desc : undefined })).sort((a, b) => a.name.localeCompare(b.name))
      if (!items.length) return void notify(`There are no ${category[1]} functions in this app yet.`, 'info')
      const { pickFromList } = await dialogs()
      const name = await pickFromList({ title: `${category[1]} Functions`, items })
      if (name) await exec(INSERT_FUNCTION, { value: name })
    },
  }

  // ------------------------------------------------------------------ Data

  const data: Record<string, Handler> = {
    // Everything that is fetched or built from data: connections, queries, linked data types, pivots.
    'xl.refresh-all': async () => {
      const done: string[] = []
      const run = async (label: string, has: () => boolean | Promise<boolean>, id: string, params?: object) => {
        try {
          if (!commands.hasCommand(id) || !(await has())) return
          await exec(id, params)
          done.push(label)
        } catch {
          // Each part reports its own failure; the others still refresh.
        }
      }
      const unitId = workbook()?.getId()
      const connections = connectionsController()
      await run('connections', () => (connections?.list().length ?? 0) > 0, 'connections.refresh-all')
      await run('queries', () => hasQueries(unitId), 'query.refresh-all')
      await run('linked data', () => hasLinked(unitId), 'linked.refresh')
      await run('PivotTables', async () => !!unitId && (await pivotCount(unitId)) > 0, 'sheet-data.refresh-all')
      notify(done.length ? `Refreshing ${done.join(', ')}.` : 'Nothing to refresh: this workbook has no connections, queries, linked data or PivotTables.', done.length ? 'success' : 'info')
    },
    // The connection that fills the selected cells (or the only one), opened for editing.
    'xl.connection-properties': () => {
      const controller = connectionsController()
      const list = controller?.list() ?? []
      if (!controller || !list.length) return void notify('This workbook has no data connections. Use Data › Get Data to add one.', 'info')
      const cell = workbook()?.getActiveRange()?.getRange()
      const sheetId = sheet()?.getSheetId()
      const here = list.find((c) => {
        const area = c.area as { sheetId?: string; startRow?: number; endRow?: number; startColumn?: number; endColumn?: number } | null | undefined
        return !!area && !!cell && area.sheetId === sheetId && cell.startRow >= (area.startRow ?? 0) && cell.startRow <= (area.endRow ?? -1) && cell.startColumn >= (area.startColumn ?? 0) && cell.startColumn <= (area.endColumn ?? -1)
      })
      const one = here ?? (list.length === 1 ? list[0] : null)
      controller.openPanel(one ? { mode: 'edit', id: one.id } : { mode: 'list' })
      if (!one) notify('Select a cell of a connection\'s data to open its properties, or choose a connection in the list.', 'info')
    },
  }
  const hasQueries = (unitId: string | undefined) => !!unitId && queryCount(unitId) > 0
  const resourceText = (unitId: string, name: string): string => {
    const snapshot = univerAPI.getWorkbook(unitId)?.save() as { resources?: Array<{ name: string; data: string }> } | undefined
    return snapshot?.resources?.find((resource) => resource.name === name)?.data ?? ''
  }
  const queryCount = (unitId: string) => {
    try {
      const parsed = JSON.parse(resourceText(unitId, 'SHEET_QUERIES_PLUGIN') || '{}') as { queries?: unknown[] }
      return Array.isArray(parsed.queries) ? parsed.queries.length : 0
    } catch {
      return 0
    }
  }
  const hasLinked = (unitId: string | undefined) => !!unitId && /"type":"(stock|geography)"/.test(resourceText(unitId, 'SHEET_LINKED_DATA_PLUGIN'))
  const pivotCount = async (unitId: string) => {
    const { dataStore } = await import('../data')
    return dataStore()?.pivots(unitId).length ?? 0
  }

  // ------------------------------------------------------------------ Review

  type Comment = { getRange(): { getRow(): number; getColumn(): number } | null; getCommentData(): { id: string } }
  const comments = (): Array<{ row: number; column: number; id: string }> => {
    const list = ((sheet() as unknown as { getComments?: () => Comment[] } | null)?.getComments?.() ?? [])
    const out: Array<{ row: number; column: number; id: string }> = []
    for (const comment of list) {
      const range = comment.getRange()
      if (range) out.push({ row: range.getRow(), column: range.getColumn(), id: comment.getCommentData().id })
    }
    // One stop per cell, in reading order.
    const seen = new Set<string>()
    return out.sort((a, b) => a.row - b.row || a.column - b.column).filter((c) => !seen.has(`${c.row}:${c.column}`) && !!seen.add(`${c.row}:${c.column}`))
  }
  const activeCell = () => {
    const cell = sheet()?.getSelection()?.getCurrentCell()
    return cell ? { row: cell.actualRow, column: cell.actualColumn } : null
  }
  const hasCommentHere = () => {
    const cell = activeCell()
    return !!cell && comments().some((c) => c.row === cell.row && c.column === cell.column)
  }
  const showComment = () => exec('sheet.operation.show-comment-modal')
  const goToComment = async (direction: 1 | -1) => {
    const fSheet = sheet()
    const list = comments()
    const at = activeCell() ?? { row: 0, column: 0 }
    if (!fSheet || !list.length) return void notify('This sheet has no comments.', 'info')
    const after = (c: { row: number; column: number }) => c.row > at.row || (c.row === at.row && c.column > at.column)
    const before = (c: { row: number; column: number }) => c.row < at.row || (c.row === at.row && c.column < at.column)
    // Past the last comment it starts again from the first, as Excel offers to.
    const next = direction === 1 ? list.find(after) ?? list[0] : [...list].reverse().find(before) ?? list[list.length - 1]
    fSheet.getRange(next.row, next.column).activate()
    fSheet.scrollToCell(Math.max(0, next.row - 2), Math.max(0, next.column - 1))
    await showComment()
  }
  const readOnly = new ReadOnlyFlag(injector)
  disposables.push({ dispose: () => readOnly.dispose() })
  const readOnly$ = new Observable<boolean>((subscriber) => {
    const emit = () => subscriber.next(!!workbook() && readOnly.get(workbook()!.getId()))
    emit()
    const stopStore = readOnly.subscribe(emit)
    const stopBook = univerAPI.addEvent(univerAPI.Event.WorkbookCreated, () => queueMicrotask(emit))
    return () => {
      stopStore()
      stopBook.dispose()
    }
  })
  // A workbook saved with the flag asks, when it is opened, whether to open it read-only.
  disposables.push({
    dispose: onDocumentEvent((event) => {
      if (event.type !== 'loaded' || event.shared) return
      const fWorkbook = workbook()
      if (!fWorkbook || !readOnly.get(fWorkbook.getId())) return
      const unitId = fWorkbook.getId()
      void dialogs().then(({ askYesNo }) => askYesNo({
        title: 'Open as Read-Only?',
        message: `The author would like you to open “${event.name}” as read-only, unless you need to make changes.`,
        yes: 'Open Read-Only',
        no: 'Edit Anyway',
      })).then((answer) => {
        const still = univerAPI.getWorkbook(unitId)
        if (answer === false || !still) return
        still.setEditable(false)
        notify('Opened read-only. Use Review › Always Open Read-Only to turn the question off, or open the file again to edit it.', 'info')
      })
    }),
  })

  let shownFor: string | null = null
  disposables.push(univerAPI.addEvent(univerAPI.Event.SelectionChanged, () => { shownFor = null }))
  const review: Record<string, Handler> = {
    'xl.comment.delete': async () => {
      const cell = activeCell()
      const fSheet = sheet()
      if (!cell || !fSheet || !hasCommentHere()) return void notify('The selected cell has no comment.', 'info')
      await (fSheet.getRange(cell.row, cell.column) as unknown as { clearCommentAsync(): Promise<boolean> }).clearCommentAsync()
    },
    'xl.comment.previous': () => goToComment(-1),
    'xl.comment.next': () => goToComment(1),
    // The comment of the selected cell, opened beside it (or closed again).
    'xl.comment.show-hide': async () => {
      if (!hasCommentHere()) return void notify('The selected cell has no comment. Use New Comment to add one.', 'info')
      // Pressing the button takes the focus off the grid, which already closes the comment: so the
      // cell the comment was last shown for is remembered, and a second press there leaves it closed.
      const popups = injector.get(SheetsThreadCommentPopupService)
      const cell = activeCell()
      const key = cell ? `${sheet()?.getSheetId()}:${cell.row}:${cell.column}` : null
      if (popups.activePopup || shownFor === key) {
        popups.hidePopup()
        shownFor = null
        return
      }
      await showComment()
      shownFor = key
    },
    'xl.workbook-statistics': async () => {
      const fWorkbook = workbook()
      if (!fWorkbook) return
      const unitId = fWorkbook.getId()
      const sheets = fWorkbook.getSheets()
      const active = Math.max(0, sheets.findIndex((s) => s.getSheetId() === sheet()?.getSheetId()))
      const count = <T,>(read: (s: (typeof sheets)[number]) => T[] | undefined) => sheets.map((s) => {
        try {
          return read(s)?.length ?? 0
        } catch {
          return 0
        }
      })
      const charts = getChartsController()?.charts(unitId) ?? []
      const stats = workbookStatistics(
        sheets.map((s) => ({ name: s.getSheetName(), cellData: s.getSheet().getCellMatrix().getMatrix() as never })),
        active,
        {
          tables: count((s) => (s as unknown as { getTables?: () => unknown[] }).getTables?.() ?? (fWorkbook as unknown as { getTableList?: () => Array<{ subUnitId: string }> }).getTableList?.().filter((t) => t.subUnitId === s.getSheetId())),
          charts: sheets.map((s) => charts.filter((c) => c.sheetId === s.getSheetId()).length),
          comments: count((s) => (s as unknown as { getComments?: () => unknown[] }).getComments?.()),
        },
      )
      const { showStatistics } = await dialogs()
      await showStatistics(stats)
    },
    'xl.read-only': () => {
      const unitId = workbook()?.getId()
      if (!unitId) return
      const on = !readOnly.get(unitId)
      readOnly.set(unitId, on)
      notify(on ? 'From the next time it is opened, this workbook asks to be opened read-only. Save it to keep the setting.' : 'This workbook no longer asks to be opened read-only.', 'info')
    },
  }

  // ------------------------------------------------------------------ commands

  const all: Record<string, Handler> = { ...home, ...insert, ...view, ...formulas, ...data, ...review }
  for (const [id, run] of Object.entries(all)) {
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: (_accessor, params?: Record<string, unknown>) => {
        Promise.resolve().then(() => run(params)).catch((error: unknown) => notify(error instanceof Error ? error.message : String(error), 'error'))
        return true
      },
    }))
  }
  // Excel's buttons that are not built: the command says so (it is in the command search too).
  for (const [id, title] of NOT_AVAILABLE) {
    disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => (notify(`${title}: ${NOT_AVAILABLE_TOOLTIP.toLowerCase()}.`), true) }))
  }

  // ------------------------------------------------------------------ menu nodes

  const disabled$ = of(true)
  const missing = (id: string, icon: string, order: number) => {
    const title = NOT_AVAILABLE.find(([key]) => key === id)![1]
    return button(id, title, icon, `${title}: ${NOT_AVAILABLE_TOOLTIP}`, id, order, { disabled$ })
  }
  const options = (id: string, title: string, icon: string, tooltip: string, order: number, commandId: string, choices: Array<[value: string, label: string]>) =>
    menu(id, title, icon, tooltip, order, choices.map(([value, label]): Entry => [value, label, commandId, { value }]))
  const chartFamilies = Object.assign({}, ...CHART_FAMILY_IDS.flat().map((id, i) => {
    const family = CHART_FAMILIES[id]
    return menu(id, family.title, family.icon, family.tooltip, 11 + i / 10, family.entries.map(([type, subtype, label]): Entry => [`${type}-${subtype}`, label, 'sheet-chart.insert', { type, subtype }]))
  }))

  menus.mergeMenu({
    'ribbon.start': {
      'ribbon.start.format': {
        'xl.underline': {
          order: 2.5,
          menuItemFactory: () => ({
            id: 'xl.underline', type: MenuItemType.BUTTON_SELECTOR, icon: 'UnderlineIcon', tooltip: 'Underline',
            selections: [{ label: 'Underline', value: 'single' }, { label: 'Double Underline', value: 'double' }],
            value$: underline$,
            activated$: watch(() => underlineOf() !== 'none'),
          }),
        },
      },
      'ribbon.start.layout': {
        ...button('xl.indent.decrease', 'Decrease Indent', 'xl-indent-decrease-icon', 'Move the contents closer to the cell border', 'xl.indent.decrease', 6),
        ...button('xl.indent.increase', 'Increase Indent', 'xl-indent-increase-icon', 'Move the contents further from the cell border', 'xl.indent.increase', 7),
        ...menu('xl.merge', 'Merge & Center', 'MergeAllIcon', 'Join the selected cells into one, centred or not, or take a merge apart', 8, [
          ['centre', 'Merge & Center', 'xl.merge-centre'],
          ['across', 'Merge Across', 'sheet.command.add-worksheet-merge-horizontal'],
          ['cells', 'Merge Cells', 'sheet.command.add-worksheet-merge-all'],
          ['unmerge', 'Unmerge Cells', 'sheet.command.remove-worksheet-merge'],
        ]),
      },
      'ribbon.start.number': {
        'xl.currency': {
          order: -1,
          menuItemFactory: () => ({
            id: 'xl.currency', type: MenuItemType.BUTTON_SELECTOR, icon: 'DollarIcon', tooltip: 'Currency Format',
            selections: CURRENCIES.map(([value, label]) => ({ label, value })),
            value$: of(CURRENCIES[0][0]),
          }),
        },
      },
    },
    'ribbon.insert': {
      'ribbon.insert.tables': button('xl.recommended-pivots', 'Recommended PivotTables', 'xl-recommended-pivots-icon', 'PivotTables that suit the selected data, to choose from', 'xl.recommended-pivots', 10),
      'ribbon.insert.forms': { order: 0.1, title: 'Forms', ...missing('xl.forms', 'xl-forms-icon', 0) },
      'ribbon.insert.illustrations': {
        ...missing('xl.smartart', 'xl-smartart-icon', 40),
        ...button('xl.screenshot', 'Screenshot', 'xl-screenshot-icon', 'Insert a picture of the selected cells (of the whole sheet when one cell is selected)', 'xl.screenshot', 41),
      },
      'ribbon.insert.charts': chartFamilies,
      'ribbon.insert.text': {
        order: 0.95,
        title: 'Text',
        ...options('xl.wordart', 'WordArt', 'xl-wordart-icon', 'Insert large decorative text', 40, 'xl.wordart', WORDART.map((style) => [style.key, style.label])),
        ...missing('xl.object', 'xl-object-icon', 41),
      },
      'ribbon.insert.symbols': {
        order: 1,
        title: 'Symbols',
        ...options('xl.equation', 'Equation', 'xl-equation-icon', 'Insert a common equation as text in a box', 0, 'xl.equation', EQUATIONS.map(([key, label]) => [key, label])),
        ...button('xl.symbol', 'Symbol', 'xl-symbol-icon', 'Add a symbol that is not on the keyboard to the cell', 'xl.symbol', 1),
      },
    },
    'ribbon.pageLayout': {
      'ribbon.pageLayout.headings': button('xl.headings-view', 'View Headings', 'xl-tick-on-icon', 'Show or hide the row numbers and column letters on screen', 'xl.toggle-headings', 0, { activated$: headings$ }),
    },
    'ribbon.formulas': {
      'ribbon.formulas.basic': {
        'xl.fx.recent': {
          order: -0.5,
          menuItemFactory: () => ({ id: 'xl.fx.recent', type: MenuItemType.SELECTOR, icon: 'xl-fx-recent-icon', title: 'Recently Used', tooltip: 'The last ten functions you inserted', selections: recentOptions$, selectionsCommandId: INSERT_FUNCTION }),
        },
        ...options('xl.fx.more', 'More Functions', 'xl-fx-more-icon', 'Statistical, engineering, information, database, compatibility, web and cube functions', 50, 'xl.fx.category', MORE_CATEGORIES.map(([key, label]) => [key, `${label}…`])),
      },
    },
    'ribbon.data': {
      'ribbon.data.queries': {
        ...button('xl.refresh-all', 'Refresh All', 'connections-icon-refresh', 'Refresh every connection, query, linked data type and PivotTable of this workbook', 'xl.refresh-all', -5),
        ...menu('xl.queries-connections', 'Queries & Connections', 'query-icon-panel', 'The queries and the data connections of this workbook', -4, [
          ['queries', 'Queries', 'query.open-panel'],
          ['connections', 'Connections', 'connections.open-panel'],
        ]),
        ...button('xl.connection-properties', 'Properties', 'xl-properties-icon', 'How the connection behind the selected cells fetches and refreshes its data', 'xl.connection-properties', -3),
      },
      'ribbon.data.linked': missing('xl.data-type.currencies', 'xl-currencies-icon', 0.5),
    },
    'ribbon.review': {
      'ribbon.review.proofing': {
        order: -1,
        title: 'Proofing',
        ...missing('xl.spelling', 'xl-spelling-icon', 0),
        ...missing('xl.thesaurus', 'xl-thesaurus-icon', 1),
        ...button('xl.workbook-statistics', 'Workbook Statistics', 'xl-statistics-icon', 'Count the sheets, cells with data, formulas, tables, charts and comments', 'xl.workbook-statistics', 2),
      },
      'ribbon.review.comments': {
        // Greyed until they apply, as in Excel: a comment in the selected cell, or any on the sheet.
        ...button('xl.comment.delete', 'Delete Comment', 'xl-comment-delete-icon', 'Delete the comment of the selected cell', 'xl.comment.delete', 2, { disabled$: watch(() => !hasCommentHere()) }),
        ...button('xl.comment.previous', 'Previous Comment', 'xl-comment-previous-icon', 'Go to the comment before this cell', 'xl.comment.previous', 3, { disabled$: watch(() => comments().length === 0) }),
        ...button('xl.comment.next', 'Next Comment', 'xl-comment-next-icon', 'Go to the comment after this cell', 'xl.comment.next', 4, { disabled$: watch(() => comments().length === 0) }),
        ...button('xl.comment.show-hide', 'Show/Hide Comment', 'xl-comment-show-icon', 'Show the comment of the selected cell, or hide it again', 'xl.comment.show-hide', 5, { disabled$: watch(() => !hasCommentHere()) }),
      },
      'ribbon.review.read-only': {
        order: 3,
        title: 'Read-Only',
        ...button('xl.read-only', 'Always Open Read-Only', 'xl-read-only-icon', 'Ask everyone who opens this workbook to open it read-only (saved in the file)', 'xl.read-only', 0, { activated$: readOnly$ }),
      },
      'ribbon.review.ink': { order: 4, title: 'Ink', ...missing('xl.hide-ink', 'xl-hide-ink-icon', 0) },
    },
    'ribbon.view': {
      'ribbon.view.workbook-views': button('xl.view.page-layout', 'Page Layout', 'xl-page-layout-icon', 'See the pages as they will print: opens the print preview (a Page Layout view to edit in is not available in Spreads yet)', 'xl.view.page-layout', -0.5),
      'ribbon.view.Visibility': {
        ...missing('xl.show.ruler', 'xl-tick-off-icon', 0),
        ...button('xl.show.headings', 'Headings', 'xl-tick-on-icon', 'Show or hide the row numbers and column letters', 'xl.toggle-headings', 6, { activated$: headings$ }),
      },
      'ribbon.view.zoom': button('xl.zoom-selection', 'Zoom to Selection', 'xl-zoom-selection-icon', 'Zoom so the selected cells fill the window', 'xl.zoom-selection', 2),
      'ribbon.view.display': {
        ...button('xl.new-window', 'New Window', 'xl-new-window-icon', 'Open this workbook as it is now in a new window (a copy: the two windows do not share later changes)', 'xl.new-window', -5),
        ...missing('xl.arrange-all', 'xl-arrange-all-icon', -4),
        ...missing('xl.split', 'xl-split-icon', 20),
        ...missing('xl.window-hide', 'xl-window-hide-icon', 21),
        ...missing('xl.window-unhide', 'xl-window-unhide-icon', 22),
        ...missing('xl.switch-windows', 'xl-switch-windows-icon', 23),
      },
    },
  })

  // A window opened by New Window takes the workbook the first one left for it.
  void adoptWindowCopy(() => appActions())

  if (testHooks()) (window as unknown as { __xl?: unknown }).__xl = { readOnly: (unitId: string) => readOnly.get(unitId), headingsHidden: () => headingsHidden(), comments, recent: () => recent$.value }

  return () => {
    disposables.forEach((d) => d.dispose())
    if (testHooks()) delete (window as unknown as { __xl?: unknown }).__xl
  }
}
