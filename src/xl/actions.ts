/**
 * What Excel's ribbon buttons of pass 2 do (see ./index.ts, which registers the commands and the
 * menu items and loads this file the first time one of them is used, to keep it out of start-up).
 */
import { SheetsThreadCommentPopupService } from '@univerjs/preset-sheets-thread-comment'
import type { FUniver, IDisposable, Injector, IRange } from '@univerjs/presets'
import { type ICommandService, IUndoRedoService } from '@univerjs/presets'
import { IDescriptionService } from '@univerjs/engine-formula'
import { getController as getChartsController } from '../charts/current'
import { connectionsController } from '../connections'
import { loadDataController } from '../data'
import { loadObjectsController } from '../objects'
import { createShape, defaultText, nextName } from '../objects/model'
import { getPrintActions } from '../print/current'
import { CENTER, CURRENCIES, DOUBLE, INSERT_FUNCTION, SET_HEADINGS, SET_STYLE } from './consts'
import { EQUATIONS, MORE_CATEGORIES, WORDART, WORDART_TEXT } from './data'
import type { ReadOnlyFlag } from './flags'
import { indentOf, indentPadding } from './indent'
import { recommendPivots } from './recommend-pivots'
import { seriesValues } from './series'
import { workbookStatistics } from './stats'
import { openWindowCopy } from './window'

/** Cells changed at once by Increase/Decrease Indent before it keeps to the cells with content. */
const INDENT_CELLS_MAX = 20_000

export type Handler = (params?: Record<string, unknown>) => unknown

/** What ./index.ts keeps (state the menu items show) and hands to the actions. */
export interface XlContext {
  univerAPI: FUniver
  injector: Injector
  commands: ICommandService
  disposables: IDisposable[]
  notify(content: string, type?: 'info' | 'success' | 'warning' | 'error'): void
  underlineOf(): 'none' | 'single' | 'double'
  /** The kind the Underline button applies: read, or set with a kind. */
  lastUnderline(kind?: 'single' | 'double'): 'single' | 'double'
  headingsHidden(): boolean
  comments(): Array<{ row: number; column: number; id: string }>
  activeCell(): { row: number; column: number } | null
  hasCommentHere(): boolean
  readOnly: ReadOnlyFlag
}

export function createActions(ctx: XlContext): Record<string, Handler> {
  const { univerAPI, injector, commands, disposables, notify, underlineOf, headingsHidden, comments, activeCell, hasCommentHere, readOnly } = ctx
  const workbook = () => univerAPI.getActiveWorkbook()
  const sheet = () => workbook()?.getActiveSheet() ?? null
  const target = () => ({ unitId: workbook()?.getId(), subUnitId: sheet()?.getSheetId() })
  const selected = (): IRange[] => (sheet()?.getSelection()?.getActiveRangeList() ?? []).map((range) => range.getRange())
  const dialogs = () => import('./dialogs')
  const exec = (id: string, params?: object) => commands.executeCommand(id, params)
  const showComment = () => exec('sheet.operation.show-comment-modal')

  // ------------------------------------------------------------------ Home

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
      const kind = params?.value === 'double' ? 'double' : params?.value === 'single' ? 'single' : ctx.lastUnderline()
      ctx.lastUnderline(kind)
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

  // ------------------------------------------------------------------ View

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
    'xl.view.page-layout': () => getPrintActions()?.views.setView('layout'),
    'xl.show.ruler': () => {
      const views = getPrintActions()?.views
      if (views?.view() === 'layout') views.setRuler(!views.ruler)
    },
    'xl.new-window': () => openWindowCopy(univerAPI, notify),
  }

  // ------------------------------------------------------------------ Formulas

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

  return { ...home, ...insert, ...view, ...formulas, ...data, ...review }
}
