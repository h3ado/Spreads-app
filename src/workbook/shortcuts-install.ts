/**
 * Excel shortcuts the grid did not already have (see shortcuts.ts), added
 * through Univer's shortcut service so they follow its focus rules (grid
 * focused, cell editor closed). A key something else already handles is
 * never re-bound.
 */
import { IShortcutService, whenSheetEditorFocused } from '@univerjs/preset-sheets-core'
import type { IDisposable } from '@univerjs/presets'
import { CommandType, ICommandService, LifecycleService, LifecycleStages } from '@univerjs/presets'
import { appActions } from '../app/documents'
import { activeCell, scrollIntoView, selectedRanges } from '../audit/sheet'
import { getPrintActions } from '../print/current'
import type { WorkbookController } from './controller'
import { goToReference } from './palette'
import { bindingFor, SHORTCUTS, type ShortcutEntry, type ShortcutStatus } from './shortcuts'

/** Univer commands bound to an Excel key for a different purpose (Cmd/Ctrl+- zooms the grid out; Excel deletes cells). */
const OTHER_ACTIONS = new Set(['sheet.command.change-zoom-ratio', 'ui.operation.open-feature-search'])

const MAX_ROW = 1048575
const MAX_COLUMN = 16383

type Box = { startRow: number; endRow: number; startColumn: number; endColumn: number }

export interface ShortcutsInstall {
  rows(): Array<ShortcutEntry & { status: ShortcutStatus }>
  dispose(): void
}

const isMac = () => typeof navigator !== 'undefined' && /Mac|iPhone|iPad/.test(navigator.platform)

/** Excel serial number of a JS date (local time), as Univer stores dates. */
function serial(date: Date): number {
  const utc = Date.UTC(date.getFullYear(), date.getMonth(), date.getDate(), date.getHours(), date.getMinutes(), date.getSeconds())
  return utc / 86_400_000 + 25569
}

export function installShortcuts(controller: WorkbookController): ShortcutsInstall {
  const { api, engine } = controller
  const injector = controller.injector
  const commands = injector.get(ICommandService)
  const shortcuts = injector.get(IShortcutService)
  const disposables: IDisposable[] = []
  const mine = new Set<string>()

  const fSheet = () => api.getActiveWorkbook()?.getActiveSheet() ?? null
  const exec = (id: string, params?: object) => void api.executeCommand(id, params)
  const selectBox = (box: Box) => {
    const sheet = fSheet()
    if (!sheet) return
    sheet.getRange(box.startRow, box.startColumn, box.endRow - box.startRow + 1, box.endColumn - box.startColumn + 1).activate()
  }
  const setCell = (row: number, column: number, value: object) => {
    const workbook = api.getActiveWorkbook()
    const sheet = fSheet()
    if (!workbook || !sheet) return
    exec('sheet.command.set-range-values', { unitId: workbook.getId(), subUnitId: sheet.getSheetId(), range: { startRow: row, endRow: row, startColumn: column, endColumn: column }, value })
  }
  const numberFormat = (pattern: string) => {
    const sheet = fSheet()
    if (!sheet) return
    for (const r of selectedRanges(engine)) sheet.getRange(r.startRow, r.startColumn, r.endRow - r.startRow + 1, r.endColumn - r.startColumn + 1).setNumberFormat(pattern)
  }
  const wholeRows = (r: Box) => r.startColumn === 0 && r.endColumn >= MAX_COLUMN - 1
  const wholeColumns = (r: Box) => r.startRow === 0 && r.endRow >= MAX_ROW - 1
  const used = () => {
    const sheet = fSheet()?.getSheet()
    return { row: sheet?.getLastRowWithContent() ?? 0, column: sheet?.getLastColumnWithContent() ?? 0 }
  }
  const moveSheet = (delta: number) => {
    const workbook = api.getActiveWorkbook()
    if (!workbook) return
    const sheets = workbook.getSheets().filter((s) => !s.isSheetHidden())
    const index = sheets.findIndex((s) => s.getSheetId() === workbook.getActiveSheet().getSheetId())
    const next = sheets[index + delta]
    if (next) workbook.setActiveSheet(next)
  }
  const copyAbove = (part: 'formula' | 'value') => {
    const cell = activeCell(engine)
    const sheet = fSheet()
    if (!cell || !sheet || cell.row === 0) return
    const above = sheet.getRange(cell.row - 1, cell.column)
    const formula = above.getFormula()
    if (part === 'formula' && formula) setCell(cell.row, cell.column, { f: formula })
    else {
      const value = above.getValue()
      setCell(cell.row, cell.column, value === null || value === undefined ? { v: null } : { v: value })
    }
  }
  /** The block of non-empty cells around the active cell (Excel's current region). */
  const currentRegion = () => {
    const cell = activeCell(engine)
    const sheet = fSheet()?.getSheet()
    if (!cell || !sheet) return
    const filled = (r: number, c: number) => {
      const v = sheet.getCellRaw(r, c)
      return !!v && ((v.v !== undefined && v.v !== null && v.v !== '') || !!v.f || !!v.si || !!v.p)
    }
    const box = { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }
    for (let grew = true; grew;) {
      grew = false
      const rowHas = (r: number) => r >= 0 && Array.from({ length: box.endColumn - box.startColumn + 3 }, (_, i) => box.startColumn - 1 + i).some((c) => c >= 0 && filled(r, c))
      const columnHas = (c: number) => c >= 0 && Array.from({ length: box.endRow - box.startRow + 3 }, (_, i) => box.startRow - 1 + i).some((r) => r >= 0 && filled(r, c))
      if (rowHas(box.startRow - 1)) { box.startRow--; grew = true }
      if (rowHas(box.endRow + 1) && box.endRow < MAX_ROW) { box.endRow++; grew = true }
      if (columnHas(box.startColumn - 1)) { box.startColumn--; grew = true }
      if (columnHas(box.endColumn + 1) && box.endColumn < MAX_COLUMN) { box.endColumn++; grew = true }
      if (box.endRow - box.startRow > 100_000) break
    }
    selectBox(box)
  }

  const impl: Record<string, () => void> = {
    saveAs: () => appActions()?.saveAs(),
    print: () => getPrintActions()?.open('print'),
    newSheet: () => exec('sheet.command.insert-sheet'),
    nextSheet: () => moveSheet(1),
    previousSheet: () => moveSheet(-1),
    repeat: () => exec('sheet.command.repeat-last-action'),
    home: () => selectBox({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }),
    end: () => {
      const last = used()
      selectBox({ startRow: last.row, endRow: last.row, startColumn: last.column, endColumn: last.column })
    },
    rowStart: () => {
      const cell = activeCell(engine)
      if (cell) selectBox({ startRow: cell.row, endRow: cell.row, startColumn: 0, endColumn: 0 })
    },
    pageDown: () => {
      const cell = activeCell(engine)
      if (cell) selectBox({ startRow: cell.row + 25, endRow: cell.row + 25, startColumn: cell.column, endColumn: cell.column })
    },
    selectColumn: () => {
      const r = selectedRanges(engine)[0]
      if (r) selectBox({ startRow: 0, endRow: MAX_ROW, startColumn: r.startColumn, endColumn: r.endColumn })
    },
    selectRow: () => {
      const r = selectedRanges(engine)[0]
      if (r) selectBox({ startRow: r.startRow, endRow: r.endRow, startColumn: 0, endColumn: MAX_COLUMN })
    },
    selectAll: () => selectBox({ startRow: 0, endRow: MAX_ROW, startColumn: 0, endColumn: MAX_COLUMN }),
    currentRegion,
    goTo: () => controller.open({
      kind: 'password',
      title: 'Go To',
      message: 'Reference (for example B12, Sheet2!A1:C9, or a defined name)',
      submit: async (text) => (goToReference(engine, text) ? null : 'That is not a reference or a name in this workbook.'),
    }),
    scrollToActive: () => {
      const cell = activeCell(engine)
      if (cell) scrollIntoView(engine, { sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column })
    },
    pasteValues: () => exec('sheet.command.paste-value'),
    fillDown: () => exec('sheet.command.copy-down'),
    fillRight: () => exec('sheet.command.copy-right'),
    copyFormulaAbove: () => copyAbove('formula'),
    copyValueAbove: () => copyAbove('value'),
    date: () => {
      const cell = activeCell(engine)
      if (cell) setCell(cell.row, cell.column, { v: Math.floor(serial(new Date())), t: 2, s: { n: { pattern: 'm/d/yyyy' } } })
    },
    time: () => {
      const cell = activeCell(engine)
      const now = serial(new Date())
      if (cell) setCell(cell.row, cell.column, { v: now - Math.floor(now), t: 2, s: { n: { pattern: 'h:mm AM/PM' } } })
    },
    replace: () => exec('ui.operation.open-replace-dialog'),
    note: () => exec('sheet.operation.add-note-popup'),
    formatCells: () => exec('sheet.operation.open.numfmt.panel'),
    cellStyles: () => controller.open({ kind: 'cellStyles' }),
    strike: () => exec('sheet.command.set-stroke'),
    fmtGeneral: () => numberFormat('General'),
    fmtCurrency: () => numberFormat('"$"#,##0.00_);("$"#,##0.00)'),
    fmtPercent: () => numberFormat('0%'),
    fmtScientific: () => numberFormat('0.00E+00'),
    fmtDate: () => numberFormat('d-mmm-yy'),
    fmtTime: () => numberFormat('h:mm AM/PM'),
    fmtNumber: () => numberFormat('#,##0.00'),
    borderOutline: () => exec('sheet.command.set-border-basic', { value: { type: 'outside', color: '#000000', style: 1 } }),
    borderNone: () => exec('sheet.command.set-border-basic', { value: { type: 'none', color: '#000000', style: 1 } }),
    insert: () => {
      const r = selectedRanges(engine)[0]
      if (!r) return
      if (wholeRows(r)) exec('sheet.command.insert-row-before')
      else if (wholeColumns(r)) exec('sheet.command.insert-col-before')
      else exec('sheet.command.insert-range-move-down-confirm')
    },
    delete: () => {
      const r = selectedRanges(engine)[0]
      if (!r) return
      if (wholeRows(r)) exec('sheet.command.remove-row-confirm')
      else if (wholeColumns(r)) exec('sheet.command.remove-col-confirm')
      else exec('sheet.command.delete-range-move-up-confirm')
    },
    hideRows: () => exec('sheet.command.set-rows-hidden'),
    unhideRows: () => exec('sheet.command.set-selected-rows-visible'),
    hideColumns: () => exec('sheet.command.set-col-hidden'),
    unhideColumns: () => exec('sheet.command.set-selected-cols-visible'),
    autoSum: () => exec('formula-ui.operation.insert-function', { value: 'SUM' }),
    insertFunction: () => exec('formula-ui.operation.more-functions'),
    filter: () => exec('sheet.command.smart-toggle-filter'),
    table: () => exec('sheet.operation.open-table-selector'),
    chart: () => exec('sheet-chart.ribbon.recommended'),
    palette: () => {
      if (controller.dialog?.kind !== 'palette') controller.open({ kind: 'palette' })
    },
  }

  const mac = isMac()
  /**
   * Bindings some other part of the app registered with Univer. Cell-editor
   * (`doc.*`) keys do not count: they only act while a cell is being edited.
   */
  const holders = (binding: number) => shortcuts.getAllShortcuts().filter((item) => {
    if (mine.has(item.id) || item.id.startsWith('doc.') || item.id === 'nil') return false
    const own = mac && item.mac ? item.mac : !mac && item.win ? item.win : item.binding
    return own === binding
  })
  /** Something already does Excel's action for the key (a Univer zoom binding does not count). */
  const registered = (binding: number) => holders(binding).some((item) => !OTHER_ACTIONS.has(item.id))

  // Register once the grid has rendered (the user can type from then on), then look again when
  // Univer has settled: a key Univer bound in the meantime goes back to Univer. Waiting for
  // Steady alone left every added shortcut dead for ~3 s after load.
  let disposed = false
  const shortcutHandles = new Map<string, { dispose(): void }>()
  const lifecycle = controller.injector.get(LifecycleService)
  void lifecycle.onStage(LifecycleStages.Rendered).then(() => {
    if (disposed) return
    for (const entry of SHORTCUTS) {
      const binding = bindingFor(entry, mac)
      const run = entry.add ? impl[entry.add] : undefined
      if (!run || binding === null || entry.browser || registered(binding)) continue
      const id = `workbook.shortcut.${entry.add}`
      if (!commands.hasCommand(id)) disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => { run(); return true } }))
      mine.add(id)
      // Above Univer's cell-editor bindings of the same keys and its Ctrl+- zoom (Excel deletes cells).
      const handle = shortcuts.registerShortcut({ id, binding, priority: 10, preconditions: entry.add === 'palette' ? () => true : whenSheetEditorFocused })
      shortcutHandles.set(id, handle)
      disposables.push(handle)
    }
  })
  void lifecycle.onStage(LifecycleStages.Steady).then(() => {
    if (disposed) return
    for (const entry of SHORTCUTS) {
      const id = `workbook.shortcut.${entry.add}`
      const binding = bindingFor(entry, mac)
      const handle = shortcutHandles.get(id)
      if (!handle || binding === null || entry.add === 'palette' || !registered(binding)) continue
      handle.dispose()
      shortcutHandles.delete(id)
      mine.delete(id)
    }
  })

  const rows = () => SHORTCUTS.map((entry) => {
    const binding = bindingFor(entry, mac)
    let status: ShortcutStatus
    if (entry.browser) status = 'browser'
    else if (entry.taken) status = 'taken'
    else if (binding === null) status = 'editor'
    else if (registered(binding)) status = 'univer'
    else if (entry.app) status = 'app'
    else if (entry.add && mine.has(`workbook.shortcut.${entry.add}`)) status = 'added'
    else status = 'missing'
    return { ...entry, status }
  })

  return {
    rows,
    dispose: () => {
      disposed = true
      disposables.forEach((d) => d.dispose())
    },
  }
}
