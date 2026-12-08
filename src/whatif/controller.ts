/**
 * The user-interface side of what-if analysis: opening the dialogs, telling
 * the user when an edit was refused or a long calculation is running, feeding
 * grid clicks into reference fields, and the chart of a forecast sheet. The
 * operations themselves are in service.ts.
 */
import { IDialogService } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { parseRange } from '../io/a1'
import { DATA_TABLE_EDIT_MESSAGE, tableFormulaText } from './datatable'
import { defaultForecastOptions, type ForecastOptions } from './forecast'
import type { WhatIfTool } from './index'
import {
  cellName, type CellRef, type CellValue, formatRef, parseCellList, parseCellRef, parseRef, type RangeRef, type SheetInfo,
} from './refs'
import { type TableProgress, WhatIfError, WhatIfService } from './service'
import type { WhatIfStore } from './store'

export const DIALOG_KEYS: Record<WhatIfTool, string> = {
  'goal-seek': 'sheet-whatif-goal-seek',
  'data-table': 'sheet-whatif-data-table',
  'scenario-manager': 'sheet-whatif-scenarios',
  'forecast-sheet': 'sheet-whatif-forecast',
}

const DIALOGS: Record<WhatIfTool, { title: string; width: number }> = {
  'goal-seek': { title: 'Goal Seek', width: 320 },
  'data-table': { title: 'Data Table', width: 320 },
  'scenario-manager': { title: 'Scenario Manager', width: 460 },
  'forecast-sheet': { title: 'Create Forecast Worksheet', width: 420 },
}

/** Command the charts feature registers for "insert a line chart of the selection" (src/charts/index.ts). */
const INSERT_LINE_CHART = 'sheet-chart.ribbon.line'
/** A data-table run shorter than this never shows the progress note. */
const PROGRESS_DELAY_MS = 400

/** What a dialog needs to know about where the user is. */
export interface DialogContext {
  unitId: string
  sheetId: string
  sheets: SheetInfo[]
  /** The selected range when the dialog opened. */
  selection: RangeRef | null
}

export class WhatIfController {
  readonly service: WhatIfService
  private readonly disposables: IDisposable[] = []
  /** Open dialogs, by tool, with the id each was opened under. */
  private readonly open_ = new Map<WhatIfTool, string>()
  private opened = 0
  private readonly selectionListeners = new Set<(ranges: RangeRef[]) => void>()
  private progress: { element: HTMLElement; timer: ReturnType<typeof setTimeout> | null } | null = null
  private lastBlocked = 0

  constructor(private readonly univer: Univer, private readonly api_: FUniver, store: WhatIfStore) {
    this.service = new WhatIfService(api_, store, {
      onBlockedEdit: (message) => this.alert(message),
      onTableProgress: (progress) => this.showProgress(progress),
    })
    const api = api_
    this.disposables.push(
      // Dialogs describe one workbook; a new or opened file must not inherit them.
      api.addEvent(api.Event.WorkbookDisposed, () => this.closeAll()),
      api.addEvent(api.Event.BeforeSheetEditStart, (event) => {
        const cell = { sheetId: event.worksheet.getSheetId(), row: event.row, column: event.column }
        if (!this.service.tableAt(cell, event.workbook.getId())) return
        event.cancel = true
        this.alert(DATA_TABLE_EDIT_MESSAGE)
      }),
      api.addEvent(api.Event.SelectionChanged, (event) => {
        if (!event.selections.length || !this.selectionListeners.size) return
        const sheetId = event.worksheet.getSheetId()
        const picked = event.selections.map(({ startRow, endRow, startColumn, endColumn }) => ({ sheetId, startRow, endRow, startColumn, endColumn }))
        for (const listener of [...this.selectionListeners]) listener(picked)
      }),
    )
  }

  dispose(): void {
    this.closeAll()
    this.hideProgress()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.selectionListeners.clear()
    this.service.dispose()
  }

  // ------------------------------------------------------------------- dialogs

  open(tool: WhatIfTool): void {
    if (this.open_.has(tool) || !this.api_.getActiveWorkbook()) return
    // One what-if dialog at a time, as in Excel: they would fight over grid clicks otherwise.
    this.closeAll()
    const { title, width } = DIALOGS[tool]
    // A fresh id per opening: Univer keeps a closed dialog's contents mounted under its id, and a
    // reopened tool must start from the current selection, not from what was typed last time.
    const id = `${DIALOG_KEYS[tool]}-${++this.opened}`
    this.open_.set(tool, id)
    // The dialog service rather than the facade's `openDialog`, which replaces `onClose` with its own.
    this.univer.__getInjector().get(IDialogService).open({
      id,
      title: { title },
      children: { label: DIALOG_KEYS[tool] },
      width,
      // No backdrop: cells behind the dialog can be clicked to fill reference fields, and the
      // dialog can be dragged off whatever it covers.
      draggable: true,
      mask: false,
      onClose: () => this.close(tool),
    })
  }

  close(tool: WhatIfTool): void {
    const id = this.open_.get(tool)
    if (!id) return
    this.open_.delete(tool)
    this.univer.__getInjector().get(IDialogService).close(id)
  }

  private closeAll(): void {
    for (const tool of [...this.open_.keys()]) this.close(tool)
  }

  isOpen(tool: WhatIfTool): boolean {
    return this.open_.has(tool)
  }

  context(): DialogContext | null {
    const workbook = this.api_.getActiveWorkbook()
    if (!workbook) return null
    const sheet = workbook.getActiveSheet()
    const active = workbook.getActiveRange()
    const sheetId = sheet.getSheetId()
    const box = active?.getRange()
    return {
      unitId: workbook.getId(),
      sheetId,
      sheets: this.service.sheets(workbook.getId()),
      selection: box ? { sheetId, startRow: box.startRow, endRow: box.endRow, startColumn: box.startColumn, endColumn: box.endColumn } : null,
    }
  }

  /** Calls `listener` with the ranges the user selects on the grid, until the returned function is called. */
  onSelection(listener: (ranges: RangeRef[]) => void): () => void {
    this.selectionListeners.add(listener)
    return () => this.selectionListeners.delete(listener)
  }

  /** Hands keyboard focus back to the grid, e.g. after a dialog closes. */
  focusGrid(): void {
    try {
      this.api_.getActiveWorkbook()?.getActiveRange()?.activate()
    } catch {
      // Nothing selected: there is nothing to return focus to.
    }
  }

  // ------------------------------------------------------------------ feedback

  /** A message about something the user tried. Repeats within a moment are dropped (one keypress can refuse twice). */
  alert(message: string): void {
    const now = Date.now()
    if (now - this.lastBlocked < 300) return
    this.lastBlocked = now
    this.api_.showMessage({ content: message, type: 'error' as never, duration: 4000 })
  }

  /** The text of a failure, for a dialog to show. Problems the user can fix are worded for them already. */
  describe(error: unknown): string {
    if (error instanceof WhatIfError) return error.message
    console.error('[what-if]', error)
    return `Something went wrong: ${error instanceof Error ? error.message : String(error)}`
  }

  private showProgress({ done, total, running }: TableProgress): void {
    if (!running || total === 0) {
      this.hideProgress()
      return
    }
    if (!this.progress) {
      const element = document.createElement('div')
      element.className = 'wi-progress'
      element.setAttribute('role', 'status')
      // Shown only if the run turns out to be long; most finish before the delay.
      const timer = setTimeout(() => {
        if (!this.progress) return
        this.progress.timer = null
        document.body.appendChild(element)
      }, PROGRESS_DELAY_MS)
      this.progress = { element, timer }
    }
    this.progress.element.textContent = `Calculating data table… ${Math.floor((done / total) * 100)}%`
  }

  private hideProgress(): void {
    if (!this.progress) return
    if (this.progress.timer) clearTimeout(this.progress.timer)
    this.progress.element.remove()
    this.progress = null
  }

  // ------------------------------------------------------------ forecast chart

  /** Creates the forecast sheet and, if asked, a line chart of it through the charts feature. */
  async createForecast(source: RangeRef, options: ForecastOptions, chart: boolean): Promise<{ sheetId: string; range: string }> {
    const unitId = this.service.activeUnitId()
    const { sheetId, range } = this.service.createForecast({ source, options }, unitId)
    const workbook = this.api_.getWorkbook(unitId)
    const sheet = workbook?.getSheetBySheetId(sheetId)
    const a1 = `A1:${cellName({ row: range.endRow, column: range.endColumn })}`
    if (workbook && sheet) {
      workbook.setActiveSheet(sheet)
      // The chart command charts the selection.
      sheet.getRange(a1).activate()
      if (chart) await this.univer.__getInjector().get(ICommandService).executeCommand(INSERT_LINE_CHART)
    }
    return { sheetId, range: a1 }
  }

  // ------------------------------------------------------- programmatic entry

  /**
   * `window.__whatif` in development builds: each tool with A1 references on the active sheet
   * (`Sheet2!B3` for other sheets), for the console and for automated checks.
   */
  readonly api = {
    open: (tool: WhatIfTool) => this.open(tool),
    close: (tool: WhatIfTool) => this.close(tool),
    /** Values of `targets` with the given cells overridden; the workbook is not changed. */
    evaluate: async (overrides: Record<string, CellValue>, targets: string[]) => {
      await this.service.settled()
      const map = new Map(Object.entries(overrides).map(([ref, value]) => [this.cell(ref), value]))
      return this.service.evaluator().evaluate(map, targets.map((ref) => this.cell(ref)))
    },
    /** Runs Goal Seek. With `apply`, a found value is written to the changing cell (one undo step). */
    goalSeek: async (request: { setCell: string; toValue: number; changingCell: string; apply?: boolean }) => {
      const changingCell = this.cell(request.changingCell)
      const result = await this.service.goalSeek({ setCell: this.cell(request.setCell), toValue: request.toValue, changingCell })
      if (request.apply && result.found) this.service.applyGoalSeek(changingCell, result.value)
      return result
    },
    createDataTable: (request: { range: string; rowInput?: string; columnInput?: string }) => {
      const range = parseRange(request.range)
      if (!range) throw new WhatIfError('The table range is not a valid reference.')
      return this.service.createDataTable(this.service.activeSheetId(), {
        range,
        ...(request.rowInput ? { rowInput: this.cell(request.rowInput) } : {}),
        ...(request.columnInput ? { columnInput: this.cell(request.columnInput) } : {}),
      })
    },
    dataTables: () => this.service.dataTables().map((table) => ({ ...table, formula: tableFormulaText(table, (cell) => cellName(cell)) })),
    removeDataTable: (id: string) => this.service.removeDataTables(this.service.activeSheetId(), [id]),
    /** Resolves when the data tables are up to date. */
    tablesSettled: () => this.service.tablesSettled(),
    scenarios: () => this.service.scenarios(),
    saveScenario: (request: { name: string; cells: Record<string, CellValue>; comment?: string; id?: string }) => this.service.saveScenario(
      this.service.activeSheetId(),
      {
        name: request.name,
        comment: request.comment ?? '',
        cells: Object.entries(request.cells).map(([ref, value]) => {
          const cell = this.cell(ref)
          return { row: cell.row, column: cell.column, value }
        }),
      },
      request.id,
    ),
    showScenario: (name: string) => this.service.showScenario(this.service.activeSheetId(), this.scenarioId(name)),
    deleteScenario: (name: string) => this.service.deleteScenario(this.service.activeSheetId(), this.scenarioId(name)),
    mergeScenarios: (fromSheet: string) => {
      const sheet = this.service.sheets().find((item) => item.name.toLowerCase() === fromSheet.toLowerCase())
      if (!sheet) throw new WhatIfError(`There is no sheet named "${fromSheet}".`)
      return this.service.mergeScenarios(this.service.activeSheetId(), sheet.id)
    },
    scenarioSummary: (request: { resultCells?: string; kind?: 'summary' | 'flat' } = {}) => {
      const cells = parseCellList(request.resultCells ?? '', this.service.sheets(), this.service.activeSheetId())
      if (!cells) throw new WhatIfError('Result cells: not a valid reference.')
      return this.service.scenarioSummary(this.service.activeSheetId(), cells, request.kind ?? 'summary')
    },
    createForecast: (request: { range: string; chart?: boolean } & Partial<ForecastOptions>) => {
      const { range, chart = true, ...overrides } = request
      const source = parseRef(range, this.service.sheets(), this.service.activeSheetId())
      if (!source) throw new WhatIfError('The source range is not a valid reference.')
      const points = this.service.previewForecast(source).series.timeline.length
      return this.createForecast(source, { ...defaultForecastOptions(points), ...overrides }, chart)
    },
    service: () => this.service,
  }

  private cell(ref: string): CellRef {
    const cell = parseCellRef(ref, this.service.sheets(), this.service.activeSheetId())
    if (!cell) throw new WhatIfError(`"${ref}" is not a cell reference.`)
    return cell
  }

  private scenarioId(name: string): string {
    const found = this.service.scenarios().find((scenario) => scenario.id === name || scenario.name.toLowerCase() === name.toLowerCase())
    if (!found) throw new WhatIfError(`There is no scenario named "${name}" on this sheet.`)
    return found.id
  }

  /** Reference text for a dialog field. */
  refText(range: RangeRef, context: DialogContext): string {
    return formatRef(range, context.sheets, context.sheetId)
  }
}
