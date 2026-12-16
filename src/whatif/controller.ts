/**
 * The user-interface side of what-if analysis: opening the dialogs, telling
 * the user when an edit was refused or a long calculation is running, feeding
 * grid clicks into reference fields, and the chart of a forecast sheet. The
 * operations themselves are in service.ts.
 */
import { IDialogService } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { withChartAltText } from '../charts/alt-text'
import { loadCharts } from '../charts/current'
import { parseRange } from '../io/a1'
import { DATA_TABLE_EDIT_MESSAGE, tableFormulaText } from './datatable'
import { defaultForecastOptions, type ForecastOptions } from './forecast'
import type { WhatIfTool } from './index'
import {
  cellName, type CellRef, type CellValue, formatRef, parseCellList, parseCellRef, parseRef, type RangeRef, type SheetInfo,
} from './refs'
import { type TableProgress, WhatIfError, WhatIfService } from './service'
import type { WhatIfStore } from './store'
import { drawReportCharts } from '../risk/charts'
import type { Distribution, Truncation } from '../risk/distributions'
import type { RiskModel } from '../risk/model'
import type { ReportChart } from '../risk/reports'
import { RiskError, RiskService, type RunOptions, type SensitivityRequest } from '../risk/service'
import type { RiskStore } from '../risk/store'

export const DIALOG_KEYS: Record<WhatIfTool, string> = {
  'goal-seek': 'sheet-whatif-goal-seek',
  'data-table': 'sheet-whatif-data-table',
  'scenario-manager': 'sheet-whatif-scenarios',
  'forecast-sheet': 'sheet-whatif-forecast',
  sensitivity: 'sheet-risk-sensitivity',
  'monte-carlo': 'sheet-risk-monte-carlo',
}

const DIALOGS: Record<WhatIfTool, { title: string; width: number }> = {
  'goal-seek': { title: 'Goal Seek', width: 320 },
  'data-table': { title: 'Data Table', width: 320 },
  'scenario-manager': { title: 'Scenario Manager', width: 460 },
  'forecast-sheet': { title: 'Create Forecast Worksheet', width: 420 },
  sensitivity: { title: 'Sensitivity Analysis', width: 520 },
  'monte-carlo': { title: 'Monte Carlo Simulation', width: 640 },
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
  /** Sensitivity and Monte Carlo (src/risk), evaluated through the same scratch evaluator. */
  readonly risk: RiskService
  private readonly disposables: IDisposable[] = []
  /** Open dialogs, by tool, with the id each was opened under. */
  private readonly open_ = new Map<WhatIfTool, string>()
  private opened = 0
  private readonly selectionListeners = new Set<(ranges: RangeRef[]) => void>()
  private progress: { element: HTMLElement; timer: ReturnType<typeof setTimeout> | null } | null = null
  private lastBlocked = 0

  constructor(private readonly univer: Univer, private readonly api_: FUniver, store: WhatIfStore, riskStore: RiskStore) {
    this.service = new WhatIfService(api_, store, {
      onBlockedEdit: (message) => this.alert(message),
      onTableProgress: (progress) => this.showProgress(progress),
    })
    this.risk = new RiskService(api_, riskStore, this.service)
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
    if (error instanceof WhatIfError || error instanceof RiskError) return error.message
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
      if (chart) {
        // Through the charts controller so the chart gets alt text (src/charts/alt-text.ts); the menu command otherwise.
        const charts = await loadCharts()
        const bounds = options.bounds ? ` with its ${Math.round(options.confidence * 100)}% confidence bounds` : ''
        const text = `Line chart of the forecast sheet: the history and ${options.periods} forecast period${options.periods === 1 ? '' : 's'}${bounds} (${options.method === 'ets' ? 'exponential smoothing' : 'linear trend'}).`
        if (charts) await withChartAltText(text, () => charts.insertChart({ type: 'line' }))
        else await this.univer.__getInjector().get(ICommandService).executeCommand(INSERT_LINE_CHART)
      }
    }
    return { sheetId, range: a1 }
  }

  // ------------------------------------------------------- report sheets

  /** Shows a report sheet and draws its charts over it. */
  showReport(unitId: string, sheetId: string, charts: ReportChart[]): string[] {
    const workbook = this.api_.getWorkbook(unitId)
    const sheet = workbook?.getSheetBySheetId(sheetId)
    if (!workbook || !sheet) return []
    workbook.setActiveSheet(sheet)
    const ids = drawReportCharts(this.api_, unitId, sheetId, charts)
    try {
      sheet.getRange('A1').activate()
    } catch {
      // Nothing to select on a sheet that is gone again.
    }
    return ids
  }

  /** Scenario comparison: the report sheet plus, if asked, the chart of result cells by scenario. */
  async compareScenarios(sheetId: string, resultCells: CellRef[], options: { kind?: 'summary' | 'flat'; scenarioIds?: string[]; chart?: boolean }, unitId: string): Promise<{ sheetId: string; charts: string[]; values: CellValue[][] }> {
    const result = await this.service.compareScenarios(sheetId, resultCells, options, unitId)
    const charts = this.showReport(unitId, result.sheetId, result.charts)
    return { sheetId: result.sheetId, charts, values: result.values }
  }

  async runSensitivity(request: SensitivityRequest, unitId = this.service.activeUnitId()) {
    const result = await this.risk.sensitivity(request, unitId)
    const charts = this.showReport(unitId, result.sheetId, result.report.charts)
    return { ...result, charts }
  }

  async runMonteCarlo(options: RunOptions = {}, unitId = this.service.activeUnitId(), model?: RiskModel) {
    const result = await this.risk.simulate(options, unitId, model)
    const charts = this.showReport(unitId, result.sheetId, result.report.charts)
    return { ...result, charts }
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
    /** Scenario comparison: some or all scenarios (by name), result cells, summary or flat, and a bar chart. */
    compareScenarios: (request: { resultCells: string; scenarios?: string[]; kind?: 'summary' | 'flat'; chart?: boolean }) => {
      const cells = parseCellList(request.resultCells, this.service.sheets(), this.service.activeSheetId())
      if (!cells) throw new WhatIfError('Result cells: not a valid reference.')
      const scenarioIds = request.scenarios?.map((name) => this.scenarioId(name))
      return this.compareScenarios(this.service.activeSheetId(), cells, { kind: request.kind, chart: request.chart ?? true, ...(scenarioIds ? { scenarioIds } : {}) }, this.service.activeUnitId())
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

  /**
   * `window.__risk` in development builds. References are A1 text on the active sheet
   * (`Sheet2!B3` for other sheets).
   */
  readonly riskApi = {
    open: (tool: 'sensitivity' | 'monte-carlo') => this.open(tool),
    close: (tool: 'sensitivity' | 'monte-carlo') => this.close(tool),
    /**
     * Tornado (and spider) for `output`. Each input is `"C6"` (±10%), or
     * `{ cell: "C6", percent: 0.2 }`, or `{ cell: "C6", low: 0.05, high: 0.12 }`.
     */
    sensitivity: (request: { output: string; inputs: Array<string | { cell: string; percent?: number; low?: number; high?: number }>; spider?: boolean; spiderRange?: number }) => this.runSensitivity({
      output: this.cell(request.output),
      inputs: request.inputs.map((input) => (typeof input === 'string' ? { cell: this.cell(input) } : { ...input, cell: this.cell(input.cell) })),
      spider: request.spider ?? false,
      ...(request.spiderRange ? { spiderRange: request.spiderRange } : {}),
    }),
    /** The saved Monte Carlo set-up, with A1 references. */
    model: () => {
      const unitId = this.service.activeUnitId()
      const model = this.risk.model(unitId)
      const ref = (cell: CellRef) => this.refText({ sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }, this.context()!)
      return { ...model, inputs: model.inputs.map((input) => ({ ...input, ref: ref(input.cell) })), outputs: model.outputs.map((output) => ({ ...output, ref: ref(output.cell) })) }
    },
    /** Marks a cell as uncertain (replacing its earlier distribution). */
    setInput: (ref: string, distribution: Distribution, options: { truncation?: Truncation; label?: string } = {}) => {
      const cell = this.cell(ref)
      const model = this.risk.model()
      const existing = model.inputs.find((input) => input.cell.sheetId === cell.sheetId && input.cell.row === cell.row && input.cell.column === cell.column)
      const input = { id: existing?.id ?? `in-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`, cell, distribution, ...options }
      return this.risk.setModel({ ...model, inputs: existing ? model.inputs.map((item) => (item === existing ? input : item)) : [...model.inputs, input] })
    },
    removeInput: (ref: string) => {
      const cell = this.cell(ref)
      const model = this.risk.model()
      const gone = model.inputs.filter((input) => input.cell.sheetId === cell.sheetId && input.cell.row === cell.row && input.cell.column === cell.column).map((input) => input.id)
      return this.risk.setModel({ ...model, inputs: model.inputs.filter((input) => !gone.includes(input.id)), correlations: model.correlations.filter((c) => !gone.includes(c.a) && !gone.includes(c.b)) })
    },
    setOutput: (ref: string, options: { threshold?: number | null; label?: string } = {}) => {
      const cell = this.cell(ref)
      const model = this.risk.model()
      const existing = model.outputs.find((output) => output.cell.sheetId === cell.sheetId && output.cell.row === cell.row && output.cell.column === cell.column)
      const output = { id: existing?.id ?? `out-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`, cell, ...options }
      return this.risk.setModel({ ...model, outputs: existing ? model.outputs.map((item) => (item === existing ? output : item)) : [...model.outputs, output] })
    },
    removeOutput: (ref: string) => {
      const cell = this.cell(ref)
      const model = this.risk.model()
      return this.risk.setModel({ ...model, outputs: model.outputs.filter((output) => !(output.cell.sheetId === cell.sheetId && output.cell.row === cell.row && output.cell.column === cell.column)) })
    },
    /** Correlation between two inputs (by cell); 0 removes it. */
    correlate: (refA: string, refB: string, r: number) => {
      const model = this.risk.model()
      const idOf = (ref: string) => {
        const cell = this.cell(ref)
        const input = model.inputs.find((item) => item.cell.sheetId === cell.sheetId && item.cell.row === cell.row && item.cell.column === cell.column)
        if (!input) throw new RiskError(`${ref} is not an uncertain input.`)
        return input.id
      }
      const a = idOf(refA)
      const b = idOf(refB)
      const others = model.correlations.filter((c) => !((c.a === a && c.b === b) || (c.a === b && c.b === a)))
      return this.risk.setModel({ ...model, correlations: r ? [...others, { a, b, r }] : others })
    },
    settings: (settings: { trials?: number; seed?: number | null; rawTrials?: boolean }) => this.risk.setModel({ ...this.risk.model(), ...settings }),
    clear: () => this.risk.setModel({ ...this.risk.model(), inputs: [], outputs: [], correlations: [] }),
    /** Cells whose formulas use RISK.* functions. */
    riskCells: () => this.risk.riskCells(this.service.activeUnitId()).map((cell) => this.refText({ sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }, this.context()!)),
    /** Runs the saved set-up; resolves with the summary per output (and draws the results sheet and charts). */
    run: async (options: { trials?: number; seed?: number | null; rawTrials?: boolean } = {}) => {
      const result = await this.runMonteCarlo(options)
      return {
        sheetId: result.sheetId,
        trialsSheetId: result.trialsSheetId,
        trials: result.completed,
        seed: result.seed,
        seconds: Number(result.seconds.toFixed(3)),
        trialsPerSecond: Math.round(result.trialsPerSecond),
        charts: result.charts.length,
        outputs: result.outputs.map(({ label, summary }) => ({
          label, mean: summary.mean, sd: summary.sd, min: summary.min, max: summary.max, percentiles: summary.percentiles,
          above: summary.above, below: summary.below, errors: summary.errors,
        })),
      }
    },
    service: () => this.risk,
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
