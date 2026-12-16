/**
 * The user-interface side of Solver and the ToolPak: opening the dialogs,
 * feeding grid clicks into reference fields, running a solve with progress and
 * Stop, drawing a tool's charts through the charts feature, and the
 * `window.__analysis` handle. The work itself is in the two services.
 */
import { IDialogService } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { cellName, formatRef, type RangeRef, type SheetInfo } from '../whatif/refs'
import type { AnalysisDialog } from './index'
import { emptyModel, readModel, type SolverModel } from './solver/model'
import type { Progress } from './solver/problem'
import { type ReportKind, type SolveOutcome, SolverService } from './solver/service'
import type { SolverStore } from './store'
import type { ChartRequest } from './toolpak/grid'
import { type ToolRequest, type ToolRun, ToolPakService } from './toolpak/service'
import type { ToolId } from './toolpak/tools'
import { AnalysisError } from './workbook'

export const DIALOG_KEYS: Record<AnalysisDialog, string> = {
  solver: 'sheet-analysis-solver',
  'data-analysis': 'sheet-analysis-data',
}

const DIALOGS: Record<AnalysisDialog, { title: string; width: number }> = {
  solver: { title: 'Solver Parameters', width: 540 },
  'data-analysis': { title: 'Data Analysis', width: 460 },
}

export interface DialogContext {
  unitId: string
  sheetId: string
  sheets: SheetInfo[]
  selection: RangeRef | null
}

/** A running solve, for the dialog's progress line and Stop button. */
export interface SolveHandle {
  stop(): void
  done: Promise<SolveOutcome>
}

export class AnalysisController {
  readonly solver: SolverService
  readonly toolpak: ToolPakService
  private readonly disposables: IDisposable[] = []
  private readonly open_ = new Map<AnalysisDialog, string>()
  private opened = 0
  private readonly selectionListeners = new Set<(ranges: RangeRef[]) => void>()

  constructor(private readonly univer: Univer, private readonly api_: FUniver, store: SolverStore) {
    this.solver = new SolverService(api_, store)
    this.toolpak = new ToolPakService(api_)
    const api = api_
    this.disposables.push(
      api.addEvent(api.Event.WorkbookDisposed, () => this.closeAll()),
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
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.selectionListeners.clear()
  }

  // ------------------------------------------------------------------ dialogs

  open(dialog: AnalysisDialog): void {
    if (this.open_.has(dialog) || !this.api_.getActiveWorkbook()) return
    this.closeAll()
    const { title, width } = DIALOGS[dialog]
    const id = `${DIALOG_KEYS[dialog]}-${++this.opened}`
    this.open_.set(dialog, id)
    this.univer.__getInjector().get(IDialogService).open({
      id,
      title: { title },
      children: { label: DIALOG_KEYS[dialog] },
      width,
      // No backdrop: cells behind the dialog can be clicked to fill reference fields.
      draggable: true,
      mask: false,
      onClose: () => this.close(dialog),
    })
  }

  close(dialog: AnalysisDialog): void {
    const id = this.open_.get(dialog)
    if (!id) return
    this.open_.delete(dialog)
    this.univer.__getInjector().get(IDialogService).close(id)
  }

  private closeAll(): void {
    for (const dialog of [...this.open_.keys()]) this.close(dialog)
  }

  isOpen(dialog: AnalysisDialog): boolean {
    return this.open_.has(dialog)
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
      sheets: this.solver.access.sheets(workbook.getId()),
      selection: box ? { sheetId, startRow: box.startRow, endRow: box.endRow, startColumn: box.startColumn, endColumn: box.endColumn } : null,
    }
  }

  onSelection(listener: (ranges: RangeRef[]) => void): () => void {
    this.selectionListeners.add(listener)
    return () => this.selectionListeners.delete(listener)
  }

  refText(range: RangeRef, context: DialogContext): string {
    return formatRef(range, context.sheets, context.sheetId)
  }

  focusGrid(): void {
    try {
      this.api_.getActiveWorkbook()?.getActiveRange()?.activate()
    } catch {
      // Nothing selected.
    }
  }

  describe(error: unknown): string {
    if (error instanceof AnalysisError) return error.message
    console.error('[analysis]', error)
    return `Something went wrong: ${error instanceof Error ? error.message : String(error)}`
  }

  // ------------------------------------------------------------------- solver

  /** Starts a solve; the returned handle stops it. Progress goes to `onProgress`. */
  startSolve(model: SolverModel, onProgress?: (progress: Progress) => void): SolveHandle {
    let stopped = false
    const context = this.context()
    const done = this.solver.solve(model, { stopped: () => stopped, progress: onProgress }, context?.sheetId, context?.unitId)
    return { stop: () => { stopped = true }, done }
  }

  /** Keep or restore after a solve, then the chosen reports. Selects the first report, as Excel does. */
  async finishSolve(outcome: SolveOutcome, keep: boolean, reports: ReportKind[]): Promise<void> {
    if (keep) this.solver.keep(outcome)
    else this.solver.saveModel(outcome.prepared.model, outcome.prepared.sheetId, outcome.prepared.unitId)
    if (!reports.length) return
    const ids = await this.solver.reports(outcome, reports)
    const workbook = this.api_.getWorkbook(outcome.prepared.unitId)
    const first = ids[0] && workbook?.getSheetBySheetId(ids[0])
    if (first) workbook!.setActiveSheet(first)
  }

  // ------------------------------------------------------------------ toolpak

  /** Runs a tool and draws its charts. */
  async runTool(request: ToolRequest): Promise<ToolRun> {
    const run = await this.toolpak.run(request)
    const workbook = this.api_.getWorkbook(run.unitId)
    const sheet = workbook?.getSheetBySheetId(run.sheetId)
    if (workbook && sheet) {
      workbook.setActiveSheet(sheet)
      for (const chart of run.grid.charts) await this.drawChart(run, chart)
      sheet.getRange(run.range.startRow, run.range.startColumn).activate()
    }
    return run
  }

  /** Inserts one chart over part of a tool's output through the charts feature (loaded on first use). */
  private async drawChart(run: ToolRun, request: ChartRequest): Promise<void> {
    const workbook = this.api_.getWorkbook(run.unitId)
    const sheet = workbook?.getSheetBySheetId(run.sheetId)
    if (!workbook || !sheet) return
    const { startRow, endRow, startColumn, endColumn } = request.range
    const r0 = run.range.startRow + startRow
    const c0 = run.range.startColumn + startColumn
    const a1 = `${cellName({ row: r0, column: c0 })}:${cellName({ row: run.range.startRow + endRow, column: run.range.startColumn + endColumn })}`
    sheet.getRange(a1).activate()
    const { getController } = await import('../charts/current')
    const { chartAltText, withChartAltText } = await import('../charts/alt-text')
    let charts = getController()
    const before = new Set(charts?.charts(run.unitId).map((chart) => chart.id) ?? [])
    let id: string | null = null
    // Alt text for the accessibility checker (src/charts/alt-text.ts).
    const about = request.xTitle && request.yTitle ? `${request.yTitle} by ${request.xTitle}.` : undefined
    await withChartAltText(chartAltText(request.type, request.title, about), async () => {
      if (charts) id = charts.insertChart({ type: request.type })
      else {
        // The first chart of a session loads the charts feature through its own command.
        await this.univer.__getInjector().get(ICommandService).executeCommand(`sheet-chart.ribbon.${request.type}`)
        for (let wait = 0; wait < 100 && !id; wait++) {
          await new Promise((resolve) => setTimeout(resolve, 50))
          charts = getController()
          id = charts?.charts(run.unitId).find((chart) => !before.has(chart.id))?.id ?? null
        }
      }
    })
    if (!charts || !id) return
    charts.updateChart(id, (spec) => ({
      ...spec,
      title: request.title,
      headers: true,
      categories: true,
      orientation: 'columns',
      legend: { ...spec.legend, show: request.type === 'line' || request.type === 'combo' || (request.type === 'scatter' && endColumn - startColumn > 1) },
      axes: {
        ...spec.axes,
        x: { ...spec.axes.x, title: request.xTitle ?? spec.axes.x.title },
        y: { ...spec.axes.y, title: request.yTitle ?? spec.axes.y.title },
      },
      series: request.secondaryLine !== undefined
        ? { ...spec.series, [String(request.secondaryLine)]: { ...spec.series[String(request.secondaryLine)], kind: 'line', secondary: true } }
        : spec.series,
    }))
    charts.closeEditor()
  }

  // ------------------------------------------------------- programmatic entry

  /** `window.__analysis` in development builds. References are A1 text on the active sheet. */
  readonly api = {
    open: (dialog: AnalysisDialog) => this.open(dialog),
    close: (dialog: AnalysisDialog) => this.close(dialog),
    /** The active sheet's stored model. */
    model: () => this.solver.model(),
    saveModel: (model: Partial<SolverModel>) => this.solver.saveModel(readModel({ ...emptyModel(), ...model })),
    /**
     * Solves a model (missing fields take Excel's defaults). With `keep`, the solution is written
     * (one undo step); `reports` adds report sheets.
     */
    solve: async (model: Partial<SolverModel>, options: { keep?: boolean; reports?: ReportKind[] } = {}) => {
      const full = readModel({ ...emptyModel(), ...model, options: { ...emptyModel().options, ...model.options } })
      const outcome = await this.startSolve(full).done
      if (options.keep || options.reports?.length) await this.finishSolve(outcome, !!options.keep, (options.reports ?? []).filter((kind) => outcome.reports.includes(kind)))
      return {
        status: outcome.result.status,
        message: outcome.message,
        objective: outcome.result.objective,
        variables: outcome.result.x,
        iterations: outcome.result.iterations,
        reports: outcome.reports,
        sensitivity: outcome.result.sensitivity,
      }
    },
    /** Runs a ToolPak tool: `runTool('regression', { inputY: 'A1:A20', inputX: 'B1:C20', labels: true }, { kind: 'sheet' })`. */
    runTool: async (tool: ToolId, options: Record<string, unknown>, output?: ToolRequest['output'], overwrite = false) => {
      const run = await this.runTool({ tool, options: options as ToolRequest['options'], output, overwrite })
      return { sheetId: run.sheetId, range: run.range, values: run.grid.values(), charts: run.grid.charts.map((chart) => chart.title) }
    },
    saveModelToRange: (at: string) => this.solver.saveModelToRange(this.solver.model(), at),
    loadModelFromRange: (range: string) => this.solver.loadModelFromRange(range),
    services: () => ({ solver: this.solver, toolpak: this.toolpak }),
  }
}

