/**
 * Risk analysis as operations on a workbook, with no user interface:
 * sensitivity (tornado and spider) and Monte Carlo simulation, plus the
 * saved Monte Carlo set-up. The dialogs and `window.__risk` call this; so do
 * the tests, against the headless engine.
 *
 * Every trial goes through the what-if scratch evaluator (src/whatif/scratch.ts):
 * the user's sheets are never switched to trial values, nothing reaches the
 * undo stack, and only the formulas downstream of the inputs are recalculated
 * (the evaluator records that plan on the first trial and replays it).
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { ICommandService, IUndoRedoService } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { AnalysisError, WorkbookAccess } from '../analysis/workbook'
import type { AuditEngine } from '../audit/engine'
import { connectAuditEngine } from '../audit/worker'
import type { Evaluator } from '../whatif/evaluator'
import { cellKey, cellName, type CellRef, type CellValue, quoteSheetName } from '../whatif/refs'
import { spearman } from './correlation'
import { DEFAULT_TRIALS, drawSamples, MAX_RAW_ROWS, modelProblems, readModel, type RiskModel } from './model'
import { randomSeed } from './random'
import { type Report, simulationReport, tornadoReport, trialsReport } from './reports'
import {
  resolveRange, type ResolvedInput, type SensitivityInputSpec, spiderCases, spiderSteps, tornadoCases, tornadoRows,
} from './sensitivity'
import { summarize } from './stats'
import { SET_RISK_MODEL_MUTATION, type RiskStore, type SetRiskModelParams } from './store'
import { usesRiskFunction } from './functions'

/** A problem the user can fix: shown as is. */
export class RiskError extends Error {}

/** What the risk tools need from the what-if service: the evaluator, and a way to wait for pending calculation. */
export interface EvaluatorSource {
  evaluator(unitId: string): Evaluator
  settled(): Promise<void>
  labelOf(unitId: string, cell: CellRef): string
}

export interface SensitivityRequest {
  output: CellRef
  inputs: Array<SensitivityInputSpec & { cell: CellRef; label?: string }>
  /** Also the spider table and chart. */
  spider?: boolean
  /** Spider range either side of the base, default 0.2 (±20%), in steps of `spiderStep` (default 0.05). */
  spiderRange?: number
  spiderStep?: number
}

export interface ReportResult {
  unitId: string
  sheetId: string
  report: Report
}

export interface SensitivityResult extends ReportResult {
  base: CellValue
  rows: ReturnType<typeof tornadoRows>['rows']
}

export interface RunOptions {
  onProgress?: (done: number, total: number) => void
  isCancelled?: () => boolean
  /** Overrides of the saved set-up for this run only. */
  trials?: number
  seed?: number | null
  rawTrials?: boolean
  /** Recalculate only formulas that feed an output (default true); false recalculates everything downstream of the inputs. */
  prune?: boolean
}

export interface OutputResult {
  label: string
  cell: CellRef
  summary: ReturnType<typeof summarize>
}

export interface SimulationResult extends ReportResult {
  trials: number
  completed: number
  cancelled: boolean
  seed: number
  seconds: number
  trialsPerSecond: number
  outputs: OutputResult[]
  /** Input samples (`inputs[j][t]`), for checks. */
  samples: Float64Array[]
  riskCells: CellRef[]
  trialsSheetId: string | null
}

export class RiskService {
  readonly access: WorkbookAccess
  private readonly injector: Injector
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService
  private audit: AuditEngine | null = null

  constructor(readonly api: FUniver, readonly store: RiskStore, private readonly source: EvaluatorSource) {
    this.access = new WorkbookAccess(api)
    this.injector = this.access.injector
    this.commands = this.access.commands
    this.undoRedo = this.injector.get(IUndoRedoService)
  }

  activeUnitId(): string {
    try {
      return this.access.activeUnitId()
    } catch (error) {
      throw new RiskError((error as Error).message)
    }
  }

  // ------------------------------------------------------------------ cells

  /** Number format of a cell, or null. */
  formatOf(unitId: string, cell: CellRef): string | null {
    const styles = this.access.workbook(unitId).getWorkbook().getStyles()
    return styles.getStyleByCell(this.access.raw(unitId, cell))?.n?.pattern ?? null
  }

  /**
   * How reports name a cell: its defined name, else the text to its left with the
   * address (`Revenue growth (C6)`), with the sheet when it is not `onSheet`.
   */
  describeCell(unitId: string, cell: CellRef, onSheet?: string): string {
    const name = this.source.labelOf(unitId, cell)
    if (!name.startsWith('$')) return name
    const sheet = this.access.sheet(unitId, cell.sheetId)
    let text: string | null = null
    for (let column = cell.column - 1; column >= 0 && !text; column--) {
      const value = sheet.getCellRaw(cell.row, column)?.v
      if (typeof value === 'string' && value.trim()) text = value.trim()
    }
    const address = cell.sheetId === onSheet ? cellName(cell) : `${quoteSheetName(this.access.sheetName(unitId, cell.sheetId))}!${cellName(cell)}`
    return text ? `${text} (${address})` : address
  }

  /** Cells whose formulas call a RISK.* function, in sheet order. */
  riskCells(unitId: string): CellRef[] {
    const workbook = this.access.workbook(unitId).getWorkbook()
    const model = this.injector.has(FormulaDataModel) ? this.injector.get(FormulaDataModel) : null
    const found: CellRef[] = []
    for (const sheet of workbook.getSheets()) {
      const sheetId = sheet.getSheetId()
      sheet.getCellMatrix().forValue((row, column, cell) => {
        if (!cell?.f && !cell?.si) return
        const formula = cell.f || model?.getFormulaStringByCell(row, column, sheetId, unitId) || null
        if (usesRiskFunction(formula)) found.push({ sheetId, row, column })
      })
    }
    return found
  }

  // ------------------------------------------------------------------ model

  model(unitId = this.activeUnitId()): RiskModel {
    return this.store.get(unitId)
  }

  /** Replaces the saved set-up: one undoable step. */
  setModel(model: RiskModel, unitId = this.activeUnitId()): RiskModel {
    const previous = this.store.get(unitId)
    const next = readModel(JSON.parse(JSON.stringify(model)))
    if (JSON.stringify(next) === JSON.stringify(previous)) return previous
    const redo = { id: SET_RISK_MODEL_MUTATION, params: { unitId, model: next } satisfies SetRiskModelParams }
    const undo = { id: SET_RISK_MODEL_MUTATION, params: { unitId, model: previous } satisfies SetRiskModelParams }
    this.commands.syncExecuteCommand(redo.id, redo.params)
    this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return next
  }

  // ------------------------------------------------------------ sensitivity

  async sensitivity(request: SensitivityRequest, unitId = this.activeUnitId()): Promise<SensitivityResult> {
    if (!request.inputs.length) throw new RiskError('Pick at least one input cell.')
    const seen = new Set<string>()
    for (const input of request.inputs) {
      if (seen.has(cellKey(input.cell))) throw new RiskError(`${cellName(input.cell)} is listed twice.`)
      seen.add(cellKey(input.cell))
      if (cellKey(input.cell) === cellKey(request.output)) throw new RiskError('The output cell cannot also be an input.')
    }
    if (!this.access.hasFormula(unitId, request.output)) throw new RiskError('The output cell must contain a formula.')
    await this.source.settled()
    const sheetId = request.output.sheetId
    const resolved: ResolvedInput[] = request.inputs.map((input) => {
      const label = input.label || this.describeCell(unitId, input.cell, sheetId)
      try {
        return resolveRange(label, this.access.value(unitId, input.cell), input)
      } catch (error) {
        throw new RiskError((error as Error).message)
      }
    })
    const cells = request.inputs.map((input) => input.cell)
    const evaluator = this.source.evaluator(unitId)
    const tornado = await evaluator.evaluateBatch(cells, tornadoCases(resolved), [request.output])
    if (tornado.cancelled) throw new RiskError('The calculation was stopped.')
    const { base, rows } = tornadoRows(resolved, tornado.values)
    const formats = new Map(request.inputs.map((input, j) => [resolved[j].label, this.formatOf(unitId, input.cell)]))

    let spider: { steps: number[]; inputs: string[]; values: CellValue[][] } | undefined
    if (request.spider) {
      const steps = spiderSteps(request.spiderRange ?? 0.2, request.spiderStep ?? 0.05)
      const run = await evaluator.evaluateBatch(cells, spiderCases(resolved, steps), [request.output])
      if (run.cancelled) throw new RiskError('The calculation was stopped.')
      spider = {
        steps,
        inputs: resolved.map((input) => input.label),
        values: resolved.map((_, j) => steps.map((__, i) => run.values[j * steps.length + i]?.[0] ?? null)),
      }
    }
    const outputLabel = this.describeCell(unitId, request.output, sheetId)
    const report = tornadoReport({
      outputLabel,
      outputFormat: this.formatOf(unitId, request.output),
      base,
      rows: rows.map((row) => ({ ...row, format: formats.get(row.label) ?? null })),
      spider,
    })
    const newSheet = this.insert(unitId, report)
    return { unitId, sheetId: newSheet, report, base, rows }
  }

  // ------------------------------------------------------------- Monte Carlo

  /** Runs the saved set-up (with `options` overriding trials, seed or raw output) and writes the results sheet. */
  async simulate(options: RunOptions = {}, unitId = this.activeUnitId(), modelOverride?: RiskModel): Promise<SimulationResult> {
    const model = modelOverride ?? this.store.get(unitId)
    const trials = options.trials ?? model.trials ?? DEFAULT_TRIALS
    const seed = options.seed !== undefined ? (options.seed ?? randomSeed()) : (model.seed ?? randomSeed())
    const rawTrials = options.rawTrials ?? model.rawTrials
    const inputKeys = new Set(model.inputs.map((input) => cellKey(input.cell)))
    const riskCells = this.riskCells(unitId).filter((cell) => !inputKeys.has(cellKey(cell)))
    const problems = modelProblems({ ...model, trials, seed }, { riskCells: riskCells.length })
    if (problems.length) throw new RiskError(problems.join('\n'))
    for (const output of model.outputs) {
      if (inputKeys.has(cellKey(output.cell))) throw new RiskError(`${cellName(output.cell)} is both an input and an output.`)
    }

    await this.source.settled()
    const started = performance.now()
    const samples = drawSamples(model, trials, seed)
    // Inputs with a distribution get their sampled values; RISK.* cells are listed as inputs with no
    // value so they are recalculated (and draw) in every trial.
    const inputs = [...model.inputs.map((input) => input.cell), ...riskCells]
    const k = model.inputs.length
    const cases: Array<Array<number | undefined>> = new Array(trials)
    for (let t = 0; t < trials; t++) {
      const row: Array<number | undefined> = new Array(inputs.length)
      for (let j = 0; j < k; j++) row[j] = samples[j][t]
      cases[t] = row
    }
    // RISK.* cells are read back too, for the raw-trials sheet.
    const targets = [...model.outputs.map((output) => output.cell), ...riskCells]
    const keep = options.prune === false ? null : await this.formulasFeeding(unitId, model.outputs.map((output) => output.cell), riskCells)
    const run = await this.source.evaluator(unitId).evaluateBatch(inputs, cases, targets, {
      seed,
      ...(keep ? { keep } : {}),
      onProgress: options.onProgress,
      isCancelled: options.isCancelled,
    })
    const seconds = (performance.now() - started) / 1000
    const completed = run.values.length
    if (!completed) throw new RiskError('The simulation was stopped before any trial finished.')

    const sheetId = model.outputs[0]?.cell.sheetId ?? this.access.activeSheetId(unitId)
    const outputs: OutputResult[] = model.outputs.map((output, j) => ({
      label: output.label || this.describeCell(unitId, output.cell, sheetId),
      cell: output.cell,
      summary: summarize(run.values.map((row) => row[j]), output.threshold ?? null),
    }))
    const labels = new Map(model.inputs.map((input) => [input.id, input.label || this.describeCell(unitId, input.cell, sheetId)]))
    const index = new Map(model.inputs.map((input, j) => [input.id, j]))
    const correlated = new Set(model.correlations.filter((c) => c.r !== 0).flatMap((c) => [c.a, c.b]))
    const report = simulationReport({
      trials,
      completed,
      cancelled: run.cancelled,
      seed,
      seconds,
      inputs: model.inputs.map((input) => ({ label: labels.get(input.id)!, distribution: input.distribution, truncation: input.truncation, correlated: correlated.has(input.id) })),
      riskCells: riskCells.map((cell) => this.describeCell(unitId, cell, sheetId)),
      correlations: model.correlations.map((c) => ({
        a: labels.get(c.a) ?? c.a,
        b: labels.get(c.b) ?? c.b,
        r: c.r,
        achieved: completed > 2 ? spearman(samples[index.get(c.a)!].subarray(0, completed), samples[index.get(c.b)!].subarray(0, completed)) : null,
      })),
      outputs: model.outputs.map((output, j) => ({
        label: outputs[j].label,
        format: this.formatOf(unitId, output.cell),
        base: this.access.value(unitId, output.cell),
        threshold: output.threshold ?? null,
        summary: outputs[j].summary,
      })),
    })
    const resultSheet = this.insert(unitId, report)

    let trialsSheetId: string | null = null
    if (rawTrials) {
      const rows = Math.min(completed, MAX_RAW_ROWS)
      const columns = [
        ...model.inputs.map((input, j) => ({ label: labels.get(input.id)!, format: this.formatOf(unitId, input.cell), values: samples[j] })),
        ...riskCells.map((cell, j) => ({ label: this.describeCell(unitId, cell, sheetId), format: this.formatOf(unitId, cell), values: run.values.map((row) => row[model.outputs.length + j]) })),
        ...model.outputs.map((output, j) => ({ label: outputs[j].label, format: this.formatOf(unitId, output.cell), values: run.values.map((row) => row[j]) })),
      ]
      trialsSheetId = this.insert(unitId, trialsReport(columns, rows))
    }
    return {
      unitId, sheetId: resultSheet, report, trials, completed, cancelled: run.cancelled, seed, seconds,
      trialsPerSecond: seconds > 0 ? completed / seconds : 0, outputs, samples, riskCells, trialsSheetId,
    }
  }

  /**
   * The formula cells the outputs depend on, directly or not (from the audit reference graph,
   * src/audit), plus `extra`. Trials then recalculate only formulas that are both downstream of
   * an input and upstream of an output. Null (recalculate everything downstream) when the graph
   * cannot say for sure: a dynamic reference it could not resolve, or a walk cut short.
   */
  async formulasFeeding(unitId: string, outputs: CellRef[], extra: CellRef[] = []): Promise<CellRef[] | null> {
    try {
      this.audit ??= connectAuditEngine(this.injector)
      const trace = await this.audit.trace({ unitId, cells: outputs, direction: 'precedents' })
      if (trace.untraced.length || trace.truncated) return null
      const cells = new Map<string, CellRef>()
      for (const cell of [...outputs, ...extra]) cells.set(cellKey(cell), cell)
      for (const { to } of trace.edges) cells.set(cellKey(to), { sheetId: to.sheetId, row: to.row, column: to.column })
      return [...cells.values()]
    } catch (error) {
      console.warn('[risk] could not read the reference graph; every downstream formula will be recalculated', error)
      return null
    }
  }

  private insert(unitId: string, report: Report): string {
    try {
      return this.access.insertSheet(unitId, report.name, report.grid, report.widths ? { widths: report.widths } : {})
    } catch (error) {
      if (error instanceof AnalysisError) throw new RiskError(error.message)
      throw error
    }
  }
}
