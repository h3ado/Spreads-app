import type { ICellData, Injector, IUnitRange, Nullable } from '@univerjs/presets'
import type { IFormulaDatasetConfig } from '@univerjs/engine-formula'
import { beginTrial, endTrial } from '../risk/context'
import { cellOfValue, type CellValue, valueOfCell } from './refs'
import { ObjectMatrix } from '@univerjs/presets'
import {
  FormulaDataModel,
  ICalculateFormulaService,
  IFormulaCurrentConfigService,
  IFormulaDependencyGenerator,
  IFormulaRuntimeService,
} from '@univerjs/engine-formula'

/**
 * Scratch evaluation inside the formula engine: "what would these cells be if
 * those cells held other values?", answered without changing the workbook.
 *
 * It runs on whichever thread calculates formulas (the formula worker in the
 * app, the test thread under Vitest), so this module must stay free of DOM and
 * UI imports.
 *
 * How it works. A normal recalculation loads the workbook's cells into the
 * engine's "current config", works out which formulas depend on the dirty
 * ranges, evaluates them into a runtime buffer, and only at the very end writes
 * that buffer to the workbook and tells the UI. A scratch run does the same
 * first three steps and then throws the buffer away after reading the cells it
 * was asked about:
 *  - the trial inputs are laid over the loaded cells through the prototype
 *    chain (an object whose prototype is the real row, holding only the changed
 *    cell), so the real cell objects are never written to;
 *  - the changed cells are passed as the dirty ranges, so only the formulas
 *    downstream of them are evaluated;
 *  - the last step (apply results, notify) is skipped, so nothing reaches the
 *    workbook, the grid, the undo stack or the other thread.
 * Runs go through the engine's own serial queue, so they never interleave with
 * a real recalculation.
 *
 * Speed. Working out which formulas to run costs the engine a pass over every
 * formula in the workbook (about 0.6 s for 50,000 formulas), far more than
 * evaluating a small model. The set and order of formulas downstream of given
 * input cells does not depend on the trial values, so the first evaluation for
 * a set of inputs records that plan and later ones replay it, skipping the
 * dependency pass. A plan is dropped as soon as the engine completes a real
 * recalculation (formulas may have changed), and is not recorded at all when
 * the run involved circular references or spilled arrays, whose plans do
 * depend on the values.
 *
 * This reaches into engine internals that the type definitions mark protected.
 * `@univerjs/engine-formula` is pinned to an exact version for that reason, and
 * `createScratchEngine` checks for every member it uses.
 */

export type ScratchValue = CellValue

export interface ScratchCell {
  sheetId: string
  row: number
  column: number
}

export interface ScratchRequest {
  unitId: string
  /** Cells that receive trial values. */
  inputs: ScratchCell[]
  /** One array per evaluation, aligned with `inputs`. `undefined` leaves that input as it is. */
  cases: Array<Array<ScratchValue | undefined>>
  /** Cells to read after each evaluation. */
  targets: ScratchCell[]
  /**
   * Monte Carlo: case `i` is trial `firstTrial + i`, and RISK.* functions draw from `seed`
   * instead of returning their mean (src/risk/context.ts). Their cells must be among
   * `inputs` (left `undefined`) so they are recalculated in every trial.
   */
  sampling?: { seed: number; firstTrial: number }
  /**
   * Formula cells the targets depend on (from the audit graph). When given, a replayed plan
   * keeps only these, so formulas downstream of the inputs that no target reads are skipped.
   */
  keep?: ScratchCell[]
}

export interface ScratchResponse {
  /** `values[case][target]`. Errors come back as their text (`#DIV/0!`). Shorter than `cases` if the engine was stopped. */
  values: ScratchValue[][]
  cancelled: boolean
}

export interface ScratchDependsRequest {
  unitId: string
  inputs: ScratchCell[]
  targets: ScratchCell[]
}

/**
 * The same two calls whether the engine is on this thread or behind the worker's RPC channel,
 * so arguments and results are plain data.
 */
export interface ScratchEngine {
  run(request: ScratchRequest): Promise<ScratchResponse>
  /** For each target: is it a formula downstream of any of the inputs? */
  depends(request: ScratchDependsRequest): Promise<boolean[]>
}

type SheetData = { cellData: ObjectMatrix<Nullable<ICellData>> } & Record<string, unknown>
type UnitData = Record<string, Record<string, SheetData | undefined> | undefined>

/** The engine members a scratch run uses that are not part of the public interfaces. */
interface CalculateInternals {
  _executionQueue: { run<T>(task: () => Promise<T>): Promise<T> }
  _executionInProgressListener$: { next(value: unknown): void }
  _executeStep(): Promise<unknown>
  _loadCalculationSettings(settings?: unknown): void
  _preserveCircularUnits: Set<string>
  _isCalculateTreeModel: boolean
}

/** What the engine's calculation loop reads from a dependency tree; enough to replay one. */
interface PlanStep {
  unitId: string
  subUnitId: string
  row: number
  column: number
  rowCount: number
  columnCount: number
  formula: string
  refOffsetX: number
  refOffsetY: number
  formulaId?: string
  featureId?: string
  getDirtyData?: unknown
  cycleGroup?: string
}

interface GeneratorInternals {
  generate(isCalculateTreeModel?: boolean): Promise<PlanStep[]>
  finishReferenceContext?(completed: boolean): void
}

interface RuntimeInternals {
  reset(): void
  beginCircularReferences(): void
  isStopExecution(): boolean
  getUnitData(): Record<string, Record<string, ObjectMatrix<Nullable<ICellData>> | undefined> | undefined>
  getRuntimeArrayFormulaCellData(): Record<string, Record<string, ObjectMatrix<Nullable<ICellData>> | undefined> | undefined>
  clearInvertedIndexCache?(): void
  releaseCalculationCache?(): void
}

function trialCell(base: Nullable<ICellData>, value: ScratchValue): ICellData {
  // Keeps the style (number formats matter to TEXT() and friends) but never the formula.
  return { ...(base?.s !== undefined ? { s: base.s } : {}), ...cellOfValue(value) }
}

/** A view of `base` with some cells replaced. `base` itself is not touched. */
function overlay(base: ObjectMatrix<Nullable<ICellData>>, cells: Array<{ row: number; column: number; cell: ICellData }>) {
  const real = base.getMatrix() as Record<number, Record<number, Nullable<ICellData>> | undefined>
  const root = Object.create(real) as Record<number, Record<number, Nullable<ICellData>>>
  for (const { row, column, cell } of cells) {
    if (!Object.prototype.hasOwnProperty.call(root, row)) root[row] = Object.create(real[row] ?? null)
    root[row][column] = cell
  }
  return new ObjectMatrix<Nullable<ICellData>>(root)
}

export function createScratchEngine(injector: Injector): ScratchEngine {
  const service = injector.get(ICalculateFormulaService) as unknown as CalculateInternals
  const config = injector.get(IFormulaCurrentConfigService)
  const runtime = injector.get(IFormulaRuntimeService) as unknown as RuntimeInternals
  const generator = injector.get(IFormulaDependencyGenerator) as unknown as GeneratorInternals
  const model = injector.get(FormulaDataModel)

  if (typeof service._executeStep !== 'function' || typeof service._executionQueue?.run !== 'function'
    || typeof service._loadCalculationSettings !== 'function' || !service._executionInProgressListener$
    || typeof generator.generate !== 'function') {
    throw new Error('What-if evaluation does not support this version of the formula engine.')
  }

  /**
   * Per set of input cells: the formulas downstream of them, and their calculation order
   * (`steps` is null when a run with these inputs cannot be replayed).
   */
  const plans = new Map<string, { steps: PlanStep[] | null; members: Set<string> }>()
  const memberKey = (sheetId: string, row: number, column: number) => `${sheetId}!${row},${column}`
  // Any real recalculation may mean formulas or structure changed.
  injector.get(ICalculateFormulaService).executionCompleteListener$.subscribe(() => plans.clear())

  type FormulaData = Record<string, Record<string, Record<number, Record<number, unknown>> | undefined> | undefined>

  /** Formula data with the formulas of the changed cells removed, so their trial values are not recalculated away. */
  const withoutFormulas = (unitId: string, cells: ScratchCell[]): FormulaData => {
    const all = model.getFormulaData() as unknown as FormulaData
    const held = cells.filter(({ sheetId, row, column }) => all[unitId]?.[sheetId]?.[row]?.[column] != null)
    if (!held.length) return all
    const unit = { ...all[unitId] }
    for (const { sheetId, row, column } of held) {
      const sheet = (unit[sheetId] = { ...unit[sheetId] })
      const cellsInRow = (sheet[row] = { ...sheet[row] })
      delete cellsInRow[column]
    }
    return { ...all, [unitId]: unit }
  }

  /** One evaluation. Resolves to the target values, or null if the engine was stopped part-way. */
  const evaluate = (unitId: string, inputs: ScratchCell[], values: Array<ScratchValue | undefined>, targets: ScratchCell[], trial?: { seed: number; trial: number }, keep?: ScratchCell[]) =>
    service._executionQueue.run(async (): Promise<ScratchValue[] | null> => {
      const changed = inputs.flatMap((input, i) => (values[i] === undefined ? [] : [{ ...input, value: values[i] as ScratchValue }]))
      // Every input is dirty even when a case leaves it alone, so one plan serves all cases of a request.
      const dirtyRanges: IUnitRange[] = inputs.map(({ sheetId, row, column }) => ({
        unitId,
        sheetId,
        range: { startRow: row, endRow: row, startColumn: column, endColumn: column },
      }))
      const key = planKey(unitId, inputs, keep)
      const plan = plans.get(key)?.steps

      const dataset: IFormulaDatasetConfig = {
        // Assembling the formula data is itself a pass over every formula; a replayed plan does not read it.
        formulaData: (plan ? {} : withoutFormulas(unitId, changed)) as IFormulaDatasetConfig['formulaData'],
        arrayFormulaCellData: model.getArrayFormulaCellData(),
        arrayFormulaRange: model.getArrayFormulaRange(),
        forceCalculate: false,
        dirtyRanges,
        dirtyNameMap: {},
        dirtyDefinedNameMap: {},
        dirtyUnitFeatureMap: {},
        dirtyUnitOtherFormulaMap: {},
        clearDependencyTreeCache: {},
      }

      // Progress events would flash "calculating" in the status bar for every trial.
      const progress = service._executionInProgressListener$
      service._executionInProgressListener$ = { next() {} }
      const generate = generator.generate
      const passes: PlanStep[][] = []
      generator.generate = plan
        // The engine consumes the list it is given, so each run gets its own copy.
        ? async () => plan.slice()
        : async (treeModel) => {
          const trees = await generate.call(generator, treeModel)
          // Copied out: the engine consumes the list, and tree objects are not ours to keep.
          passes.push(trees.map((tree) => ({
            unitId: tree.unitId,
            subUnitId: tree.subUnitId,
            row: tree.row,
            column: tree.column,
            rowCount: tree.rowCount,
            columnCount: tree.columnCount,
            formula: tree.formula,
            refOffsetX: tree.refOffsetX,
            refOffsetY: tree.refOffsetY,
            formulaId: tree.formulaId,
            featureId: tree.featureId,
            getDirtyData: tree.getDirtyData,
            cycleGroup: tree.cycleGroup,
          })))
          return trees
        }
      let completed = false
      try {
        config.load(dataset)
        const sheets = (config.getUnitData() as unknown as UnitData)[unitId]
        if (!sheets) throw new Error('The workbook is not loaded in the formula engine.')
        const bySheet = new Map<string, Array<{ row: number; column: number; cell: ICellData }>>()
        for (const { sheetId, row, column, value } of changed) {
          const sheet = sheets[sheetId]
          if (!sheet) throw new Error('A changing cell is on a sheet that no longer exists.')
          const list = bySheet.get(sheetId) ?? []
          list.push({ row, column, cell: trialCell(sheet.cellData.getValue(row, column), value) })
          bySheet.set(sheetId, list)
        }
        // `sheets` is the engine's own shallow copy for this run, so swapping a sheet entry stays local to it.
        for (const [sheetId, cells] of bySheet) sheets[sheetId] = { ...sheets[sheetId]!, cellData: overlay(sheets[sheetId]!.cellData, cells) }

        runtime.reset()
        service._loadCalculationSettings(undefined)
        service._preserveCircularUnits = new Set()
        service._isCalculateTreeModel = false
        runtime.beginCircularReferences()
        // Set inside the queued task, so a real recalculation can never run while RISK.* are sampling.
        if (trial) beginTrial(trial)
        await service._executeStep()
        completed = !runtime.isStopExecution()
        if (!completed) return null

        if (!plan && !plans.has(key)) {
          // A second pass means arrays spilled; a cycle group means iteration. Neither replays safely.
          const replayable = passes.length === 1 && passes[0].every((step) => step.cycleGroup == null)
          const members = new Set(passes.flat().filter((step) => step.formula).map((step) => memberKey(step.subUnitId, step.row, step.column)))
          if (plans.size > 64) plans.clear()
          let steps = replayable ? passes[0] : null
          if (steps && keep) {
            const wanted = new Set(keep.map((cell) => memberKey(cell.sheetId, cell.row, cell.column)))
            // Order is kept, so the pruned plan is still in calculation order. A step that is not a
            // cell formula (a feature or other-formula step) is kept, to be safe.
            steps = steps.filter((step) => !step.formula || step.featureId || wanted.has(memberKey(step.subUnitId, step.row, step.column)))
          }
          plans.set(key, { steps, members })
        }

        const calculated = runtime.getUnitData()[unitId] ?? {}
        const spilled = runtime.getRuntimeArrayFormulaCellData()[unitId] ?? {}
        const stored = (model.getArrayFormulaCellData()[unitId] ?? {}) as Record<string, Record<number, Record<number, Nullable<ICellData>>> | undefined>
        return targets.map(({ sheetId, row, column }) => {
          const cell = calculated[sheetId]?.getValue(row, column)
            ?? spilled[sheetId]?.getValue(row, column)
            ?? sheets[sheetId]?.cellData.getValue(row, column)
          // A cell inside a spill range holds nothing itself; its value lives with the array formula.
          return valueOfCell(cell?.v !== undefined && cell.v !== null ? cell : stored[sheetId]?.[row]?.[column] ?? cell)
        })
      } finally {
        if (trial) endTrial()
        generator.generate = generate
        service._executionInProgressListener$ = progress
        generator.finishReferenceContext?.(completed)
        runtime.clearInvertedIndexCache?.()
        runtime.reset()
        runtime.releaseCalculationCache?.()
      }
    })

  /** The `keep` part of a plan key, worked out once per request rather than once per case. */
  const keepKeys = new WeakMap<ScratchCell[], string>()
  const keepKey = (keep: ScratchCell[]) => {
    let key = keepKeys.get(keep)
    if (key === undefined) keepKeys.set(keep, (key = keep.map(({ sheetId, row, column }) => `${sheetId}!${row},${column}`).sort().join(';')))
    return key
  }
  const planKey = (unitId: string, inputs: ScratchCell[], keep?: ScratchCell[]) => JSON.stringify([
    unitId,
    inputs.map(({ sheetId, row, column }) => [sheetId, row, column]),
    ...(keep ? [keepKey(keep)] : []),
  ])

  return {
    async run({ unitId, inputs, cases, targets, sampling, keep }) {
      const values: ScratchValue[][] = []
      for (const [i, trial] of cases.entries()) {
        const result = await evaluate(unitId, inputs, trial, targets, sampling && { seed: sampling.seed, trial: sampling.firstTrial + i }, keep)
        if (!result) return { values, cancelled: true }
        values.push(result)
      }
      return { values, cancelled: false }
    },
    async depends({ unitId, inputs, targets }) {
      const key = planKey(unitId, inputs)
      // An evaluation that changes nothing still records what is downstream of the inputs.
      if (!plans.has(key)) await evaluate(unitId, inputs, [], [])
      const members = plans.get(key)?.members
      return targets.map(({ sheetId, row, column }) => members?.has(memberKey(sheetId, row, column)) ?? false)
    },
  }
}
