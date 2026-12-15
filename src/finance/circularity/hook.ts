/**
 * Circular groups in the formula engine (runs where formulas calculate: the worker, or
 * the only thread in headless tests).
 *
 * Univer 1.6.3 already iterates circular references the way Excel does: each strongly
 * connected group of formula cells is calculated in turn (Gauss-Seidel), up to the
 * workbook's maximum iterations, stopping once no cell changed by more than the maximum
 * change; with iteration off a loop keeps its last value (0 when new). It reports each
 * group's cells with `iterations` and `converged` (tests/finance/circularity.test.ts).
 * Two things are added here, by wrapping the engine's `_iterateCalculationGroup`:
 *
 * 1. Statistics: the largest change of each iteration (`changes`, the last
 *    `HISTORY` of them on the group's first cell), `lastChange` and the first error value
 *    a cell took (`error`), added to the cells the engine reports. The UI uses them for
 *    the convergence chip and to tell a diverging model (./model.ts).
 * 2. Broken loops with iteration off: a group with a formula that reads a circuit-breaker
 *    name (CircBreaker…) is calculated cell by cell until its values stop changing
 *    exactly. When the switch is 0 the IF cuts the loop and the values settle within a
 *    few sweeps: the group is reported with `broken: true` (no circular-reference
 *    warning) and its results are kept. When they do not settle the loop is live: the
 *    old values are put back and the group is reported as the engine would.
 *
 * Relies on `CalculateFormulaService` internals of `@univerjs/engine-formula` 1.6.3
 * (`_iterateCalculationGroup`, `_getIterationCell`, `_getCalculationSettings`,
 * `_runtimeService._runtimeData`, `_pendingCircularReferences`): re-run
 * tests/finance/circularity.test.ts before upgrading Univer. When a member is missing
 * nothing is patched and the engine behaves as stock.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { ICalculateFormulaService } from '@univerjs/engine-formula'

/** Changes kept per group (the last ones). */
export const HISTORY = 40
/** Largest loop calculated sweep by sweep with iteration off; bigger ones are left to the engine. */
export const MAX_BROKEN_GROUP = 2_000
/** Names that count as a circuit breaker in a formula (as the integrity rule `circular-no-breaker`). */
export const BREAKER_NAME = /circ|breaker|switch/i

const PATCHED = Symbol.for('spreadsheet-app.circularity-hook')
const NUMBER = 2

interface Tree {
  unitId: string
  subUnitId: string
  row: number
  column: number
  formula?: string
}

interface Step { tree: Tree; preserve: boolean; iteration: number }
interface CellValue { v?: unknown; t?: number | null }
interface Settings { iterativeCalculation: boolean; maxIterations: number; maxChange: number }

interface Matrix { getValue(row: number, column: number): CellValue | undefined; setValue(row: number, column: number, value: CellValue): void }

interface Runtime {
  recordCircularReferences(cells: unknown[]): void
  getCalculationCache?: () => { references: { clear(): void } } | undefined
  _runtimeData?: Record<string, Record<string, Matrix | undefined> | undefined>
  _runtimeClearArrayFormulaCellData?: Record<string, Record<string, Matrix | undefined> | undefined>
  _pendingCircularReferences?: Map<string, Record<string, unknown>>
}

interface Service {
  _iterateCalculationGroup(group: Tree[], groupId: string): AsyncGenerator<Step>
  _getIterationCell(tree: Tree): CellValue
  _getCalculationSettings(unitId: string): Settings
  _runtimeService: Runtime
  _currentConfigService: { getUnitData(): Record<string, Record<string, { cellData: Matrix } | undefined> | undefined> }
  [PATCHED]?: boolean
}

/** Extra fields on the circular-reference cells the engine reports. */
export interface CircularStats {
  /** Largest change of each iteration, oldest first (at most HISTORY; group's first cell only). */
  changes?: number[]
  /** Largest change in the last iteration (NaN when a value changed type, e.g. to an error). */
  lastChange?: number
  /** The first error value a cell of the group ended with (`#NUM!`). */
  error?: string
  /** Iteration off and a circuit breaker cut the loop: calculated without iterating. */
  broken?: boolean
}

const isError = (value: unknown): value is string => typeof value === 'string' && /^#[A-Z0-9/!?.]+[!?]?$/.test(value) && value.length <= 8

/** How much a value moved: |after − before| for numbers, 0 when equal, NaN when it changed otherwise. */
export function changeOf(before: CellValue, after: CellValue): number {
  const a = before.v
  const b = after.v
  if (typeof a === 'number' && typeof b === 'number') return Number.isFinite(a) && Number.isFinite(b) ? Math.abs(b - a) : Number.NaN
  return a === b ? 0 : Number.NaN
}

const key = (tree: Tree) => JSON.stringify([tree.unitId, tree.subUnitId, tree.row, tree.column])

function formulaOf(service: Service, tree: Tree): string {
  if (tree.formula) return tree.formula
  const cell = service._currentConfigService.getUnitData()[tree.unitId]?.[tree.subUnitId]?.cellData.getValue(tree.row, tree.column) as { f?: string } | undefined
  return cell?.f ?? ''
}

/** Whether a formula names a circuit-breaker switch (a defined name, not a cell address or function). */
export function readsBreaker(formula: string): boolean {
  // Strings are not names.
  const text = formula.replace(/"[^"]*"/g, '""')
  for (const match of text.matchAll(/(?<![\w.!$])([A-Za-z_\\][\w.]*)(?![\w.]*\s*\()/g)) {
    const name = match[1]
    if (/^[A-Z]{1,3}\d+$/i.test(name) || /^(TRUE|FALSE)$/i.test(name)) continue
    if (BREAKER_NAME.test(name)) return true
  }
  return false
}

/** Adds the statistics to the group's cells already recorded by the engine. */
function annotate(service: Service, group: Tree[], stats: CircularStats): void {
  const pending = service._runtimeService._pendingCircularReferences
  if (!pending) return
  group.forEach((tree, i) => {
    const record = pending.get(key(tree))
    if (!record) return
    const { changes, ...rest } = stats
    pending.set(key(tree), { ...record, ...rest, ...(i === 0 && changes ? { changes } : {}) })
  })
}

function clearReferenceCache(service: Service): void {
  service._runtimeService.getCalculationCache?.()?.references.clear()
}

async function* withStatistics(service: Service, original: Service['_iterateCalculationGroup'], group: Tree[], groupId: string): AsyncGenerator<Step> {
  const changes: number[] = []
  let current = -1
  let largest = 0
  let error: string | undefined
  let calculated = false
  for await (const step of original.call(service, group, groupId)) {
    if (step.preserve) {
      yield step
      continue
    }
    if (step.iteration !== current) {
      if (current >= 0) changes.push(largest)
      current = step.iteration
      largest = 0
    }
    const before = service._getIterationCell(step.tree)
    yield step
    calculated = true
    const after = service._getIterationCell(step.tree)
    const change = changeOf(before, after)
    largest = Number.isNaN(change) || Number.isNaN(largest) ? Number.NaN : Math.max(largest, change)
    if (isError(after.v)) error ??= after.v
    else if (error && typeof after.v === 'number') error = undefined
  }
  if (!calculated) return
  changes.push(largest)
  // An error that cleared in a later iteration is not the group's error.
  const last = group.map((tree) => service._getIterationCell(tree).v).find(isError)
  annotate(service, group, { changes: changes.slice(-HISTORY), lastChange: largest, ...(last ? { error: last } : {}) })
}

async function* brokenLoop(service: Service, original: Service['_iterateCalculationGroup'], group: Tree[], groupId: string): AsyncGenerator<Step> {
  const runtime = service._runtimeService
  const stored = group.map((tree) => {
    const cell = service._currentConfigService.getUnitData()[tree.unitId]?.[tree.subUnitId]?.cellData.getValue(tree.row, tree.column)
    return cell?.v == null ? { v: 0, t: NUMBER } : { v: cell.v, t: cell.t ?? null }
  })
  const sweeps = Math.min(group.length + 1, 50)
  const changes: number[] = []
  let settled = false
  for (let sweep = 0; sweep < sweeps && !settled; sweep++) {
    const before = group.map((tree) => service._getIterationCell(tree))
    for (const tree of group) {
      clearReferenceCache(service)
      yield { tree, preserve: false, iteration: sweep }
    }
    let largest = 0
    settled = group.every((tree, i) => {
      const change = changeOf(before[i], service._getIterationCell(tree))
      largest = Number.isNaN(change) ? Number.NaN : Math.max(largest, change)
      return change === 0
    }) && sweep > 0
    changes.push(largest)
  }
  clearReferenceCache(service)
  if (settled) {
    runtime.recordCircularReferences(group.map((tree) => ({ unitId: tree.unitId, sheetId: tree.subUnitId, row: tree.row, column: tree.column, groupId, iterations: 0 })))
    annotate(service, group, { broken: true, changes, lastChange: 0 })
    return
  }
  // A live loop: put back what the cells held, as the engine does with iteration off.
  group.forEach((tree, i) => {
    const sheets = (runtime._runtimeData ??= {})[tree.unitId] ??= {}
    sheets[tree.subUnitId]?.setValue(tree.row, tree.column, stored[i])
    const cleared = runtime._runtimeClearArrayFormulaCellData?.[tree.unitId]?.[tree.subUnitId]
    if (cleared?.getValue(tree.row, tree.column)) cleared.setValue(tree.row, tree.column, stored[i])
  })
  yield* original.call(service, group, groupId)
}

/** Wraps the engine's loop calculation (see the file comment). Returns false when the engine lacks a member it needs. */
export function installCircularityHook(injector: Injector): boolean {
  const service = injector.get(ICalculateFormulaService) as unknown as Service
  if (service[PATCHED]) return true
  const original = service._iterateCalculationGroup
  if (typeof original !== 'function' || typeof service._getIterationCell !== 'function' || typeof service._getCalculationSettings !== 'function'
    || !service._runtimeService || !(service._runtimeService._pendingCircularReferences instanceof Map)) {
    console.warn('[circularity] This version of the formula engine is not supported; loops calculate as stock.')
    return true
  }
  service[PATCHED] = true
  service._iterateCalculationGroup = function (this: Service, group: Tree[], groupId: string) {
    const iterating = group.some((tree) => this._getCalculationSettings(tree.unitId).iterativeCalculation)
    if (!iterating && group.length <= MAX_BROKEN_GROUP && group.some((tree) => readsBreaker(formulaOf(this, tree)))) return brokenLoop(this, original, group, groupId)
    if (!iterating) return original.call(this, group, groupId)
    return withStatistics(this, original, group, groupId)
  }
  return true
}

/** Installs on the calculating thread, once the formula services exist. */
export function installCircularity(univerAPI: FUniver): void {
  const injector = (univerAPI as unknown as { _injector: Injector })._injector
  let done = false
  const install = () => {
    if (done) return
    try {
      done = installCircularityHook(injector)
    } catch {
      // Not registered yet at this lifecycle stage; a later stage installs it.
    }
  }
  install()
  if (!done) {
    const subscription = univerAPI.addEvent(univerAPI.Event.LifeCycleChanged, () => {
      install()
      if (done) subscription.dispose()
    })
  }
}
