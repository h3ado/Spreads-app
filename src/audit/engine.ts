/**
 * The half of formula auditing that lives next to the formula engine: it reads
 * what every formula refers to into a ReferenceGraph, answers trace queries
 * from it, and evaluates sub-expressions for Evaluate Formula.
 *
 * It runs on whichever thread calculates formulas (the formula worker in the
 * app, the test thread under Vitest), so no DOM or UI imports here.
 *
 * Where the graph comes from. Nothing here reads formula text. For each
 * formula cell the engine's own machinery is asked, exactly as the engine asks
 * it before a calculation:
 *  - the syntax tree (`_getTreeNode`: lexer, then parser, with defined names
 *    and table references already substituted and LET/LAMBDA parameters known);
 *  - the ranges that tree refers to (`_getRangeListByNode`), which resolves
 *    relative, absolute and mixed references, whole rows and columns clipped to
 *    the sheet, other sheets, and shared (filled) formulas at their offset;
 *  - for address functions (OFFSET, INDIRECT, INDEX…: the nodes the engine
 *    itself flags), the range each one evaluates to with the values of the last
 *    calculation (`_getRangeListByFunctionRefNode`).
 * Spill ranges come from the engine's array-formula data.
 *
 * Why not the engine's ready-made list (`getAllDependencyJson`)? It gives the
 * same static ranges, but it re-registers every formula in the engine's
 * dependency index as a side effect, which in Univer 1.6.3 costs about 7 s per
 * 50,000 formulas (each insert first searches the index for the old entry).
 * The pass here only reads: about 1 s for 50,000 formulas the first time.
 *
 * Staying current. Any mutation or completed recalculation marks the index
 * stale and the next query rebuilds it. A rebuild re-resolves only formulas
 * whose text changed (the resolved ranges of the others are kept), plus every
 * formula with a dynamic reference, since those follow values. Anything that
 * can change what unchanged text means (names, tables, sheets, inserted rows)
 * drops the kept ranges.
 *
 * This reaches into engine members the type definitions mark protected, like
 * src/whatif/scratch.ts; `@univerjs/engine-formula` is pinned for that reason
 * and `createAuditEngine` checks for every member it uses.
 */
import type { Injector, IUnitRange } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import {
  FormulaDataModel,
  ICalculateFormulaService,
  IFormulaCurrentConfigService,
  IFormulaDependencyGenerator,
  IFormulaRuntimeService,
} from '@univerjs/engine-formula'
import { type FormulaEntry, type GraphCell, type GraphRange, ReferenceGraph, type SpillEntry, type TraceResult } from './graph'
import { circularCells, type ModelCheckRequest, type ModelCheckResult, readModelSheets, runModelCheck } from './model-check'
import { runIntegrity } from '../finance/integrity/engine'
import type { IntegrityCheckRequest, IntegrityResult } from '../finance/integrity/types'
import { readIntegrityView } from '../finance/integrity/view'
import { buildModelMap, type ModelMap, type ModelMapOptions } from './map/model'
import { readMapSheets, traceSource } from './map/read'
import { buildTraceTree, type TraceOptions, type TraceTree } from './map/trace-tree'

export interface TraceRequest {
  unitId: string
  cells: GraphCell[]
  direction: 'precedents' | 'dependents'
  /** How many levels to walk; omit for all of them. */
  levels?: number
  /** Stop after this many arrows. */
  limit?: number
}

export interface GraphStats {
  formulas: number
  /** Ranges indexed, static and dynamic. */
  ranges: number
  spills: number
  /** Time the last build took, and how many formulas it had to resolve again. */
  buildMs: number
  resolved: number
  /** How many times the index has been built. */
  builds: number
}

export type EvalScalar =
  | { type: 'number'; value: number }
  | { type: 'string'; value: string }
  | { type: 'boolean'; value: boolean }
  | { type: 'error'; value: string }
  | { type: 'empty'; value: null }

export type EvalValue =
  | EvalScalar
  /** `items` is row by row and holds at most the first `ARRAY_ITEMS` values. */
  | { type: 'array'; rows: number; columns: number; items: EvalScalar[] }
  | { type: 'lambda' }

/** How many array items are sent back; the dialog shows 20 and a count. */
export const ARRAY_ITEMS = 21

export interface EvaluateRequest {
  unitId: string
  /** The cell the expressions are evaluated "in": relative names, ROW(), implicit intersection. */
  cell: GraphCell
  /** Expression texts without a leading `=`. */
  expressions: string[]
}

/** Plain data in and out, so the same interface works across the worker's RPC channel. */
export interface AuditEngine {
  trace(request: TraceRequest): Promise<TraceResult>
  /** Formula cells inside a range, in reading order. */
  formulasIn(request: { unitId: string; range: GraphRange }): Promise<GraphCell[]>
  /** Builds the index if it is stale and reports its size. */
  stats(request: { unitId: string }): Promise<GraphStats>
  evaluate(request: EvaluateRequest): Promise<EvalValue[]>
  /** The finance model check over every formula in the graph (model-check.ts). */
  modelCheck(request: ModelCheckRequest): Promise<ModelCheckResult>
  /** The finance model integrity checks (src/finance/integrity) over the workbook as the worker holds it. */
  integrityCheck(request: IntegrityCheckRequest): Promise<IntegrityResult>
  /** Blocks of inputs, calculations and outputs and the dependencies between them (map/model.ts). */
  modelMap(request: { unitId: string } & ModelMapOptions): Promise<ModelMap>
  /** Everything that feeds a cell, as a tree (map/trace-tree.ts). Values are filled in by the caller. */
  traceTree(request: { unitId: string; cell: GraphCell } & TraceOptions): Promise<TraceTree>
}

interface AstNodeLike {
  resetCalculationState?(): void
}

interface GeneratorInternals {
  _getTreeNode(tree: { unitId: string; subUnitId: string; formula: string; row: number; column: number }): AstNodeLike
  _getRangeListByNode(nodeData: { node: AstNodeLike; refOffsetX: number; refOffsetY: number }): Promise<IUnitRange[]>
  _getAddressFunctionNodeList(node: AstNodeLike): AstNodeLike[]
  _getRangeListByFunctionRefNode(nodes: AstNodeLike[], refOffsetX: number, refOffsetY: number): Promise<IUnitRange[]>
}

interface CalculateInternals {
  _executionQueue: { run<T>(task: () => Promise<T>): Promise<T> }
  calculate(formula: string, transformSuffix?: boolean, unitId?: string): Promise<unknown>
}

interface ConfigInternals {
  loadDataLite(): void
  getSheetRowColumnCount(unitId: string, sheetId: string): { rowCount: number; columnCount: number }
}

interface RuntimeInternals {
  reset(): void
  setCurrent(row: number, column: number, rowCount: number, columnCount: number, sheetId: string, unitId: string): void
  releaseCalculationCache?(): void
  clearInvertedIndexCache?(): void
}

interface ValueLike {
  isReferenceObject?(): boolean
  toArrayValueObject?(): ValueLike
  isArray(): boolean
  isError(): boolean
  isNull(): boolean
  isBoolean(): boolean
  isNumber(): boolean
  isString(): boolean
  isLambda?(): boolean
  getValue(): unknown
  getRowCount(): number
  getColumnCount(): number
  getArrayValue(): Array<Array<ValueLike | null | undefined>>
}

interface FormulaItem {
  f?: string
  si?: string
  x?: number
  y?: number
}

type SheetFormulas = Record<number, Record<number, FormulaItem | null | undefined> | undefined>
type AllFormulas = Record<string, Record<string, SheetFormulas | undefined> | undefined>

/** What was resolved for one cell last time, and from which text. */
interface Resolved {
  formula: string
  x: number
  y: number
  ranges: GraphRange[]
  /** The formula has address functions, so it must be looked at again whenever values change. */
  dynamic: boolean
}

/** Mutations that never change what a formula refers to: calculation progress and results arriving. */
const IRRELEVANT = /^formula\.mutation\.(set-formula-calculation|set-array-formula-data|set-formula-string|set-.*dependency|set-query)/
/**
 * Mutations that can change what unchanged formula text refers to: rows, columns and sheets
 * coming, going or moving (whole-column references are clipped to the sheet), names and tables.
 */
const STRUCTURAL = /insert-(row|col|sheet)|remove-(row|col|sheet)|move-(rows|columns|range)|set-worksheet-(name|order|row-count|column-count)|copy-worksheet|defined-name|super-table|table/

const toGraphRange = ({ sheetId, range }: IUnitRange): GraphRange => ({
  sheetId,
  startRow: range.startRow,
  endRow: range.endRow,
  startColumn: range.startColumn,
  endColumn: range.endColumn,
})

function scalar(value: ValueLike | null | undefined): EvalScalar {
  if (!value || value.isNull()) return { type: 'empty', value: null }
  const raw = value.getValue()
  if (value.isError()) return { type: 'error', value: String(raw) }
  if (value.isBoolean()) return { type: 'boolean', value: raw === true || raw === 1 }
  if (value.isNumber()) return { type: 'number', value: Number(raw) }
  return { type: 'string', value: String(raw ?? '') }
}

function plainValue(result: unknown): EvalValue {
  let value = result as ValueLike | null | undefined
  if (!value) return { type: 'error', value: '#VALUE!' }
  if (value.isReferenceObject?.()) value = value.toArrayValueObject!()
  if (value.isLambda?.()) return { type: 'lambda' }
  if (!value.isArray()) return scalar(value)
  const rows = value.getRowCount()
  const columns = value.getColumnCount()
  const grid = value.getArrayValue()
  // A one-cell array is that cell: {5} and a single-cell reference both read as a value.
  if (rows === 1 && columns === 1) return scalar(grid[0]?.[0])
  const items: EvalScalar[] = []
  for (let r = 0; r < rows && items.length < ARRAY_ITEMS; r++) {
    for (let c = 0; c < columns && items.length < ARRAY_ITEMS; c++) items.push(scalar(grid[r]?.[c]))
  }
  return { type: 'array', rows, columns, items }
}

export function createAuditEngine(injector: Injector): AuditEngine {
  const service = injector.get(ICalculateFormulaService) as unknown as CalculateInternals
  const generator = injector.get(IFormulaDependencyGenerator) as unknown as GeneratorInternals
  const config = injector.get(IFormulaCurrentConfigService) as unknown as ConfigInternals
  const runtime = injector.get(IFormulaRuntimeService) as unknown as RuntimeInternals
  const model = injector.get(FormulaDataModel)

  if (typeof service._executionQueue?.run !== 'function' || typeof service.calculate !== 'function'
    || typeof generator._getTreeNode !== 'function' || typeof generator._getRangeListByNode !== 'function'
    || typeof generator._getAddressFunctionNodeList !== 'function' || typeof generator._getRangeListByFunctionRefNode !== 'function'
    || typeof config.loadDataLite !== 'function' || typeof runtime.setCurrent !== 'function') {
    throw new Error('Formula auditing does not support this version of the formula engine.')
  }

  const graphs = new Map<string, { graph: ReferenceGraph; stats: GraphStats }>()
  /** Kept between builds, by `unit|sheet|row|column`. */
  let kept = new Map<string, Resolved>()
  let builds = 0
  /** Bumped by anything that can change what formulas read; a graph built under an older number is stale. */
  let generation = 0
  /** Bumped by anything that can change what unchanged formula text refers to. */
  let structure = 0
  let builtAt = -1
  injector.get(ICalculateFormulaService).executionCompleteListener$.subscribe(() => {
    generation++
  })
  injector.get(ICommandService).onCommandExecuted((command) => {
    if (!command.id.includes('.mutation.') || IRRELEVANT.test(command.id)) return
    generation++
    // A cell edit changes the text of the cells it touches, which the next build sees for itself.
    // Names, tables, sheets, rows and columns can change what the same text means.
    if (STRUCTURAL.test(command.id)) {
      structure++
      kept.clear()
    }
  })

  /** Reads what every formula refers to, inside the engine's calculation queue so it never interleaves with a run. */
  const build = () => service._executionQueue.run(async () => {
    if (builtAt === generation) return
    const started = performance.now()
    const stamp = generation
    const shape = structure
    const next = new Map<string, Resolved>()
    const byUnit = new Map<string, FormulaEntry[]>()
    let resolvedCount = 0
    try {
      config.loadDataLite()
      const all = model.getFormulaData() as unknown as AllFormulas
      for (const [unitId, sheets] of Object.entries(all)) {
        const entries: FormulaEntry[] = []
        byUnit.set(unitId, entries)
        for (const [sheetId, rows] of Object.entries(sheets ?? {})) {
          if (!rows) continue
          const size = config.getSheetRowColumnCount(unitId, sheetId)
          // A filled formula is stored once, at the cell that carries both the text and the shared id.
          const shared = new Map<string, string>()
          for (const columns of Object.values(rows)) {
            for (const item of Object.values(columns ?? {})) {
              if (item?.f && item.si != null && !item.x && !item.y) shared.set(item.si, item.f)
            }
          }
          for (const [rowKey, columns] of Object.entries(rows)) {
            const row = Number(rowKey)
            for (const [columnKey, item] of Object.entries(columns ?? {})) {
              if (!item) continue
              const column = Number(columnKey)
              const own = !!item.f && (item.si == null || (!item.x && !item.y))
              const formula = own ? item.f! : (item.si != null ? shared.get(item.si) : undefined) ?? item.f
              if (!formula) continue
              const x = own ? 0 : item.x ?? 0
              const y = own ? 0 : item.y ?? 0
              const key = `${unitId}|${sheetId}|${row}|${column}`
              let resolved = kept.get(key)
              if (resolved && (resolved.formula !== formula || resolved.x !== x || resolved.y !== y)) resolved = undefined
              const entry: FormulaEntry = { sheetId, row, column, ranges: resolved?.ranges ?? [] }
              if (!resolved || resolved.dynamic) {
                resolvedCount++
                runtime.setCurrent(row, column, size.rowCount, size.columnCount, sheetId, unitId)
                const node = generator._getTreeNode({ unitId, subUnitId: sheetId, formula, row, column })
                if (!resolved) {
                  const ranges = await generator._getRangeListByNode({ node, refOffsetX: x, refOffsetY: y })
                  // Ranges in another workbook cannot be drawn or followed.
                  entry.ranges = ranges.filter((range) => range.unitId === unitId).map(toGraphRange)
                }
                const addressNodes = generator._getAddressFunctionNodeList(node)
                if (addressNodes.length) {
                  const targets = (await generator._getRangeListByFunctionRefNode(addressNodes, x, y)).filter((range) => range.unitId === unitId)
                  if (targets.length) entry.dynamic = targets.map(toGraphRange)
                  else entry.untraced = true
                  // Evaluating them left values on the tree, which the engine shares with its own runs.
                  node.resetCalculationState?.()
                }
                resolved = { formula, x, y, ranges: entry.ranges, dynamic: addressNodes.length > 0 }
              }
              next.set(key, resolved)
              entries.push(entry)
            }
          }
        }
      }
      const spillRanges = model.getArrayFormulaRange() as Record<string, Record<string, Record<number, Record<number, GraphRange>>> | undefined>
      graphs.clear()
      builds++
      for (const unitId of new Set([...byUnit.keys(), ...Object.keys(spillRanges)])) {
        const entries = byUnit.get(unitId) ?? []
        const spills: SpillEntry[] = []
        for (const [sheetId, rows] of Object.entries(spillRanges[unitId] ?? {})) {
          for (const [row, columns] of Object.entries(rows ?? {})) {
            for (const [column, range] of Object.entries(columns ?? {})) {
              if (range) spills.push({ sheetId, row: Number(row), column: Number(column), range: { ...range, sheetId } })
            }
          }
        }
        graphs.set(unitId, {
          graph: new ReferenceGraph(entries, spills),
          stats: {
            formulas: entries.length,
            ranges: entries.reduce((sum, entry) => sum + entry.ranges.length + (entry.dynamic?.length ?? 0), 0),
            spills: spills.length,
            buildMs: 0,
            resolved: resolvedCount,
            builds,
          },
        })
      }
      // Not if something structural happened while this pass was awaiting: its ranges may already be out of date.
      if (shape === structure) kept = next
      builtAt = stamp
    } finally {
      runtime.clearInvertedIndexCache?.()
      runtime.reset()
      runtime.releaseCalculationCache?.()
      const elapsed = performance.now() - started
      for (const entry of graphs.values()) entry.stats.buildMs = elapsed
    }
  })

  const graphOf = async (unitId: string) => {
    // A mutation can land while a build awaits; go round again until one build covers the current state.
    for (let tries = 0; builtAt !== generation && tries < 3; tries++) await build()
    return graphs.get(unitId) ?? { graph: new ReferenceGraph([]), stats: { formulas: 0, ranges: 0, spills: 0, buildMs: 0, resolved: 0, builds } }
  }

  return {
    async trace({ unitId, cells, direction, levels, limit }) {
      const { graph } = await graphOf(unitId)
      return direction === 'precedents' ? graph.tracePrecedents(cells, levels, limit) : graph.traceDependents(cells, levels, limit)
    },
    async formulasIn({ unitId, range }) {
      return (await graphOf(unitId)).graph.formulasIn(range)
    },
    async stats({ unitId }) {
      return { ...(await graphOf(unitId)).stats }
    },
    async modelCheck(request) {
      const { graph } = await graphOf(request.unitId)
      const started = performance.now()
      const sheets = readModelSheets(injector, request.unitId, graph.entries, request.sheetIds)
      const { findings, truncated } = runModelCheck(sheets, request.circular ?? circularCells(injector, request.unitId), request)
      return { findings, truncated, formulas: sheets.reduce((n, sheet) => n + sheet.formulas.length, 0), ms: performance.now() - started }
    },
    async integrityCheck(request) {
      const started = performance.now()
      const view = readIntegrityView(injector, request.unitId, { maxFormulas: request.maxFormulas, sheetIds: request.sheetIds })
      if (!view) return { findings: [], ignored: 0, counts: { error: 0, warning: 0, info: 0 }, formulas: 0, truncated: false, ms: 0 }
      const workbook = { ...view, circular: request.circular ?? view.circular, iterative: request.iterative ?? view.iterative }
      const result = runIntegrity(workbook, request.settings, { includeIgnored: request.includeIgnored, rules: request.rules })
      return { ...result, ms: performance.now() - started }
    },
    async modelMap({ unitId, ...options }) {
      const started = performance.now()
      const { graph, stats } = await graphOf(unitId)
      const graphMs = performance.now() - started
      const map = buildModelMap(graph, readMapSheets(injector, unitId), options)
      map.stats.ms.graph = Math.round(graphMs * 10) / 10
      map.stats.ms.graphBuild = Math.round(stats.buildMs * 10) / 10
      map.stats.ms.total = Math.round((performance.now() - started) * 10) / 10
      return map
    },
    async traceTree({ unitId, cell, ...options }) {
      const { graph } = await graphOf(unitId)
      return buildTraceTree(traceSource(injector, unitId, graph), cell, options)
    },
    evaluate: ({ unitId, cell, expressions }) => service._executionQueue.run(async () => {
      try {
        config.loadDataLite()
        runtime.reset()
        const size = config.getSheetRowColumnCount(unitId, cell.sheetId)
        const results: EvalValue[] = []
        for (const expression of expressions) {
          // Set before each one: evaluating a formula can move the engine's "current cell".
          runtime.setCurrent(cell.row, cell.column, size.rowCount, size.columnCount, cell.sheetId, unitId)
          try {
            results.push(plainValue(await service.calculate(`=${expression}`, true, unitId)))
          } catch {
            results.push({ type: 'error', value: '#VALUE!' })
          }
        }
        return results
      } finally {
        runtime.clearInvertedIndexCache?.()
        runtime.reset()
        runtime.releaseCalculationCache?.()
      }
    }),
  }
}
