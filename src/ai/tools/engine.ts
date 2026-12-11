/**
 * The formula engine's analysis services as the assistant's tools use them: the
 * reference graph (audit engine), the expression evaluator behind Evaluate Formula,
 * the what-if scratch evaluator, and the finance model check. In the app these run
 * in the formula worker behind Univer's RPC channel; under tests, on the test thread.
 * None of them writes to the workbook.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import type { AuditEngine, EvalScalar, EvalValue } from '../../audit/engine'
import type { GraphCell, GraphRange } from '../../audit/graph'
import { circularCells, type ModelFinding } from '../../audit/model-check'
import { connectAuditEngine } from '../../audit/worker'
import { DEFAULT_ALLOW_LIST } from '../../finance/store'
import type { ScratchEngine } from '../../whatif/scratch'
import { connectScratchEngine } from '../../whatif/worker'
import type { ToolContext } from './read'
import { activeWorkbook, type CellScalar } from './workbook'

export interface Analysis {
  injector: Injector
  unitId: string
  audit: AuditEngine
  scratch: ScratchEngine
}

const engines = new WeakMap<object, { audit: AuditEngine; scratch: ScratchEngine }>()

export function injectorOf(ctx: { univerAPI: FUniver; injector?: Injector }): Injector {
  return ctx.injector ?? (ctx.univerAPI as unknown as { _injector: Injector })._injector
}

/** The analysis services for the active workbook, made once per Univer instance. */
export function analysisOf(ctx: ToolContext): Analysis {
  const injector = injectorOf(ctx)
  let pair = engines.get(injector)
  if (!pair) {
    pair = { audit: connectAuditEngine(injector), scratch: connectScratchEngine(injector) }
    engines.set(injector, pair)
  }
  return { injector, unitId: activeWorkbook(ctx.univerAPI).getId(), ...pair }
}

/** An evaluated scalar as a cell value (errors as their text). */
export function scalarOf(value: EvalScalar): CellScalar {
  return value.type === 'empty' ? null : value.value
}

/** Evaluates expressions (no leading `=`) as if they were in `cell`, without writing anything. */
export async function evaluateIn(ctx: ToolContext, cell: GraphCell, expressions: string[]): Promise<EvalValue[]> {
  const { audit, unitId } = analysisOf(ctx)
  return audit.evaluate({ unitId, cell, expressions })
}

/** Every formula cell of a sheet, from the reference graph. */
export async function formulasOn(ctx: ToolContext, sheetId: string, rowCount: number, columnCount: number): Promise<GraphCell[]> {
  const { audit, unitId } = analysisOf(ctx)
  return audit.formulasIn({ unitId, range: { sheetId, startRow: 0, endRow: rowCount - 1, startColumn: 0, endColumn: columnCount - 1 } })
}

/** Direct precedents of the given formula cells, as `to` reads `from` edges. */
export async function precedentEdges(ctx: ToolContext, cells: GraphCell[], limit = 50_000): Promise<{ edges: Array<{ from: GraphRange; to: GraphCell }>; truncated: boolean }> {
  if (!cells.length) return { edges: [], truncated: false }
  const { audit, unitId } = analysisOf(ctx)
  const result = await audit.trace({ unitId, cells, direction: 'precedents', levels: 1, limit })
  return { edges: result.edges.filter((e) => e.from.kind !== 'spill').map((e) => ({ from: e.from, to: e.to })), truncated: result.truncated }
}

/** Formula cells that read `cell`, every level, nearest first. */
export async function dependentsOf(ctx: ToolContext, cell: GraphCell, limit = 200): Promise<GraphCell[]> {
  const { audit, unitId } = analysisOf(ctx)
  const result = await audit.trace({ unitId, cells: [cell], direction: 'dependents', limit })
  const seen = new Set<string>()
  const out: GraphCell[] = []
  for (const edge of [...result.edges].sort((a, b) => a.level - b.level)) {
    const key = `${edge.to.sheetId}!${edge.to.row},${edge.to.column}`
    if (seen.has(key) || (edge.to.sheetId === cell.sheetId && edge.to.row === cell.row && edge.to.column === cell.column)) continue
    seen.add(key)
    out.push(edge.to)
  }
  return out
}

/** What `targets` would be if `inputs` held the given values, without changing the workbook. */
export async function whatIf(ctx: ToolContext, inputs: Array<{ cell: GraphCell; value: CellScalar }>, targets: GraphCell[]): Promise<CellScalar[] | null> {
  if (!inputs.length || !targets.length) return null
  const { scratch, unitId } = analysisOf(ctx)
  const response = await scratch.run({ unitId, inputs: inputs.map((i) => i.cell), cases: [inputs.map((i) => i.value)], targets })
  return response.values[0] ?? null
}

/** The finance model check over the given sheets (every sheet when omitted). */
export async function runModelCheck(ctx: ToolContext, sheetIds?: string[]): Promise<{ findings: ModelFinding[]; truncated: boolean }> {
  const { audit, unitId, injector } = analysisOf(ctx)
  const result = await audit.modelCheck({ unitId, allow: DEFAULT_ALLOW_LIST, circular: circularCells(injector, unitId), limit: 200, ...(sheetIds?.length ? { sheetIds } : {}) })
  return { findings: result.findings, truncated: result.truncated }
}

/** Cells in circular references after the last calculation. */
export function circularOf(ctx: ToolContext): GraphCell[] {
  const { injector, unitId } = analysisOf(ctx)
  return circularCells(injector, unitId)
}
