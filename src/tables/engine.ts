/**
 * The engine's side of structured references, on both threads (no DOM, no UI imports;
 * part of the formula worker bundle through src/functions).
 *
 *  - `positionOf`: the cell the engine is parsing a formula for, which `[@Qty]` and
 *    `[Sales]` written inside a table need (rewrite.ts in this folder uses it).
 *  - `installTableEngine(injector)`: keeps the engine's parsed-formula caches in step
 *    with the table layout, and on the formula worker takes the layout the UI thread
 *    posts (index.ts posts it, then asks for a full recalculation).
 */
import type { Injector } from '@univerjs/presets'
import { AstTreeBuilder, IFormulaCurrentConfigService, IFormulaRuntimeService, ISuperTableService } from '@univerjs/engine-formula'
import { CommandType, ICommandService } from '@univerjs/presets'
import { LAYOUT_MESSAGE, type LayoutSnapshot, onTableLayoutChange, setTableLayout } from './layout'
import { type FormulaPosition, setEngineTableCheck } from './rewrite'

/**
 * The cell the engine is parsing a formula for, read from the arguments of its lexer's
 * `treeBuilder(formula, transformSuffix, unitId, column, row)` (a cell's own parse passes
 * all of them; an evaluation of loose text passes no position).
 */
export function positionOf(injector: Injector, rest: unknown[]): FormulaPosition {
  type Config = { getExecuteUnitId(): string | null | undefined; getExecuteSubUnitId(): string | null | undefined }
  let config: Config | null = null
  try {
    config = injector.get(IFormulaCurrentConfigService) as unknown as Config
  } catch {
    // Not registered yet.
  }
  const unitId = (typeof rest[1] === 'string' ? rest[1] : undefined) ?? config?.getExecuteUnitId() ?? undefined
  const sheetId = config?.getExecuteSubUnitId() ?? undefined
  const hasPosition = rest.length >= 4 && typeof rest[2] === 'number' && typeof rest[3] === 'number'
  if (hasPosition) return { unitId, sheetId, column: rest[2] as number, row: rest[3] as number }
  // Loose text evaluated "in" a cell (Evaluate Formula, src/audit/engine.ts, sets the runtime's current cell first),
  // the same cell ROW() would answer for.
  try {
    const runtime = injector.get(IFormulaRuntimeService) as unknown as { currentRow?: number; currentColumn?: number; currentSubUnitId?: string; currentUnitId?: string }
    if (runtime.currentSubUnitId && typeof runtime.currentRow === 'number' && typeof runtime.currentColumn === 'number' && (!unitId || runtime.currentUnitId === unitId)) {
      return { unitId: unitId ?? runtime.currentUnitId, sheetId: runtime.currentSubUnitId, row: runtime.currentRow, column: runtime.currentColumn }
    }
  } catch {
    // Not registered yet.
  }
  return { unitId, sheetId }
}

/** Run on the worker when a new layout arrives, so the reference graph (src/audit) rebuilds what tables mean. */
export const LAYOUT_CHANGED_MUTATION = 'tables.mutation.layout-changed'

const INSTALLED = Symbol.for('spreadsheet-app.tables.engine')

/** Clears the engine's parsed formulas when the layout changes; on the worker, also takes the layout from the UI thread. */
export function installTableEngine(injector: Injector): void {
  const holder = injector as unknown as { [INSTALLED]?: true }
  if (holder[INSTALLED]) return
  Object.defineProperty(holder, INSTALLED, { value: true })
  const clear = () => {
    try {
      const builder = injector.get(AstTreeBuilder) as unknown as { cacheService?: { clearCompiled?: () => void; _asts?: { clear(): void } } }
      if (builder.cacheService?.clearCompiled) builder.cacheService.clearCompiled()
      else builder.cacheService?._asts?.clear()
    } catch {
      // Not started yet: nothing is cached either.
    }
  }
  onTableLayoutChange(clear)
  // A table registered with the engine directly (not through Univer's table plugin) keeps the engine's own handling.
  setEngineTableCheck((unitId, name) => {
    try {
      return !!unitId && injector.get(ISuperTableService).hasTable(unitId, name)
    } catch {
      return false
    }
  })

  const scope = globalThis as unknown as { addEventListener?: (type: 'message', listener: (event: MessageEvent) => void) => void; document?: unknown }
  if (scope.document || typeof scope.addEventListener !== 'function') return
  let registered = false
  scope.addEventListener('message', (event) => {
    const data = event.data as { type?: unknown; layout?: LayoutSnapshot } | null
    if (data?.type !== LAYOUT_MESSAGE || !data.layout) return
    if (!setTableLayout(data.layout)) return
    try {
      const commands = injector.get(ICommandService)
      if (!registered) {
        commands.registerCommand({ id: LAYOUT_CHANGED_MUTATION, type: CommandType.MUTATION, handler: () => true })
        registered = true
      }
      commands.syncExecuteCommand(LAYOUT_CHANGED_MUTATION, {}, { onlyLocal: true })
    } catch {
      // Not started yet.
    }
  })
}

/** UI side: posts the layout to the formula worker. */
export function postTableLayout(worker: Worker, layout: LayoutSnapshot): void {
  worker.postMessage({ type: LAYOUT_MESSAGE, layout })
}
