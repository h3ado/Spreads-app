/**
 * Pivots follow their data: when a data table gets new rows (a query or connection
 * refresh, a re-import, edited cells of a range table) or the model changes, the
 * pivots that read it are redrawn once, after a short pause. Pure apart from timers.
 */
import type { PivotDef } from '../pivot/model'
import { reachable } from './relationships'
import type { ModelTable, Relationship } from './types'

/** Pause after a change before pivots redraw, so a burst of changes costs one redraw. */
export const AUTO_REFRESH_DELAY_MS = 300

/** Whether a pivot redraws by itself (the per-pivot "Refresh on change" switch, on unless turned off). */
export function refreshesOnChange(def: Pick<PivotDef, 'refreshOnChange'>): boolean {
  return def.refreshOnChange !== false
}

/**
 * Pivots that read a table: those over it, and those over a table that reaches it
 * through active relationships (they may show its fields).
 */
export function dependentPivots(pivots: readonly PivotDef[], tableId: string, tables: readonly ModelTable[], relationships: readonly Relationship[]): PivotDef[] {
  const reach = new Map<string, boolean>()
  return pivots.filter((pivot) => {
    if (pivot.source.kind !== 'table') return false
    const base = pivot.source.tableId
    if (base === tableId) return true
    if (!reach.has(base)) reach.set(base, reachable(base, tables, relationships).has(tableId))
    return reach.get(base)!
  })
}

/** Runs `run(id)` once per id after `delay` ms of quiet for that id. */
export class RefreshScheduler {
  private readonly timers = new Map<string, ReturnType<typeof setTimeout>>()

  constructor(private readonly run: (id: string) => void, private readonly delay = AUTO_REFRESH_DELAY_MS) {}

  schedule(ids: Iterable<string>): void {
    for (const id of ids) {
      const pending = this.timers.get(id)
      if (pending) clearTimeout(pending)
      this.timers.set(id, setTimeout(() => {
        this.timers.delete(id)
        this.run(id)
      }, this.delay))
    }
  }

  pending(): string[] {
    return [...this.timers.keys()]
  }

  dispose(): void {
    this.timers.forEach((timer) => clearTimeout(timer))
    this.timers.clear()
  }
}
