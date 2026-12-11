/**
 * Rows a chart leaves out because something outside it filters its data: a slicer
 * connected to the chart (src/dashboard). Kept in memory, per chart, never saved:
 * the slicer's own selection is what is saved, and it is applied again on load.
 * Row numbers are sheet rows of the chart's source sheet.
 */
const excluded = new Map<string, ReadonlySet<number>>()
const listeners = new Set<(chartIds: string[]) => void>()

/** Sets (or with null/empty clears) the rows a chart leaves out, and redraws it. */
export function setChartRowFilter(chartId: string, rows: ReadonlySet<number> | null): void {
  const before = excluded.get(chartId)
  const next = rows && rows.size ? rows : null
  if (!before && !next) return
  if (before && next && before.size === next.size && [...next].every((row) => before.has(row))) return
  if (next) excluded.set(chartId, new Set(next))
  else excluded.delete(chartId)
  for (const listener of [...listeners]) listener([chartId])
}

export function chartRowFilter(chartId: string): ReadonlySet<number> | undefined {
  return excluded.get(chartId)
}

/** A token that changes whenever a chart's filter does (part of its data cache key). */
export function chartRowFilterKey(chartId: string): string {
  const rows = excluded.get(chartId)
  return rows ? [...rows].sort((a, b) => a - b).join(',') : ''
}

export function onChartRowFilters(listener: (chartIds: string[]) => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

/** Drops every filter (a workbook was closed). */
export function clearChartRowFilters(): void {
  const ids = [...excluded.keys()]
  excluded.clear()
  if (ids.length) for (const listener of [...listeners]) listener(ids)
}
