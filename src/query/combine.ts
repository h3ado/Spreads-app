/**
 * Merge and append in the running app: what a query can be combined with, the columns of a
 * query or table, what a merge matched, and Merge as New / Append as New. Loaded with the Query
 * Editor (not at start-up); the controller keeps only what compiling needs (`refName`).
 */
import type { Column } from '../data/model'
import type { CompiledQuery, MergeReport } from './compile'
import { messageOf, type QueryController } from './controller'
import { tableManager } from '../connections/sheet'
import { type CombineRef, newQueryId, type Query, type QuerySource, refSource, sourceRef } from './model'

export type CombineGroup = 'Queries' | 'Data tables' | 'Tables' | 'Connections'

/** What a query can be merged with or appended: other queries, then data tables, sheet tables and connections. */
export async function combineTargets(controller: QueryController, excludeId?: string): Promise<Array<{ ref: CombineRef; name: string; group: CombineGroup }>> {
  const unitId = controller.activeUnitId()
  if (!unitId) return []
  const out: Array<{ ref: CombineRef; name: string; group: CombineGroup }> = []
  for (const q of controller.list()) if (q.id !== excludeId) out.push({ ref: q.id, name: q.name, group: 'Queries' })
  for (const t of await controller.dataTables().catch(() => [])) out.push({ ref: sourceRef({ kind: 'data-table', tableId: t.id }), name: t.name, group: 'Data tables' })
  const manager = tableManager(controller.engine.univer.__getInjector())
  for (const sheet of controller.workbook(unitId)?.getSheets() ?? []) {
    for (const table of manager?.getTablesBySubunitId(unitId, sheet.getSheetId()) ?? []) {
      out.push({ ref: sourceRef({ kind: 'sheet-table', tableId: table.getId() }), name: table.getDisplayName(), group: 'Tables' })
    }
  }
  for (const c of controller.connections()) out.push({ ref: sourceRef({ kind: 'connection', connectionId: c.id }), name: c.name, group: 'Connections' })
  return out
}

/** Columns of what a merge or append reads (a query's result, or a table's columns); empty when it cannot be read. */
export async function refColumns(controller: QueryController, ref: CombineRef): Promise<Column[]> {
  const source = refSource(ref)
  const query = source ? { id: ref, name: controller.refName(ref), source, steps: [], destination: { kind: 'none' as const } } : controller.get(ref)
  if (!query) return []
  try {
    const compiled = await controller.compile(query)
    return (source ? compiled.sourceColumns : compiled.columns) ?? []
  } catch {
    return []
  }
}

/** What the merge step at `at` matched (row counts, approximate pairs of a fuzzy merge), or why it cannot say. */
export async function mergeReport(controller: QueryController, compiled: CompiledQuery, at: number): Promise<MergeReport | string> {
  const unitId = controller.activeUnitId()
  const statements = compiled.mergeReport(at)
  if (!unitId) return 'No workbook is open.'
  if (!statements) return compiled.steps[at]?.error ?? compiled.error ?? 'The merge cannot run yet.'
  try {
    const backend = controller.options.backend
    const stats = (await backend.query(unitId, statements.stats)).rows[0] ?? []
    const fuzzy = statements.fuzzy ? (await backend.query(unitId, statements.fuzzy)).rows : null
    return {
      leftRows: Number(stats[0] ?? 0),
      leftMatched: Number(stats[1] ?? 0),
      rightRows: Number(stats[2] ?? 0),
      rightMatched: Number(stats[3] ?? 0),
      fuzzy: fuzzy ? { pairs: fuzzy.map((r) => ({ left: String(r[0] ?? ''), right: String(r[1] ?? ''), score: Number(r[2]) })), total: Number(fuzzy[0]?.[3] ?? 0) } : null,
    }
  } catch (error) {
    return messageOf(error)
  }
}

/**
 * Merge as New / Append as New: a new query that starts from `first` (a query or a table) and
 * opens in the editor with the merge or append form, so no existing query changes. Nothing is
 * saved until the editor saves it.
 */
export function combineAsNew(controller: QueryController, kind: 'merge' | 'append', first: CombineRef): Query | null {
  const source: QuerySource | null = refSource(first) ?? (controller.get(first) ? { kind: 'query', queryId: first } : null)
  if (!source) return null
  const taken = controller.list().map((q) => q.name.toLowerCase())
  const base = kind === 'merge' ? 'Merge' : 'Append'
  let name = `${base}1`
  for (let n = 2; taken.includes(name.toLowerCase()); n++) name = `${base}${n}`
  const draft: Query = { id: newQueryId(), name, source, steps: [], destination: { kind: 'none' } }
  controller.options.openEditor?.(draft, true, kind)
  return draft
}
