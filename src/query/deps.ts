/**
 * How queries depend on each other and on data connections: which ones to re-run,
 * in which order, and where references go round in a circle. Pure.
 */
import { combineRefs, type Query, referencedQueries, refSource } from './model'

/** Queries that use `id` directly (as their source, or in a merge or append). Tables merged or appended are not queries. */
export function directDependents(queries: readonly Query[], id: string): Query[] {
  return queries.filter((q) => referencedQueries(q).includes(id))
}

/** The connection a query reads, directly or through the queries it uses. */
export function connectionsOf(queries: readonly Query[], query: Query): string[] {
  const byId = new Map(queries.map((q) => [q.id, q]))
  const out = new Set<string>()
  const seen = new Set<string>()
  const visit = (q: Query) => {
    if (seen.has(q.id)) return
    seen.add(q.id)
    if (q.source.kind === 'connection') out.add(q.source.connectionId)
    // A connection's result merged or appended as a table.
    for (const ref of combineRefs(q)) {
      const source = refSource(ref)
      if (source?.kind === 'connection') out.add(source.connectionId)
    }
    for (const id of referencedQueries(q)) {
      const other = byId.get(id)
      if (other) visit(other)
    }
  }
  visit(query)
  return [...out]
}

/** Every circle of references, each as a list of query ids (first repeated at the end). */
export function findCycles(queries: readonly Query[]): string[][] {
  const byId = new Map(queries.map((q) => [q.id, q]))
  const state = new Map<string, 'visiting' | 'done'>()
  const cycles: string[][] = []
  const path: string[] = []
  const visit = (id: string) => {
    const s = state.get(id)
    if (s === 'done') return
    if (s === 'visiting') {
      cycles.push([...path.slice(path.indexOf(id)), id])
      return
    }
    const query = byId.get(id)
    if (!query) return
    state.set(id, 'visiting')
    path.push(id)
    for (const next of referencedQueries(query)) visit(next)
    path.pop()
    state.set(id, 'done')
  }
  for (const q of queries) visit(q.id)
  return cycles
}

/** Ids of the queries that sit on a circle of references. */
export function queriesInCycles(queries: readonly Query[]): Set<string> {
  return new Set(findCycles(queries).flat())
}

/**
 * The queries to run, in an order where every query comes after the ones it uses:
 * `start` plus everything that depends on them (directly or not). Queries on a
 * circle of references (or using one that is) are left out and returned separately.
 */
export function refreshOrder(queries: readonly Query[], start: readonly string[]): { order: string[]; cyclic: string[] } {
  // On a circle, or using a query that is: neither can run.
  const cyclic = queriesInCycles(queries)
  let grew = true
  while (grew) {
    grew = false
    for (const q of queries) {
      if (!cyclic.has(q.id) && referencedQueries(q).some((id) => cyclic.has(id))) {
        cyclic.add(q.id)
        grew = true
      }
    }
  }
  const wanted = new Set<string>()
  const add = (id: string) => {
    if (wanted.has(id)) return
    wanted.add(id)
    for (const q of directDependents(queries, id)) add(q.id)
  }
  start.forEach(add)
  const byId = new Map(queries.map((q) => [q.id, q]))
  const order: string[] = []
  const placed = new Set<string>()
  const place = (id: string) => {
    if (placed.has(id) || cyclic.has(id) || !wanted.has(id)) return
    placed.add(id)
    const query = byId.get(id)
    if (!query) return
    for (const dep of referencedQueries(query)) place(dep)
    order.push(id)
  }
  // Keep the workbook's order where dependencies allow it.
  for (const q of queries) place(q.id)
  return { order, cyclic: [...wanted].filter((id) => cyclic.has(id)) }
}

/** Queries to re-run when these connections were refreshed. */
export function dependentsOfConnections(queries: readonly Query[], connectionIds: readonly string[]): string[] {
  const reads = (q: Query) => [
    ...(q.source.kind === 'connection' ? [q.source.connectionId] : []),
    ...combineRefs(q).map(refSource).flatMap((s) => (s?.kind === 'connection' ? [s.connectionId] : [])),
  ]
  const direct = queries.filter((q) => q.loadOptions?.refreshWithSource !== false && reads(q).some((id) => connectionIds.includes(id))).map((q) => q.id)
  return refreshOrder(queries, direct).order
}
