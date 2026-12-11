/**
 * Relationships between data tables: checking a new one, finding how a pivot's base
 * (fact) table reaches the other tables, and suggesting relationships. Pure.
 *
 * Filters flow from the "one" side of a relationship to the "many" side, so a pivot
 * over a fact table can use the fields of every table it reaches by following active
 * relationships from their "many" end (`fromTable`) to their "one" end (`toTable`):
 * Sales -> Products -> Categories. Each such step is a LEFT JOIN, which keeps every
 * fact row exactly once as long as the "one" side is unique.
 */
import type { Column, ColumnKind } from '../model'
import type { ModelTable, Relationship } from './types'

export interface RelationshipCheck {
  /** Reasons the relationship cannot be created. */
  errors: string[]
  /** Things the user should know but that do not stop it. */
  warnings: string[]
  /** The relationship must be created inactive (another active path joins the same tables). */
  inactive: boolean
}

/** Kinds that can be compared as join keys. Integers and decimals are both numbers. */
function keyFamily(kind: ColumnKind): string {
  return kind === 'datetime' ? 'date' : kind
}

export function typesMatch(a: Column, b: Column): boolean {
  if (a.kind === 'other' || b.kind === 'other') return a.type.toUpperCase() === b.type.toUpperCase()
  return keyFamily(a.kind) === keyFamily(b.kind)
}

const describe = (tables: readonly ModelTable[], id: string, column: string) => `${tables.find((t) => t.id === id)?.name ?? '?'}[${column}]`

/**
 * Checks a relationship against the tables and the relationships that already exist
 * (`existing` should not contain the one being edited).
 */
export function checkRelationship(rel: Omit<Relationship, 'id'>, tables: readonly ModelTable[], existing: readonly Relationship[]): RelationshipCheck {
  const errors: string[] = []
  const warnings: string[] = []
  const from = tables.find((table) => table.id === rel.fromTable)
  const to = tables.find((table) => table.id === rel.toTable)
  if (!from) errors.push('Choose the table on the "many" side.')
  if (!to) errors.push('Choose the related (lookup) table.')
  if (!from || !to) return { errors, warnings, inactive: false }
  if (from.id === to.id) errors.push('A table cannot be related to itself.')
  const fromColumn = from.columns.find((column) => column.name === rel.fromColumn)
  const toColumn = to.columns.find((column) => column.name === rel.toColumn)
  if (!fromColumn) errors.push(`"${from.name}" has no column "${rel.fromColumn}".`)
  if (!toColumn) errors.push(`"${to.name}" has no column "${rel.toColumn}".`)
  if (fromColumn && toColumn && !typesMatch(fromColumn, toColumn)) {
    errors.push(`${from.name}[${fromColumn.name}] is ${fromColumn.type} but ${to.name}[${toColumn.name}] is ${toColumn.type}; related columns must hold the same kind of value.`)
  }
  const same = existing.find((other) => other.fromTable === rel.fromTable && other.fromColumn === rel.fromColumn && other.toTable === rel.toTable && other.toColumn === rel.toColumn)
  if (same) errors.push(`${describe(tables, rel.fromTable, rel.fromColumn)} is already related to ${describe(tables, rel.toTable, rel.toColumn)}.`)
  const reverse = existing.find((other) => other.fromTable === rel.toTable && other.toTable === rel.fromTable && other.active)
  if (reverse && rel.active) errors.push(`${to.name} already refers to ${from.name}; relationships cannot go round in a circle. Make one of them inactive.`)
  let inactive = false
  if (rel.active && errors.length === 0) {
    // A second active route between the same tables would make "which rows match?" ambiguous.
    const routes = new Set(pathsBetween(rel.fromTable, rel.toTable, existing).map((path) => path.map((step) => step.id).join('>')))
    if (routes.size > 0) {
      inactive = true
      warnings.push(`${from.name} already reaches ${to.name} through another active relationship, so this one is created inactive. Activate it (and deactivate the other) to use it in pivots.`)
    } else {
      // A new route elsewhere: some other table may now reach a table in two ways.
      const withNew = [...existing, { ...rel, id: '__new__' }]
      for (const start of tables) {
        const before = reachable(start.id, tables, existing)
        for (const [tableId, reach] of reachable(start.id, tables, withNew)) {
          if (!reach.ambiguous || before.get(tableId)?.ambiguous) continue
          const target = tables.find((table) => table.id === tableId)?.name ?? '?'
          warnings.push(`With this relationship, ${start.name} reaches ${target} in more than one way, so pivots over ${start.name} cannot use ${target}'s fields until one of those relationships is made inactive.`)
        }
      }
    }
  }
  return { errors, warnings, inactive }
}

/** The warning for a "one" side column with repeated values, or null when it is unique. */
export function uniquenessWarning(tableName: string, column: string, duplicates: number): string | null {
  if (duplicates <= 0) return null
  return `${tableName}[${column}] is not unique (${duplicates.toLocaleString('en-US')} repeated value${duplicates === 1 ? '' : 's'}). A lookup table should have one row per key; otherwise rows that match several lookup rows are counted more than once.`
}

/** Simple paths (no table twice) from one table to another along active relationships, "many" to "one". */
export function pathsBetween(fromId: string, toId: string, relationships: readonly Relationship[], maxDepth = 8): Relationship[][] {
  const out: Relationship[][] = []
  const walk = (at: string, seen: Set<string>, path: Relationship[]) => {
    if (path.length > maxDepth || out.length > 50) return
    for (const rel of relationships) {
      if (!rel.active || rel.fromTable !== at || seen.has(rel.toTable)) continue
      const next = [...path, rel]
      if (rel.toTable === toId) out.push(next)
      else walk(rel.toTable, new Set([...seen, rel.toTable]), next)
    }
  }
  walk(fromId, new Set([fromId]), [])
  return out
}

export interface Reach {
  tableId: string
  /** The single path from the base table, when there is exactly one. */
  path: Relationship[] | null
  /** Set when the table is reached in more than one way. */
  ambiguous: string | null
}

/** Every table reachable from `baseId` through active relationships, with its path (or why it is ambiguous). */
export function reachable(baseId: string, tables: readonly ModelTable[], relationships: readonly Relationship[]): Map<string, Reach> {
  const out = new Map<string, Reach>()
  const nameOf = (id: string) => tables.find((table) => table.id === id)?.name ?? '?'
  for (const table of tables) {
    if (table.id === baseId) continue
    const paths = pathsBetween(baseId, table.id, relationships)
    if (paths.length === 0) continue
    if (paths.length === 1) {
      out.set(table.id, { tableId: table.id, path: paths[0], ambiguous: null })
      continue
    }
    const routes = paths.slice(0, 3).map((path) => [nameOf(baseId), ...path.map((step) => `${nameOf(step.toTable)} (by ${step.fromColumn})`)].join(' → '))
    out.set(table.id, {
      tableId: table.id,
      path: null,
      ambiguous: `${nameOf(table.id)} can be reached from ${nameOf(baseId)} in ${paths.length} ways (${routes.join('; ')}). Make all but one of those relationships inactive.`,
    })
  }
  return out
}

export interface Suggestion {
  fromTable: string
  fromColumn: string
  toTable: string
  toColumn: string
}

/**
 * Candidate relationships: columns with the same name (ignoring case) and the same kind
 * of value in two tables that are not related yet. The caller keeps only those whose
 * `toColumn` turns out to be unique (`isUnique`), which needs the database.
 */
export function suggestionCandidates(tables: readonly ModelTable[], relationships: readonly Relationship[]): Suggestion[] {
  const out: Suggestion[] = []
  const related = (a: string, b: string) => relationships.some((rel) => (rel.fromTable === a && rel.toTable === b) || (rel.fromTable === b && rel.toTable === a))
  for (const from of tables) {
    for (const to of tables) {
      if (from.id === to.id || related(from.id, to.id)) continue
      for (const fromColumn of from.columns) {
        const toColumn = to.columns.find((column) => column.name.toLowerCase() === fromColumn.name.toLowerCase())
        if (!toColumn || !typesMatch(fromColumn, toColumn)) continue
        if (fromColumn.kind !== 'number' && fromColumn.kind !== 'text') continue
        out.push({ fromTable: from.id, fromColumn: fromColumn.name, toTable: to.id, toColumn: toColumn.name })
      }
    }
  }
  return out
}

/**
 * Keeps the candidates whose "one" side is unique and whose "many" side is not (or is
 * the larger table when both are unique), at most one per pair of tables.
 */
export function pickSuggestions(candidates: readonly Suggestion[], unique: (tableId: string, column: string) => boolean, rowCount: (tableId: string) => number): Suggestion[] {
  const out: Suggestion[] = []
  const pairs = new Set<string>()
  for (const candidate of candidates) {
    const pair = [candidate.fromTable, candidate.toTable].sort().join('|')
    if (pairs.has(pair) || !unique(candidate.toTable, candidate.toColumn)) continue
    const fromUnique = unique(candidate.fromTable, candidate.fromColumn)
    if (fromUnique && rowCount(candidate.fromTable) <= rowCount(candidate.toTable)) continue
    pairs.add(pair)
    out.push(candidate)
  }
  return out
}
