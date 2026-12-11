/**
 * What a pivot over a fact table can see through the data model, and the SQL that
 * joins it together. Pure.
 *
 * Fields of the base table keep their own names, so a pivot that uses only them is
 * exactly the single-table pivot it always was (same relation, same SQL). Fields of
 * related tables are named `Table[Column]`; when a pivot uses any, its relation
 * becomes a subquery that LEFT JOINs the tables it needs, from the fact table out
 * along each table's (single) path, and exposes those fields under those names.
 */
import { ident, join, type Sql, sql } from '../db/sql'
import type { Column } from '../model'
import { reachable, type Reach } from './relationships'
import { type ModelTable, qualifiedName, type Relationship, splitQualified } from './types'

export interface ModelField {
  /** Name the pivot uses: the bare column for the base table, `Table[Column]` otherwise. */
  field: string
  column: Column
  tableId: string
  tableName: string
}

export interface FieldGroup {
  table: ModelTable
  isBase: boolean
  /** Why this table's fields cannot be used from the base table, when they cannot. */
  problem: string | null
  fields: ModelField[]
}

/** A table plus the relation that holds its rows (a physical table, or a view with calculated columns). */
export interface SourceTable extends ModelTable {
  relation: Sql
}

export class ModelError extends Error {}

export class PivotModel {
  private readonly reach: Map<string, Reach>
  private readonly byId: Map<string, SourceTable>

  constructor(readonly baseId: string, readonly tables: readonly SourceTable[], readonly relationships: readonly Relationship[]) {
    this.byId = new Map(tables.map((table) => [table.id, table]))
    this.reach = reachable(baseId, tables, relationships)
  }

  get base(): SourceTable {
    const table = this.byId.get(this.baseId)
    if (!table) throw new ModelError('The data table this pivot reads from was deleted.')
    return table
  }

  /** True when other tables can be reached, i.e. the field list should be grouped by table. */
  get hasRelated(): boolean {
    return this.reach.size > 0
  }

  /** The base table's fields, then each reachable table's, for the field list. */
  groups(): FieldGroup[] {
    const base = this.base
    const groups: FieldGroup[] = [{
      table: base,
      isBase: true,
      problem: null,
      fields: base.columns.map((column) => ({ field: column.name, column, tableId: base.id, tableName: base.name })),
    }]
    for (const [tableId, reach] of this.reach) {
      const table = this.byId.get(tableId)
      if (!table) continue
      groups.push({
        table,
        isBase: false,
        problem: reach.ambiguous,
        fields: table.columns.map((column) => ({ field: qualifiedName(table.name, column.name), column, tableId, tableName: table.name })),
      })
    }
    return groups
  }

  /** Every usable field as a column named by its field name (ambiguous tables left out). */
  columns(): Column[] {
    return this.groups().filter((group) => !group.problem).flatMap((group) => group.fields.map((field) => ({ ...field.column, name: field.field })))
  }

  /** Which table a field name belongs to, or null when it is not a model field. */
  locate(name: string): { table: SourceTable; column: Column } | null {
    const base = this.base
    const own = base.columns.find((column) => column.name === name)
    if (own) return { table: base, column: own }
    const parts = splitQualified(name)
    if (!parts) return null
    const table = this.tables.find((candidate) => candidate.name === parts.table) ?? this.tables.find((candidate) => candidate.name.toLowerCase() === parts.table.toLowerCase())
    const column = table?.columns.find((candidate) => candidate.name === parts.column) ?? table?.columns.find((candidate) => candidate.name.toLowerCase() === parts.column.toLowerCase())
    return table && column ? { table, column } : null
  }

  /**
   * The field name for a column reference written in a measure that belongs to
   * `homeTableId`: `[Column]` is the home table's, `Table[Column]` any table's.
   */
  resolve(homeTableId: string, ref: { table?: string; column: string }): ModelField {
    const tableName = ref.table
    const table = tableName
      ? this.tables.find((candidate) => candidate.name === tableName) ?? this.tables.find((candidate) => candidate.name.toLowerCase() === tableName.toLowerCase())
      : this.byId.get(homeTableId)
    if (!table) throw new ModelError(tableName ? `There is no table named "${tableName}".` : 'The table this measure belongs to was deleted.')
    const column = table.columns.find((candidate) => candidate.name === ref.column) ?? table.columns.find((candidate) => candidate.name.toLowerCase() === ref.column.toLowerCase())
    if (!column) throw new ModelError(`"${table.name}" has no column "${ref.column}".`)
    if (table.id === this.baseId) return { field: column.name, column, tableId: table.id, tableName: table.name }
    const reach = this.reach.get(table.id)
    if (!reach) throw new ModelError(`${table.name} is not related to ${this.base.name} (there is no active relationship from ${this.base.name} leading to it), so ${table.name}[${column.name}] cannot be used here.`)
    if (reach.ambiguous) throw new ModelError(reach.ambiguous)
    return { field: qualifiedName(table.name, column.name), column, tableId: table.id, tableName: table.name }
  }

  /**
   * The relation a pivot reads and the columns it has. With no related field in use it
   * is the base table itself; otherwise a subquery joining just the tables needed.
   * @throws ModelError when a field's table is ambiguous or not reachable
   */
  relation(usedFields: Iterable<string>): { relation: Sql; columns: Column[] } {
    const base = this.base
    const needed = new Map<string, ModelField[]>()
    for (const name of usedFields) {
      if (base.columns.some((column) => column.name === name)) continue
      const parts = splitQualified(name)
      if (!parts) continue
      const located = this.locate(name)
      if (!located) continue
      const field = this.resolve(base.id, { table: located.table.name, column: located.column.name })
      if (field.tableId === base.id) continue
      const list = needed.get(field.tableId) ?? []
      if (!list.some((other) => other.field === field.field)) list.push({ ...field, field: name })
      needed.set(field.tableId, list)
    }
    if (needed.size === 0) return { relation: base.relation, columns: base.columns }

    // Each table needed, and every table on its path, is joined once; a shared prefix is shared.
    const alias = new Map<string, Sql>([[base.id, sql`b`]])
    const joins: Sql[] = []
    const ensure = (tableId: string) => {
      const path = this.reach.get(tableId)?.path
      if (!path) throw new ModelError(this.reach.get(tableId)?.ambiguous ?? 'A related table cannot be reached.')
      for (const step of path) {
        if (alias.has(step.toTable)) continue
        const table = this.byId.get(step.toTable)
        if (!table) throw new ModelError('A related table was deleted.')
        const name = ident(`j${alias.size}`)
        joins.push(sql` LEFT JOIN ${table.relation} AS ${name} ON ${alias.get(step.fromTable)!}.${ident(step.fromColumn)} = ${name}.${ident(step.toColumn)}`)
        alias.set(step.toTable, name)
      }
    }
    const projections: Sql[] = [sql`b.*`]
    const columns: Column[] = [...base.columns]
    for (const [tableId, fields] of needed) {
      ensure(tableId)
      for (const field of fields) {
        projections.push(sql`${alias.get(tableId)!}.${ident(field.column.name)} AS ${ident(field.field)}`)
        columns.push({ ...field.column, name: field.field })
      }
    }
    return { relation: sql`(SELECT ${join(projections)} FROM ${base.relation} AS b${join(joins, sql``)})`, columns }
  }
}
