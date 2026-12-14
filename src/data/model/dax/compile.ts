/**
 * DAX-like measures compiled to DuckDB SQL. Pure: model in, `Sql` out.
 *
 * Semantics (a subset of Power Pivot's):
 *
 * - A measure is evaluated in a *filter context*: a list of predicates, each on
 *   one or more columns of one table (`Pred`). A pivot cell's context is its row
 *   and column items plus the pivot's filters and slicers.
 * - An aggregate over table T (SUM(T[C]), COUNTROWS(T), SUMX(T, …)) scans T joined
 *   to the tables T reaches through active many-to-one relationships, and applies
 *   every predicate whose table is among those: filters flow from the "one" side
 *   to the "many" side only (single direction), so a filter on Sales never narrows
 *   Region. It compiles to a scalar subquery correlated with the context's values.
 * - CALCULATE changes the context: a boolean filter (`Region[Name] = "West"`)
 *   replaces the filters on its columns; ALL/REMOVEFILTERS removes filters (ALL(T)
 *   from T and every table T reaches, as DAX's expanded tables); FILTER(T, cond)
 *   keeps T's rows where cond holds; KEEPFILTERS adds without replacing. All
 *   removals happen before the filters are added, as in DAX.
 * - Row context: SUMX/AVERAGEX/MINX/MAXX/COUNTX/FILTER iterate rows; a column of
 *   the iterated table, or RELATED(Dim[Col]) of a table it reaches, is that row's
 *   value. A measure reference (or CALCULATE) inside a row context turns the row
 *   into filters first (context transition).
 * - Time intelligence works on a table marked as a date table: the dates visible
 *   in the context are computed from that table (only filters on it count), and
 *   the function's dates replace every filter on the date table.
 * - BLANK is SQL NULL. BLANK + 1 = 1, BLANK * 1 = BLANK, BLANK = 0 is TRUE (use
 *   ISBLANK to tell them apart), DIVIDE(x, 0) is BLANK (or its third argument),
 *   `/` by zero is BLANK too, aggregates over no rows are BLANK (COUNTROWS too).
 * - Text comparisons ignore case, as DAX does.
 *
 * Safety: names typed by the user only ever select a table or column of the model
 * (then quoted with `ident`), function names select SQL written here, and values
 * (numbers, strings) are bound parameters. Nothing typed becomes statement text.
 */
import { filterSql, keyExpression } from '../../db/filters'
import { and, ident, join, type Sql, sql } from '../../db/sql'
import type { CellScalar, Column, Filter, Grouping } from '../../model'
import type { SourceTable } from '../joins'
import { PivotModel } from '../joins'
import { type Reach, reachable } from '../relationships'
import type { Measure, Relationship } from '../types'
import { DAX_FUNCTION_NAMES } from './functions'
import { DaxError, type Node, parse } from './parser'

export interface DaxModel {
  tables: readonly SourceTable[]
  relationships: readonly Relationship[]
  measures: readonly Measure[]
  /** Tables marked as date tables: table id → its date column. */
  dateTables: ReadonlyMap<string, string>
}

/** One filter of a filter context: on columns of one table (`null`: the whole row). */
export interface Pred {
  tableId: string
  columns: readonly string[] | null
  /** The condition over a scan's rows, or null when the scan cannot see this table. */
  build(scan: Scan): Sql | null
}

type DType = 'number' | 'text' | 'boolean' | 'date' | 'blank' | 'any'

interface Value {
  sql: Sql
  type: DType
  /** Holds a subquery: repeat it only through `pair`. */
  heavy: boolean
}

interface RowCtx {
  tableId: string
  /** Columns this row has; null: every column of the table and of the tables it reaches (RELATED). */
  only: readonly string[] | null
  /** The value of a column in this row; null when the row has no such column. Throws `Unreachable` when the scan cannot see the row's table. */
  value(tableId: string, column: string): { expr: Sql; column: Column } | null
  /** False for a filter's own row (its measure references are evaluated in the outer context). */
  transition: boolean
}

interface Env {
  preds: readonly Pred[]
  rows: readonly RowCtx[]
  /** Measures being compiled, for circular references. */
  stack: readonly string[]
  /** The table of the measure being compiled: `[Column]` inside an aggregate is its column. */
  home: string | null
}

interface TableSrc {
  tableId: string
  /** Iterate the distinct values of these columns (VALUES, ALL(column)) instead of whole rows. */
  only: readonly string[] | null
  /** The filter context the rows are taken in. */
  preds: readonly Pred[]
  /** Extra conditions on each row (FILTER). */
  conds: Array<(row: RowCtx) => Sql>
  /** What the table expression removes from the context when used as a CALCULATE filter (ALL). */
  remove?: (preds: readonly Pred[]) => Pred[]
}

interface Modifier {
  remove(preds: readonly Pred[]): Pred[]
  add: Pred[]
}

/** The scan cannot see a table a filter is on: that filter does not apply to it. */
class Unreachable extends Error {}

const kindType = (column: Column): DType => (column.kind === 'number' ? 'number' : column.kind === 'text' ? 'text' : column.kind === 'boolean' ? 'boolean' : column.kind === 'date' || column.kind === 'datetime' ? 'date' : 'any')

const AGGREGATES = new Set(['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'COUNTBLANK', 'DISTINCTCOUNT'])
const ITERATORS = new Set(['SUMX', 'AVERAGEX', 'MINX', 'MAXX', 'COUNTX'])
const TABLE_FUNCTIONS = new Set(['FILTER', 'ALL', 'REMOVEFILTERS', 'ALLEXCEPT', 'VALUES', 'DISTINCT', 'KEEPFILTERS', 'CALCULATETABLE'])
const TIME_FILTERS = new Set(['DATESYTD', 'DATESQTD', 'DATESMTD', 'SAMEPERIODLASTYEAR', 'DATEADD', 'DATESBETWEEN', 'PREVIOUSDAY', 'PREVIOUSMONTH', 'PREVIOUSQUARTER', 'PREVIOUSYEAR'])
const TOTALS: Record<string, string> = { TOTALYTD: 'DATESYTD', TOTALQTD: 'DATESQTD', TOTALMTD: 'DATESMTD' }
/** Calls whose arguments are not filter columns of a boolean CALCULATE filter. */
const OPAQUE = new Set([...AGGREGATES, ...ITERATORS, 'COUNTROWS', 'CALCULATE', 'RELATED', ...Object.keys(TOTALS)])

/** Rows of one table as seen from a base table: its relation joined to what the filters and expressions need. */
export class Scan {
  readonly alias: Sql
  private readonly fields = new Set<string>()

  constructor(readonly table: SourceTable, private readonly compiler: DaxCompiler, n: number) {
    this.alias = ident(`x${n}`)
  }

  /** A column of `tableId` in this scan, or null when the table is not reachable from the scanned one. */
  ref(tableId: string, column: string): { expr: Sql; column: Column } | null {
    const field = this.compiler.fieldOf(this.table.id, tableId, column)
    if (!field) return null
    this.fields.add(field.name)
    return { expr: sql`${this.alias}.${ident(field.name)}`, column: field }
  }

  /** `relation AS alias`. Call after every `ref`. */
  from(): Sql {
    const { relation } = this.compiler.pivotModel(this.table.id).relation(this.fields)
    return sql`${relation} AS ${this.alias}`
  }
}

export class DaxCompiler {
  private seq = 0
  private readonly byId: Map<string, SourceTable>
  private readonly models = new Map<string, PivotModel>()
  private readonly reaches = new Map<string, Map<string, Reach>>()
  private readonly trees = new Map<string, Node>()

  constructor(readonly model: DaxModel) {
    this.byId = new Map(model.tables.map((table) => [table.id, table]))
  }

  // ---------------------------------------------------------------- model

  pivotModel(baseId: string): PivotModel {
    let model = this.models.get(baseId)
    if (!model) {
      model = new PivotModel(baseId, this.model.tables, this.model.relationships)
      this.models.set(baseId, model)
    }
    return model
  }

  private reach(baseId: string): Map<string, Reach> {
    let reach = this.reaches.get(baseId)
    if (!reach) {
      reach = reachable(baseId, this.model.tables, this.model.relationships)
      this.reaches.set(baseId, reach)
    }
    return reach
  }

  /** T and every table T reaches (DAX's expanded table). */
  private expanded(tableId: string): Set<string> {
    const out = new Set([tableId])
    for (const [id, reach] of this.reach(tableId)) if (!reach.ambiguous) out.add(id)
    return out
  }

  /** The column `tableId[column]` as a field of a scan over `baseId` (renamed to its field name), or null when unreachable. */
  fieldOf(baseId: string, tableId: string, column: string): Column | null {
    const table = this.byId.get(tableId)
    const own = table?.columns.find((candidate) => candidate.name === column)
    if (!table || !own) return null
    if (tableId === baseId) return own
    const reach = this.reach(baseId).get(tableId)
    if (!reach) return null
    if (reach.ambiguous) throw new DaxError(reach.ambiguous)
    const field = this.pivotModel(baseId).resolve(baseId, { table: table.name, column })
    return { ...own, name: field.field }
  }

  tableByName(name: string): SourceTable | null {
    return this.model.tables.find((table) => table.name === name) ?? this.model.tables.find((table) => table.name.toLowerCase() === name.toLowerCase()) ?? null
  }

  measureByName(name: string): Measure | null {
    return this.model.measures.find((measure) => measure.name === name) ?? this.model.measures.find((measure) => measure.name.toLowerCase() === name.toLowerCase()) ?? null
  }

  private tableName(tableId: string): string {
    return this.byId.get(tableId)?.name ?? '?'
  }

  private alias(prefix: string): Sql {
    return ident(`${prefix}${++this.seq}`)
  }

  private scan(tableId: string): Scan {
    const table = this.byId.get(tableId)
    if (!table) throw new DaxError('A table this measure uses was deleted.')
    return new Scan(table, this, ++this.seq)
  }

  private tree(measure: Measure): Node {
    const key = `${measure.id}\u0000${measure.expression}`
    let tree = this.trees.get(key)
    if (!tree) {
      tree = parse(measure.expression)
      this.trees.set(key, tree)
    }
    return tree
  }

  // --------------------------------------------------------------- public

  /**
   * A measure as one scalar SQL expression (DOUBLE, NULL for blank) in the filter
   * context `preds`. Throws a positioned `DaxError` (positions in the measure's own text).
   */
  measureSql(measure: Measure, preds: readonly Pred[] = []): Sql {
    if (!measure.expression.trim()) throw new DaxError('The formula is empty.')
    const value = this.expr(this.tree(measure), { preds, rows: [], stack: [measure.id], home: measure.tableId })
    if (value.type === 'text') throw new DaxError('A measure must return a number (this one returns text).', 0, measure.expression.length)
    return sql`CAST(${this.asNumber(value)} AS DOUBLE)`
  }

  // ------------------------------------------------------------ resolving

  private table(node: Node): SourceTable {
    if (node.k !== 'name' && !(node.k === 'col' && !node.table)) throw new DaxError('Expected a table name here.', node.at, node.end)
    const name = node.name
    const table = this.tableByName(name)
    if (!table) throw new DaxError(`There is no table named "${name}".`, node.at, node.end)
    return table
  }

  /** `Table[Column]` (or `[Column]` of the measure's table): the table and the column's name. */
  private column(node: Node, env: Env): { table: SourceTable; column: Column } {
    if (node.k === 'call' && node.name === 'RELATED' && node.args.length === 1) return this.column(node.args[0], env)
    if (node.k === 'col') {
      const table = node.table ? this.tableByName(node.table) : env.home ? this.byId.get(env.home) ?? null : null
      if (!table) throw new DaxError(node.table ? `There is no table named "${node.table}".` : `[${node.name}] needs a table: write Table[${node.name}].`, node.at, node.end)
      const column = table.columns.find((candidate) => candidate.name === node.name) ?? table.columns.find((candidate) => candidate.name.toLowerCase() === node.name.toLowerCase())
      if (!column) throw new DaxError(`"${table.name}" has no column "${node.name}".`, node.at, node.end)
      return { table, column }
    }
    if (node.k === 'name' && !node.quoted && env.home) {
      // A bare column name of the measure's own table (the older measure language allowed it).
      const home = this.byId.get(env.home)
      const column = home?.columns.find((candidate) => candidate.name.toLowerCase() === node.name.toLowerCase())
      if (home && column && !this.tableByName(node.name)) return { table: home, column }
    }
    throw new DaxError('Expected a column here, such as Sales[Amount].', node.at, node.end)
  }

  private isColumnNode(node: Node, env: Env): boolean {
    try {
      this.column(node, env)
      return true
    } catch {
      return false
    }
  }

  // -------------------------------------------------------------- context

  private removeColumns(preds: readonly Pred[], tableId: string, columns: readonly string[]): Pred[] {
    return preds.filter((pred) => !(pred.tableId === tableId && pred.columns && pred.columns.some((column) => columns.includes(column))))
  }

  private removeTables(preds: readonly Pred[], tables: ReadonlySet<string>): Pred[] {
    return preds.filter((pred) => !tables.has(pred.tableId))
  }

  /** The rows of every row context become filters (context transition). */
  private transition(env: Env): Env {
    const rows = env.rows.filter((row) => row.transition)
    if (rows.length === 0) return { ...env, rows: [] }
    let preds = [...env.preds]
    for (const row of rows) {
      const columns = row.only ?? this.byId.get(row.tableId)?.columns.map((column) => column.name) ?? []
      preds = this.removeColumns(preds, row.tableId, columns)
      for (const column of columns) {
        const value = row.value(row.tableId, column)
        if (!value) continue
        preds.push({
          tableId: row.tableId,
          columns: [column],
          build: (scan) => {
            const ref = scan.ref(row.tableId, column)
            return ref ? sql`${ref.expr} IS NOT DISTINCT FROM ${value.expr}` : null
          },
        })
      }
    }
    return { ...env, preds, rows: [] }
  }

  /** A row of `scan` (whole rows of `tableId`, or only some columns) as a row context. */
  private scanRow(scan: Scan, tableId: string, only: readonly string[] | null, transition: boolean): RowCtx {
    const reachable = only ? new Set([tableId]) : this.expanded(tableId)
    return {
      tableId,
      only,
      transition,
      value: (table, column) => {
        if (!reachable.has(table)) return null
        if (only && !only.includes(column)) return null
        const ref = scan.ref(table, column)
        if (!ref) throw new Unreachable()
        return ref
      },
    }
  }

  /** A filter condition built against a scan; null when the scan cannot see it. */
  private guarded(build: () => Sql): Sql | null {
    try {
      return build()
    } catch (error) {
      if (error instanceof Unreachable) return null
      throw error
    }
  }

  // ---------------------------------------------------------- expressions

  private value(text: Sql, type: DType, heavy = false): Value {
    return { sql: text, type, heavy }
  }

  private asNumber(value: Value): Sql {
    switch (value.type) {
      case 'number':
        return value.sql
      case 'blank':
        return sql`CAST(NULL AS DOUBLE)`
      case 'boolean':
        return sql`CAST(${value.sql} AS DOUBLE)`
      case 'date':
        return sql`CAST(date_diff('day', DATE '1899-12-30', CAST(${value.sql} AS DATE)) AS DOUBLE)`
      default:
        return sql`TRY_CAST(${value.sql} AS DOUBLE)`
    }
  }

  private asBool(value: Value): Sql {
    switch (value.type) {
      case 'boolean':
        return sql`coalesce(${value.sql}, FALSE)`
      case 'number':
        return sql`coalesce(${value.sql}, 0) <> 0`
      case 'blank':
        return sql`FALSE`
      default:
        return sql`coalesce(TRY_CAST(${value.sql} AS BOOLEAN), FALSE)`
    }
  }

  private asText(value: Value): Sql {
    if (value.type === 'blank') return sql`CAST(NULL AS VARCHAR)`
    if (value.type === 'date') return sql`strftime(CAST(${value.sql} AS DATE), '%Y-%m-%d')`
    if (value.type === 'number') return sql`CASE WHEN ${value.sql} = trunc(${value.sql}) AND abs(${value.sql}) < 1e15 THEN CAST(CAST(${value.sql} AS BIGINT) AS VARCHAR) ELSE CAST(${value.sql} AS VARCHAR) END`
    return sql`CAST(${value.sql} AS VARCHAR)`
  }

  private asDate(value: Value): Sql {
    if (value.type === 'date') return sql`CAST(${value.sql} AS DATE)`
    if (value.type === 'blank') return sql`CAST(NULL AS DATE)`
    if (value.type === 'number') return sql`CAST(DATE '1899-12-30' + CAST(${value.sql} AS INTEGER) AS DATE)`
    return sql`TRY_CAST(${value.sql} AS DATE)`
  }

  /** Two values combined by `f`, each evaluated once even when it is a subquery. */
  private pair(a: Value, b: Value, f: (x: Sql, y: Sql) => Sql, type: DType): Value {
    if (!a.heavy && !b.heavy) return this.value(f(a.sql, b.sql), type)
    const q = this.alias('p')
    return this.value(sql`(SELECT ${f(sql`${q}."a"`, sql`${q}."b"`)} FROM (SELECT ${a.sql} AS "a", ${b.sql} AS "b") AS ${q})`, type, true)
  }

  /** One value used several times by `f`, evaluated once. */
  private once(a: Value, f: (x: Sql) => Sql, type: DType): Value {
    if (!a.heavy) return this.value(f(a.sql), type)
    const q = this.alias('o')
    return this.value(sql`(SELECT ${f(sql`${q}."a"`)} FROM (SELECT ${a.sql} AS "a") AS ${q})`, type, true)
  }

  /** Values brought to one type, for IF/SWITCH branches. */
  private unify(values: Value[]): { values: Sql[]; type: DType } {
    const types = new Set(values.map((value) => value.type).filter((type) => type !== 'blank'))
    let type: DType = 'blank'
    if (types.size === 1) type = [...types][0]
    else if (types.size > 1) type = [...types].every((t) => t === 'number' || t === 'boolean') ? 'number' : 'text'
    const cast = (value: Value): Sql => {
      if (value.type === type) return value.sql
      if (type === 'number') return this.asNumber(value)
      if (type === 'text') return this.asText(value)
      if (type === 'date') return this.asDate(value)
      if (type === 'boolean') return value.type === 'blank' ? sql`CAST(NULL AS BOOLEAN)` : this.asBool(value)
      return value.sql
    }
    return { values: values.map(cast), type }
  }

  private expr(node: Node, env: Env): Value {
    switch (node.k) {
      case 'num':
        return this.value(sql`CAST(${node.v} AS DOUBLE)`, 'number')
      case 'str':
        return this.value(sql`CAST(${node.v} AS VARCHAR)`, 'text')
      case 'bool':
        return this.value(node.v ? sql`TRUE` : sql`FALSE`, 'boolean')
      case 'neg': {
        const inner = this.expr(node.e, env)
        return this.value(sql`(-${this.asNumber(inner)})`, 'number', inner.heavy)
      }
      case 'not': {
        const inner = this.expr(node.e, env)
        return this.value(sql`(NOT ${this.asBool(inner)})`, 'boolean', inner.heavy)
      }
      case 'bin':
        return this.binary(node, env)
      case 'col':
        return this.columnValue(node, env)
      case 'name':
        throw new DaxError(`"${node.name}" is a table${this.tableByName(node.name) ? '' : ' name, but there is no such table'}; a measure needs a value here, e.g. COUNTROWS(${node.name}).`, node.at, node.end)
      case 'call':
        return this.call(node, env)
    }
  }

  private columnValue(node: Extract<Node, { k: 'col' }>, env: Env): Value {
    if (!node.table) {
      // [Name]: a measure first, then a column of a row context.
      const measure = this.measureByName(node.name)
      if (measure) return this.measureRef(measure, node, env)
      for (let i = env.rows.length - 1; i >= 0; i--) {
        const row = env.rows[i]
        const table = this.byId.get(row.tableId)
        const column = table?.columns.find((candidate) => candidate.name.toLowerCase() === node.name.toLowerCase())
        const value = column ? row.value(row.tableId, column.name) : null
        if (value) return this.value(value.expr, kindType(value.column))
      }
      const home = env.home ? this.byId.get(env.home) : null
      if (home?.columns.some((column) => column.name.toLowerCase() === node.name.toLowerCase())) {
        throw new DaxError(`[${node.name}] is a column of ${home.name}; a measure needs an aggregate, e.g. SUM(${home.name}[${node.name}]).`, node.at, node.end)
      }
      throw new DaxError(`There is no measure named [${node.name}].`, node.at, node.end)
    }
    const { table, column } = this.column(node, env)
    for (let i = env.rows.length - 1; i >= 0; i--) {
      const value = env.rows[i].value(table.id, column.name)
      if (value) return this.value(value.expr, kindType(column))
    }
    const shown = `${node.table}[${node.name}]`
    throw new DaxError(`A single value for ${shown} cannot be determined here: use an aggregate such as SUM(${shown}), or use it inside SUMX or FILTER over its table.`, node.at, node.end)
  }

  private measureRef(measure: Measure, node: Node, env: Env): Value {
    if (env.stack.includes(measure.id)) {
      const names = [...env.stack, measure.id].map((id) => this.model.measures.find((m) => m.id === id)?.name ?? '?')
      throw new DaxError(`Circular reference: ${names.join(' → ')}.`, node.at, node.end)
    }
    if (env.stack.length > 30) throw new DaxError('Measures refer to each other too deeply.', node.at, node.end)
    const next = this.transition({ ...env, stack: [...env.stack, measure.id], home: measure.tableId })
    try {
      return this.expr(this.tree(measure), next)
    } catch (error) {
      if (error instanceof DaxError && !(error.message.startsWith('In [') || error.message.startsWith('Circular'))) {
        throw new DaxError(`In [${measure.name}]: ${error.message}`, node.at, node.end)
      }
      if (error instanceof DaxError) throw new DaxError(error.message, node.at, node.end)
      throw error
    }
  }

  private binary(node: Extract<Node, { k: 'bin' }>, env: Env): Value {
    const a = this.expr(node.l, env)
    const b = this.expr(node.r, env)
    switch (node.op) {
      case '+':
      case '-': {
        const op = node.op === '+' ? sql`+` : sql`-`
        return this.pair(this.num(a), this.num(b), (x, y) => sql`(CASE WHEN ${x} IS NULL AND ${y} IS NULL THEN NULL ELSE coalesce(${x}, 0) ${op} coalesce(${y}, 0) END)`, 'number')
      }
      case '*':
        return this.pair(this.num(a), this.num(b), (x, y) => sql`(${x} * ${y})`, 'number')
      case '/':
        return this.pair(this.num(a), this.num(b), (x, y) => sql`(${x} / NULLIF(${y}, 0))`, 'number')
      case '^':
        return this.pair(this.num(a), this.num(b), (x, y) => sql`power(${x}, ${y})`, 'number')
      case '&':
        return this.pair(this.value(this.asText(a), 'text', a.heavy), this.value(this.asText(b), 'text', b.heavy), (x, y) => sql`(coalesce(${x}, '') || coalesce(${y}, ''))`, 'text')
      case '&&':
        return this.value(sql`(${this.asBool(a)} AND ${this.asBool(b)})`, 'boolean', a.heavy || b.heavy)
      case '||':
        return this.value(sql`(${this.asBool(a)} OR ${this.asBool(b)})`, 'boolean', a.heavy || b.heavy)
      default:
        return this.compare(node.op, a, b)
    }
  }

  private num(value: Value): Value {
    return value.type === 'number' ? value : this.value(this.asNumber(value), 'number', value.heavy)
  }

  private compare(op: BinaryCompare, a: Value, b: Value): Value {
    const operator = op === '==' ? null : op === '=' ? sql`=` : op === '<>' ? sql`<>` : op === '<' ? sql`<` : op === '>' ? sql`>` : op === '<=' ? sql`<=` : sql`>=`
    const types = new Set([a.type, b.type].filter((type) => type !== 'blank'))
    const strict = (x: Sql, y: Sql) => sql`(${x} IS NOT DISTINCT FROM ${y})`
    let x: Value
    let y: Value
    let blankAs: Sql
    if (types.has('text') && !types.has('number')) {
      x = this.value(sql`lower(${this.asText(a)})`, 'text', a.heavy)
      y = this.value(sql`lower(${this.asText(b)})`, 'text', b.heavy)
      blankAs = sql`''`
    } else if (types.has('date')) {
      x = this.value(this.asDate(a), 'date', a.heavy)
      y = this.value(this.asDate(b), 'date', b.heavy)
      blankAs = sql`DATE '1899-12-30'`
    } else if (types.size === 1 && types.has('boolean')) {
      x = a
      y = b
      blankAs = sql`FALSE`
    } else {
      x = this.num(a)
      y = this.num(b)
      blankAs = sql`0`
    }
    if (!operator) return this.pair(x, y, strict, 'boolean')
    return this.pair(x, y, (p, q) => sql`(coalesce(${p}, ${blankAs}) ${operator} coalesce(${q}, ${blankAs}))`, 'boolean')
  }

  // -------------------------------------------------------------- functions

  private arity(node: Extract<Node, { k: 'call' }>, min: number, max: number): void {
    const n = node.args.length
    if (n < min || n > max) {
      const wanted = min === max ? `${min}` : max === Infinity ? `at least ${min}` : `${min} to ${max}`
      throw new DaxError(`${node.name}() takes ${wanted} argument${min === 1 && max === 1 ? '' : 's'}, not ${n}.`, node.at, node.end)
    }
  }

  private call(node: Extract<Node, { k: 'call' }>, env: Env): Value {
    const name = node.name
    const args = node.args
    if (AGGREGATES.has(name)) {
      if ((name === 'MIN' || name === 'MAX') && args.length === 2) {
        const pair = this.pair(this.num(this.expr(args[0], env)), this.num(this.expr(args[1], env)), (x, y) => (name === 'MIN' ? sql`least(coalesce(${x}, 0), coalesce(${y}, 0))` : sql`greatest(coalesce(${x}, 0), coalesce(${y}, 0))`), 'number')
        return pair
      }
      this.arity(node, 1, 1)
      return this.aggregate(name, args[0], env, node)
    }
    if (ITERATORS.has(name)) {
      this.arity(node, 2, 2)
      const src = this.tableExpr(args[0], env)
      return this.iterate(name, src, env, (row, inner) => this.expr(args[1], inner), node)
    }
    if (name === 'COUNTROWS') {
      this.arity(node, 0, 1)
      if (args.length === 0) {
        if (!env.home) throw new DaxError('COUNTROWS() needs a table: COUNTROWS(Sales).', node.at, node.end)
        return this.iterate('COUNTROWS', { tableId: env.home, only: null, preds: env.preds, conds: [] }, env, null, node)
      }
      return this.iterate('COUNTROWS', this.tableExpr(args[0], env), env, null, node)
    }
    if (name === 'CALCULATE') {
      this.arity(node, 1, Infinity)
      return this.expr(args[0], this.calculate(args.slice(1), env))
    }
    if (TOTALS[name]) {
      this.arity(node, 2, 3)
      const filter: Node = { k: 'call', name: TOTALS[name], args: [args[1]], at: args[1].at, end: args[1].end }
      return this.expr(args[0], this.calculate([filter, ...args.slice(2)], env))
    }
    if (name === 'RELATED') {
      this.arity(node, 1, 1)
      const arg = args[0]
      if (arg.k !== 'col' || !arg.table) throw new DaxError('RELATED() takes a column of a related table, e.g. RELATED(Region[Name]).', node.at, node.end)
      if (!env.rows.length) throw new DaxError('RELATED() can only be used where there is a row, e.g. inside SUMX or FILTER.', node.at, node.end)
      const { table, column } = this.column(arg, env)
      for (let i = env.rows.length - 1; i >= 0; i--) {
        const value = env.rows[i].value(table.id, column.name)
        if (value) return this.value(value.expr, kindType(column))
      }
      throw new DaxError(`${table.name} is not related to the table of this row (there is no active many-to-one relationship leading to it).`, node.at, node.end)
    }
    switch (name) {
      case 'BLANK':
        this.arity(node, 0, 0)
        return this.value(sql`NULL`, 'blank')
      case 'ISBLANK': {
        this.arity(node, 1, 1)
        const inner = this.expr(args[0], env)
        return this.value(sql`(${inner.sql} IS NULL)`, 'boolean', inner.heavy)
      }
      case 'IF': {
        this.arity(node, 2, 3)
        const condition = this.expr(args[0], env)
        const branches = [this.expr(args[1], env), args[2] ? this.expr(args[2], env) : this.value(sql`NULL`, 'blank')]
        const { values, type } = this.unify(branches)
        return this.value(sql`(CASE WHEN ${this.asBool(condition)} THEN ${values[0]} ELSE ${values[1]} END)`, type, condition.heavy || branches.some((b) => b.heavy))
      }
      case 'SWITCH':
        return this.switchCall(node, env)
      case 'AND':
      case 'OR': {
        this.arity(node, 2, 2)
        const [a, b] = args.map((arg) => this.expr(arg, env))
        const op = name === 'AND' ? sql`AND` : sql`OR`
        return this.value(sql`(${this.asBool(a)} ${op} ${this.asBool(b)})`, 'boolean', a.heavy || b.heavy)
      }
      case 'NOT': {
        this.arity(node, 1, 1)
        const inner = this.expr(args[0], env)
        return this.value(sql`(NOT ${this.asBool(inner)})`, 'boolean', inner.heavy)
      }
      case 'COALESCE': {
        this.arity(node, 2, Infinity)
        const { values, type } = this.unify(args.map((arg) => this.expr(arg, env)))
        return this.value(sql`coalesce(${join(values)})`, type, true)
      }
      case 'DIVIDE': {
        this.arity(node, 2, 3)
        const a = this.num(this.expr(args[0], env))
        const b = this.num(this.expr(args[1], env))
        const alternative = args[2] ? this.num(this.expr(args[2], env)) : this.value(sql`CAST(NULL AS DOUBLE)`, 'number')
        return this.pair(a, b, (x, y) => sql`(CASE WHEN ${y} IS NULL OR ${y} = 0 THEN ${alternative.sql} ELSE ${x} / ${y} END)`, 'number')
      }
      case 'ABS':
      case 'INT':
      case 'SQRT': {
        this.arity(node, 1, 1)
        const inner = this.num(this.expr(args[0], env))
        const f = name === 'ABS' ? sql`abs` : name === 'INT' ? sql`floor` : sql`sqrt`
        return this.value(sql`${f}(${inner.sql})`, 'number', inner.heavy)
      }
      case 'ROUND': {
        this.arity(node, 1, 2)
        const inner = this.num(this.expr(args[0], env))
        const digits = args[1] ? this.num(this.expr(args[1], env)) : this.value(sql`0`, 'number')
        return this.value(sql`round(${inner.sql}, CAST(${digits.sql} AS INTEGER))`, 'number', inner.heavy || digits.heavy)
      }
      case 'POWER': {
        this.arity(node, 2, 2)
        return this.pair(this.num(this.expr(args[0], env)), this.num(this.expr(args[1], env)), (x, y) => sql`power(${x}, ${y})`, 'number')
      }
      case 'YEAR':
      case 'MONTH':
      case 'DAY':
      case 'QUARTER': {
        this.arity(node, 1, 1)
        const inner = this.expr(args[0], env)
        const date = this.asDate(inner)
        const part = name === 'YEAR' ? sql`year` : name === 'MONTH' ? sql`month` : name === 'DAY' ? sql`day` : sql`quarter`
        return this.value(sql`CAST(${part}(${date}) AS DOUBLE)`, 'number', inner.heavy)
      }
      case 'DATE': {
        this.arity(node, 3, 3)
        const [y, m, d] = args.map((arg) => this.num(this.expr(arg, env)))
        return this.value(sql`make_date(CAST(${y.sql} AS BIGINT), CAST(${m.sql} AS BIGINT), CAST(${d.sql} AS BIGINT))`, 'date', y.heavy || m.heavy || d.heavy)
      }
      default:
    }
    if (TABLE_FUNCTIONS.has(name) || TIME_FILTERS.has(name)) {
      throw new DaxError(`${name}() gives a table, not a value: use it inside CALCULATE, or iterate it with SUMX or COUNTROWS.`, node.at, node.end)
    }
    if (DAX_FUNCTION_NAMES.has(name)) throw new DaxError(`${name}() cannot be used here.`, node.at, node.end)
    throw new DaxError(`${name} is not a function this measure language knows.`, node.at, node.end)
  }

  private switchCall(node: Extract<Node, { k: 'call' }>, env: Env): Value {
    this.arity(node, 3, Infinity)
    const [subject, ...rest] = node.args
    const pairs: Array<[Node, Node]> = []
    for (let i = 0; i + 1 < rest.length; i += 2) pairs.push([rest[i], rest[i + 1]])
    const otherwise = rest.length % 2 === 1 ? rest[rest.length - 1] : null
    const results = [...pairs.map(([, result]) => this.expr(result, env)), otherwise ? this.expr(otherwise, env) : this.value(sql`NULL`, 'blank')]
    const { values, type } = this.unify(results)
    const subjectIsTrue = subject.k === 'bool' && subject.v
    let heavy = results.some((r) => r.heavy)
    const branches: Sql[] = []
    if (subjectIsTrue) {
      pairs.forEach(([condition], i) => {
        const value = this.expr(condition, env)
        heavy ||= value.heavy
        branches.push(sql`WHEN ${this.asBool(value)} THEN ${values[i]}`)
      })
      return this.value(sql`(CASE ${join(branches, sql` `)} ELSE ${values[values.length - 1]} END)`, type, heavy)
    }
    const s = this.expr(subject, env)
    return this.once(s, (x) => {
      const parts = pairs.map(([match], i) => {
        const m = this.expr(match, env)
        heavy ||= m.heavy
        const test = this.compare('=', this.value(x, s.type), m)
        return sql`WHEN ${test.sql} THEN ${values[i]}`
      })
      return sql`(CASE ${join(parts, sql` `)} ELSE ${values[values.length - 1]} END)`
    }, type)
  }

  // ---------------------------------------------------------- aggregation

  /** SUM(T[C]) and friends. An expression instead of a column is iterated over the measure's table (older measures). */
  private aggregate(name: string, arg: Node, env: Env, node: Node): Value {
    if (this.isColumnNode(arg, env) && !(arg.k === 'call')) {
      const { table, column } = this.column(arg, env)
      const src: TableSrc = { tableId: table.id, only: null, preds: env.preds, conds: [] }
      return this.iterate(name, src, env, (row) => {
        const value = row.value(table.id, column.name)!
        return this.value(value.expr, kindType(column))
      }, node)
    }
    if (!env.home) throw new DaxError(`${name}() takes a column, e.g. ${name}(Sales[Amount]).`, arg.at, arg.end)
    return this.iterate(name, { tableId: env.home, only: null, preds: env.preds, conds: [] }, env, (row, inner) => this.expr(arg, inner), node)
  }

  /**
   * An aggregate over the rows of a table expression: `build` gives the value of each
   * row (null for COUNTROWS), evaluated with the row as the innermost row context.
   */
  private iterate(name: string, src: TableSrc, env: Env, build: ((row: RowCtx, inner: Env) => Value) | null, node: Node): Value {
    const scan = this.scan(src.tableId)
    let row: RowCtx
    let fromRows: (where: Sql) => Sql
    if (src.only) {
      // Distinct values of some columns: iterate a DISTINCT subquery.
      const d = this.alias('d')
      const table = this.byId.get(src.tableId)!
      const columns = src.only.map((name) => table.columns.find((column) => column.name === name)!)
      row = {
        tableId: src.tableId,
        only: src.only,
        transition: true,
        value: (tableId, column) => {
          if (tableId !== src.tableId || !src.only!.includes(column)) return null
          return { expr: sql`${d}.${ident(column)}`, column: columns.find((c) => c.name === column)! }
        },
      }
      const projections = columns.map((column) => sql`${scan.ref(src.tableId, column.name)!.expr} AS ${ident(column.name)}`)
      fromRows = (where) => sql`(SELECT DISTINCT ${join(projections)} FROM ${scan.from()} WHERE ${where}) AS ${d}`
    } else {
      row = this.scanRow(scan, src.tableId, null, true)
      fromRows = (where) => sql`${scan.from()} WHERE ${where}`
    }
    const inner: Env = { ...env, rows: [...env.rows, row] }
    const input = build ? build(row, inner) : null
    const conds = src.conds.map((cond) => cond(row))
    const preds = src.preds.map((pred) => pred.build(scan)).filter((pred): pred is Sql => pred !== null)
    const aggregate = this.aggregateSql(name, input, node)
    if (src.only) {
      const from = fromRows(and(preds))
      const where = conds.length ? sql` WHERE ${and(conds)}` : sql``
      return this.value(sql`(SELECT ${aggregate.sql} FROM ${from}${where})`, aggregate.type, true)
    }
    return this.value(sql`(SELECT ${aggregate.sql} FROM ${fromRows(and([...preds, ...conds]))})`, aggregate.type, true)
  }

  private aggregateSql(name: string, input: Value | null, node: Node): { sql: Sql; type: DType } {
    if (!input) return { sql: sql`CAST(NULLIF(count(*), 0) AS DOUBLE)`, type: 'number' }
    const number = () => (input.type === 'number' ? input.sql : this.asNumber(input))
    switch (name) {
      case 'SUM':
      case 'SUMX':
        return { sql: sql`CAST(sum(${number()}) AS DOUBLE)`, type: 'number' }
      case 'AVERAGE':
      case 'AVERAGEX':
        return { sql: sql`CAST(avg(${number()}) AS DOUBLE)`, type: 'number' }
      case 'MIN':
      case 'MINX':
      case 'MAX':
      case 'MAXX': {
        const f = name.startsWith('MIN') ? sql`min` : sql`max`
        if (input.type === 'date') return { sql: sql`${f}(CAST(${input.sql} AS DATE))`, type: 'date' }
        if (input.type === 'text') return { sql: sql`${f}(${input.sql})`, type: 'text' }
        return { sql: sql`CAST(${f}(${number()}) AS DOUBLE)`, type: 'number' }
      }
      case 'COUNT':
      case 'COUNTA':
      case 'COUNTX':
        return { sql: sql`CAST(NULLIF(count(${input.sql}), 0) AS DOUBLE)`, type: 'number' }
      case 'COUNTBLANK':
        return { sql: sql`CAST(NULLIF(count(*) - count(${input.sql}), 0) AS DOUBLE)`, type: 'number' }
      case 'DISTINCTCOUNT':
        return { sql: sql`CAST(NULLIF(count(DISTINCT ${input.sql}), 0) AS DOUBLE)`, type: 'number' }
      default:
        throw new DaxError(`${name}() is not an aggregate.`, node.at, node.end)
    }
  }

  // ------------------------------------------------------------- tables

  private tableExpr(node: Node, env: Env): TableSrc {
    if (node.k === 'name' || (node.k === 'col' && !node.table && !this.measureByName(node.name) && this.tableByName(node.name))) {
      const table = this.table(node)
      return { tableId: table.id, only: null, preds: env.preds, conds: [] }
    }
    if (node.k !== 'call') throw new DaxError('Expected a table here, such as Sales or FILTER(Sales, …).', node.at, node.end)
    const args = node.args
    switch (node.name) {
      case 'ALL':
      case 'REMOVEFILTERS': {
        this.arity(node, 1, Infinity)
        const first = args[0]
        if (first.k === 'name') {
          if (args.length > 1) throw new DaxError(`${node.name}(Table) takes one table, or columns of one table.`, node.at, node.end)
          const table = this.table(first)
          const remove = (preds: readonly Pred[]) => this.removeTables(preds, this.expanded(table.id))
          return { tableId: table.id, only: null, preds: remove(env.preds), conds: [], remove }
        }
        const columns = args.map((arg) => this.column(arg, env))
        const table = columns[0].table
        if (columns.some((column) => column.table.id !== table.id)) throw new DaxError(`${node.name}() can only take columns of one table.`, node.at, node.end)
        const names = columns.map((column) => column.column.name)
        const remove = (preds: readonly Pred[]) => this.removeColumns(preds, table.id, names)
        return { tableId: table.id, only: names, preds: remove(env.preds), conds: [], remove }
      }
      case 'VALUES':
      case 'DISTINCT': {
        this.arity(node, 1, 1)
        if (args[0].k === 'name') return { tableId: this.table(args[0]).id, only: null, preds: env.preds, conds: [] }
        const { table, column } = this.column(args[0], env)
        return { tableId: table.id, only: [column.name], preds: env.preds, conds: [] }
      }
      case 'FILTER': {
        this.arity(node, 2, 2)
        const src = this.tableExpr(args[0], env)
        const condition = args[1]
        return {
          ...src,
          conds: [...src.conds, (row) => this.asBool(this.expr(condition, { ...env, rows: [...env.rows, row] }))],
        }
      }
      case 'CALCULATETABLE': {
        this.arity(node, 1, Infinity)
        return this.tableExpr(args[0], this.calculate(args.slice(1), env))
      }
      case 'ALLEXCEPT':
      case 'KEEPFILTERS':
        throw new DaxError(`${node.name}() can only be used as a CALCULATE filter.`, node.at, node.end)
      default:
        if (TIME_FILTERS.has(node.name)) throw new DaxError(`${node.name}() can only be used as a CALCULATE filter (or in TOTALYTD and the like).`, node.at, node.end)
        throw new DaxError(`${node.name}() does not give a table.`, node.at, node.end)
    }
  }

  // ------------------------------------------------------------ CALCULATE

  /** The context CALCULATE evaluates its expression in. */
  private calculate(filters: readonly Node[], env: Env): Env {
    // Filter arguments are evaluated in the original context; then context transition; then removals; then filters.
    const modifiers = filters.map((filter) => this.filterArg(filter, env))
    const transitioned = this.transition(env)
    let preds: Pred[] = [...transitioned.preds]
    for (const modifier of modifiers) preds = modifier.remove(preds)
    for (const modifier of modifiers) preds.push(...modifier.add)
    return { ...transitioned, preds }
  }

  private filterArg(node: Node, env: Env): Modifier {
    const keep = (preds: readonly Pred[]) => [...preds]
    if (node.k === 'call') {
      switch (node.name) {
        case 'ALL':
        case 'REMOVEFILTERS': {
          if (node.args.length === 0) return { remove: () => [], add: [] }
          const src = this.tableExpr(node, env)
          return { remove: src.remove ?? keep, add: [] }
        }
        case 'ALLEXCEPT': {
          this.arity(node, 2, Infinity)
          const table = this.table(node.args[0])
          const kept = node.args.slice(1).map((arg) => this.column(arg, env))
          const tables = this.expanded(table.id)
          return {
            remove: (preds) => preds.filter((pred) => !tables.has(pred.tableId) || (pred.columns !== null && pred.columns.every((column) => kept.some((k) => k.table.id === pred.tableId && k.column.name === column)))),
            add: [],
          }
        }
        case 'KEEPFILTERS': {
          this.arity(node, 1, 1)
          return { remove: keep, add: this.filterArg(node.args[0], env).add }
        }
        case 'FILTER':
        case 'VALUES':
        case 'DISTINCT':
        case 'CALCULATETABLE': {
          const src = this.tableExpr(node, env)
          return { remove: src.remove ?? keep, add: src.conds.length ? [this.tablePred(src)] : [] }
        }
        default:
          if (TIME_FILTERS.has(node.name)) return this.timeFilter(node, env)
      }
    }
    if (node.k === 'name') throw new DaxError(`A table on its own is not a filter; use FILTER(${node.name}, condition) or ALL(${node.name}).`, node.at, node.end)
    return this.booleanFilter(node, env)
  }

  /** A filter that keeps the rows of a table expression's table that pass its conditions. */
  private tablePred(src: TableSrc): Pred {
    return {
      tableId: src.tableId,
      columns: src.only,
      build: (scan) => this.guarded(() => {
        const row = this.scanRow(scan, src.tableId, src.only, true)
        return and(src.conds.map((cond) => cond(row)))
      }),
    }
  }

  /** `Region[Name] = "West"`: replaces the filters on the columns it names (one table only). */
  private booleanFilter(node: Node, env: Env): Modifier {
    const found = new Map<string, Set<string>>()
    const visit = (n: Node) => {
      if (n.k === 'call' && OPAQUE.has(n.name)) return
      if (n.k === 'col') {
        const isMeasure = !n.table && this.measureByName(n.name)
        if (!isMeasure) {
          const { table, column } = this.column(n, env)
          if (!found.has(table.id)) found.set(table.id, new Set())
          found.get(table.id)!.add(column.name)
        }
        return
      }
      if (n.k === 'call') n.args.forEach(visit)
      else if (n.k === 'bin') {
        visit(n.l)
        visit(n.r)
      } else if (n.k === 'neg' || n.k === 'not') visit(n.e)
    }
    visit(node)
    if (found.size === 0) throw new DaxError('A CALCULATE filter must test a column, e.g. Region[Name] = "West".', node.at, node.end)
    if (found.size > 1) throw new DaxError(`This filter uses columns of ${[...found.keys()].map((id) => this.tableName(id)).join(' and ')}; a filter like this can use one table only. Use FILTER(Table, condition) instead.`, node.at, node.end)
    const [tableId, set] = [...found][0]
    const columns = [...set]
    // Checked once against the table itself, so mistakes show up even when no scan applies it.
    this.expr(node, { ...env, rows: [...env.rows, this.scanRow(this.scan(tableId), tableId, columns, false)] })
    return {
      remove: (preds) => this.removeColumns(preds, tableId, columns),
      add: [{
        tableId,
        columns,
        build: (scan) => this.guarded(() => this.asBool(this.expr(node, { ...env, rows: [...env.rows, this.scanRow(scan, tableId, columns, false)] }))),
      }],
    }
  }

  // ---------------------------------------------------- time intelligence

  private dateColumn(node: Node, env: Env, fn: string): { table: SourceTable; column: Column } {
    const found = this.column(node, env)
    const marked = this.model.dateTables.get(found.table.id)
    if (!marked) {
      throw new DaxError(`${fn}() needs a date table: mark "${found.table.name}" as a date table first (Data model › Mark as Date Table).`, node.at, node.end)
    }
    if (found.column.kind !== 'date' && found.column.kind !== 'datetime') throw new DaxError(`${found.table.name}[${found.column.name}] is not a date column.`, node.at, node.end)
    return found
  }

  /** A date-valued subquery over the dates visible in `env` (only filters on the date table count). */
  private visible(tableId: string, column: string, env: Env, f: (d: Sql) => Sql): Sql {
    const scan = this.scan(tableId)
    const d = sql`CAST(${scan.ref(tableId, column)!.expr} AS DATE)`
    const select = f(d)
    const preds = env.preds.map((pred) => pred.build(scan)).filter((pred): pred is Sql => pred !== null)
    return sql`(SELECT ${select} FROM ${scan.from()} WHERE ${and(preds)})`
  }

  private timeFilter(node: Extract<Node, { k: 'call' }>, env: Env): Modifier {
    const name = node.name
    const args = node.args
    const counts: Record<string, [number, number]> = {
      DATESYTD: [1, 1], DATESQTD: [1, 1], DATESMTD: [1, 1], SAMEPERIODLASTYEAR: [1, 1], DATEADD: [3, 3], DATESBETWEEN: [3, 3],
      PREVIOUSDAY: [1, 1], PREVIOUSMONTH: [1, 1], PREVIOUSQUARTER: [1, 1], PREVIOUSYEAR: [1, 1],
    }
    this.arity(node, ...counts[name])
    const { table, column } = this.dateColumn(args[0], env, name)
    const last = () => this.visible(table.id, column.name, env, (d) => sql`max(${d})`)
    const first = () => this.visible(table.id, column.name, env, (d) => sql`min(${d})`)
    let condition: (r: Sql) => Sql
    const shift = (d: Sql, n: number, unit: string): Sql => {
      const amount = Math.trunc(n)
      if (unit === 'DAY') return sql`CAST(${d} + to_days(CAST(${amount} AS INTEGER)) AS DATE)`
      if (unit === 'YEAR') return sql`CAST(${d} + to_years(CAST(${amount} AS INTEGER)) AS DATE)`
      return sql`CAST(${d} + to_months(CAST(${unit === 'QUARTER' ? amount * 3 : amount} AS INTEGER)) AS DATE)`
    }
    const dateAdd = (n: number, unit: string) => (r: Sql) => {
      const scan = this.scan(table.id)
      const preds = env.preds.map((pred) => pred.build(scan)).filter((pred): pred is Sql => pred !== null)
      const d = sql`CAST(${scan.ref(table.id, column.name)!.expr} AS DATE)`
      const shifted = sql`SELECT ${shift(d, n, unit)} AS "d" FROM ${scan.from()} WHERE ${and(preds)}`
      if (unit === 'DAY') return sql`${r} IN (${shifted})`
      // A whole month (or quarter, year) shifted is the whole target month, even when it has more days:
      // when the last visible day ends its month, the days after the shifted last day up to its month
      // end are added. One IN over one set (no OR) lets the database run it as a single semi-join.
      const q = this.alias('q')
      const end = shift(sql`${q}."m"`, n, unit)
      const extra = sql`SELECT CAST(unnest(generate_series(CAST(${end} AS TIMESTAMP) + INTERVAL 1 DAY, CAST(last_day(${end}) AS TIMESTAMP), INTERVAL 1 DAY)) AS DATE) AS "d"
        FROM (SELECT ${last()} AS "m") AS ${q} WHERE ${q}."m" = last_day(${q}."m")`
      return sql`${r} IN (${shifted} UNION ALL ${extra})`
    }
    switch (name) {
      case 'DATESYTD':
      case 'DATESQTD':
      case 'DATESMTD': {
        const unit = name === 'DATESYTD' ? sql`'year'` : name === 'DATESQTD' ? sql`'quarter'` : sql`'month'`
        condition = (r) => {
          // The days from the period start to the last visible day, as one set (a semi-join).
          const q = this.alias('q')
          return sql`${r} IN (SELECT CAST(unnest(generate_series(CAST(date_trunc(${unit}, ${q}."m") AS TIMESTAMP), CAST(${q}."m" AS TIMESTAMP), INTERVAL 1 DAY)) AS DATE) FROM (SELECT ${last()} AS "m") AS ${q} WHERE ${q}."m" IS NOT NULL)`
        }
        break
      }
      case 'SAMEPERIODLASTYEAR':
        condition = dateAdd(-1, 'YEAR')
        break
      case 'DATEADD': {
        const n = this.constantNumber(args[1])
        const unitNode = args[2]
        const unit = unitNode.k === 'name' && !unitNode.quoted ? unitNode.name.toUpperCase() : ''
        if (!['DAY', 'MONTH', 'QUARTER', 'YEAR'].includes(unit)) throw new DaxError('The interval of DATEADD is DAY, MONTH, QUARTER or YEAR.', unitNode.at, unitNode.end)
        condition = dateAdd(n, unit)
        break
      }
      case 'DATESBETWEEN': {
        const start = this.asDate(this.expr(args[1], env))
        const end = this.asDate(this.expr(args[2], env))
        condition = (r) => sql`((${start}) IS NULL OR ${r} >= ${start}) AND ((${end}) IS NULL OR ${r} <= ${end})`
        break
      }
      case 'PREVIOUSDAY':
        condition = (r) => sql`${r} = CAST(${first()} - INTERVAL 1 DAY AS DATE)`
        break
      case 'PREVIOUSMONTH':
      case 'PREVIOUSQUARTER': {
        const unit = name === 'PREVIOUSMONTH' ? sql`'month'` : sql`'quarter'`
        const months = name === 'PREVIOUSMONTH' ? 1 : 3
        condition = (r) => {
          const start = sql`CAST(date_trunc(${unit}, ${first()}) AS DATE)`
          return sql`(${r} >= CAST(${start} - to_months(CAST(${months} AS INTEGER)) AS DATE) AND ${r} < ${start})`
        }
        break
      }
      default:
        // PREVIOUSYEAR
        condition = (r) => sql`year(${r}) = year(${last()}) - 1`
    }
    const tables = new Set([table.id])
    return {
      remove: (preds) => this.removeTables(preds, tables),
      add: [{
        tableId: table.id,
        columns: [column.name],
        build: (scan) => {
          const ref = scan.ref(table.id, column.name)
          return ref ? condition(sql`CAST(${ref.expr} AS DATE)`) : null
        },
      }],
    }
  }

  private constantNumber(node: Node): number {
    if (node.k === 'num') return node.v
    if (node.k === 'neg' && node.e.k === 'num') return -node.e.v
    throw new DaxError('Expected a whole number here, such as -1.', node.at, node.end)
  }
}

type BinaryCompare = '=' | '==' | '<>' | '<' | '>' | '<=' | '>='

// ------------------------------------------------------ context builders

/** A filter context entry: a model column's key (grouped like a pivot field) equals `value`. */
export function keyPred(tableId: string, column: string, group: Grouping | undefined, value: Sql): Pred {
  return {
    tableId,
    columns: [column],
    build: (scan) => {
      const ref = scan.ref(tableId, column)
      if (!ref) return null
      const key = keyExpression(ref.column, group, scan.alias)
      return sql`${key.expr} IS NOT DISTINCT FROM ${value}`
    },
  }
}

/** A filter context entry from a pivot filter or slicer on a model column (`filter.column` is ignored). */
export function filterPred(tableId: string, column: string, filter: Filter): Pred {
  return {
    tableId,
    columns: [column],
    build: (scan) => {
      const ref = scan.ref(tableId, column)
      if (!ref) return null
      return filterSql({ ...filter, column: ref.column.name }, [ref.column], scan.alias)
    },
  }
}

/** A filter context entry: the column is one of these values (CUBEVALUE members, MEASURE() filters). */
export function valuesPred(tableId: string, column: string, values: readonly CellScalar[]): Pred {
  return filterPred(tableId, column, { column, op: 'in', values: [...values] })
}

/** A column filter given by names, as cells give them: `table[column]` is one of `values`. */
export interface MeasureFilter {
  table: string
  column: string
  values: readonly CellScalar[]
}

/**
 * The filter context of column filters named by table and column (=MEASURE, =CUBEVALUE).
 * Values arrive as typed in cells and are converted to the column's kind of key.
 * Throws an Error with a message for an unknown table or column.
 */
export function columnFilterPreds(tables: readonly SourceTable[], filters: readonly MeasureFilter[]): Pred[] {
  return filters.map((filter) => {
    const table = tables.find((t) => t.name === filter.table) ?? tables.find((t) => t.name.toLowerCase() === filter.table.toLowerCase())
    if (!table) throw new Error(`There is no table named "${filter.table}".`)
    const column = table.columns.find((c) => c.name === filter.column) ?? table.columns.find((c) => c.name.toLowerCase() === filter.column.toLowerCase())
    if (!column) throw new Error(`"${table.name}" has no column "${filter.column}".`)
    const values = filter.values.map((value): CellScalar => {
      if (value === null) return null
      if (column.kind === 'number') {
        const n = typeof value === 'number' ? value : Number(String(value).trim())
        return Number.isFinite(n) ? n : String(value)
      }
      if (column.kind === 'boolean') return typeof value === 'boolean' ? value : String(value).toLowerCase() === 'true'
      // A date cell holds a serial number; date keys are ISO days.
      if (column.kind === 'date' && typeof value === 'number' && Number.isFinite(value)) return new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86_400_000).toISOString().slice(0, 10)
      return String(value)
    })
    return valuesPred(table.id, column.name, values)
  })
}

/** Why a measure does not compile, with where, or null. */
export function daxProblem(model: DaxModel, measure: Measure): { message: string; at: number; end: number } | null {
  try {
    new DaxCompiler(model).measureSql(measure)
    return null
  } catch (error) {
    if (error instanceof DaxError) return { message: error.message, at: error.at, end: error.end }
    return { message: error instanceof Error ? error.message : String(error), at: 0, end: measure.expression.length }
  }
}

/** The ids of the measures each measure refers to, directly or through others. */
export function measureDependencies(measures: readonly Measure[]): Map<string, Set<string>> {
  const direct = new Map<string, Set<string>>()
  const byName = new Map(measures.map((measure) => [measure.name.toLowerCase(), measure.id]))
  for (const measure of measures) {
    const refs = new Set<string>()
    try {
      const visit = (node: Node) => {
        if (node.k === 'col' && !node.table) {
          const id = byName.get(node.name.toLowerCase())
          if (id) refs.add(id)
        } else if (node.k === 'call') node.args.forEach(visit)
        else if (node.k === 'bin') {
          visit(node.l)
          visit(node.r)
        } else if (node.k === 'neg' || node.k === 'not') visit(node.e)
      }
      visit(parse(measure.expression))
    } catch {
      // A measure that does not parse refers to nothing.
    }
    direct.set(measure.id, refs)
  }
  const out = new Map<string, Set<string>>()
  for (const measure of measures) {
    const seen = new Set<string>()
    const stack = [...(direct.get(measure.id) ?? [])]
    while (stack.length) {
      const id = stack.pop()!
      if (seen.has(id)) continue
      seen.add(id)
      stack.push(...(direct.get(id) ?? []))
    }
    out.set(measure.id, seen)
  }
  return out
}
