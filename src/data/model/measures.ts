/**
 * Measures: named calculations over aggregates, compiled to SQL. Pure.
 *
 *   Margin = SUM([Profit]) / SUM([Revenue])
 *   Avg price = AVERAGE(Price)
 *   Distinct customers = DISTINCTCOUNT(Customers[CustomerId])
 *   Share = DIVIDE([Margin], 2) * 100        -- [Margin] outside an aggregate is another measure
 *
 * The language is the query editor's expression language (src/query/expr.ts) with
 * aggregate functions on top. Inside an aggregate, names are columns: `[Column]` or
 * a bare name is a column of the measure's own table, `Table[Column]` a column of a
 * related table. Outside an aggregate, `[Name]` is another measure. As there, a
 * function name only selects SQL written in this file or in expr.ts, a column becomes
 * a quoted name and a value a bound parameter: nothing typed becomes statement text.
 *
 * A measure compiles to a list of terms (one aggregate over one row-level input each)
 * and a combining expression over the aggregated terms. The pivot query aggregates
 * the terms in its grouping query and evaluates the combination one level up.
 */
import { asNumber, compileNode, ExprError, type Node, parse } from '../../query/expr'
import type { Sql } from '../db/sql'
import { sql } from '../db/sql'
import type { Column } from '../model'
import type { Aggregate } from '../pivot/model'
import type { ModelField } from './joins'
import type { Measure } from './types'

/** Aggregate functions of the measure language and what each computes; `rows` counts rows. */
export const MEASURE_FUNCTIONS: Record<string, Aggregate | 'rows'> = {
  SUM: 'sum',
  AVERAGE: 'average',
  AVG: 'average',
  MIN: 'min',
  MAX: 'max',
  COUNT: 'count',
  COUNTA: 'count',
  DISTINCTCOUNT: 'countDistinct',
  MEDIAN: 'median',
  STDEV: 'stdDev',
  'STDEV.S': 'stdDev',
  VAR: 'variance',
  'VAR.S': 'variance',
  PRODUCT: 'product',
  COUNTROWS: 'rows',
}

export interface MeasureTerm {
  aggregate: Aggregate
  /** Row-level input, over the pivot relation's columns (named by field). */
  input: Sql
}

export interface CompiledMeasure {
  terms: MeasureTerm[]
  /** Field names the inputs read, so the pivot joins their tables. */
  fields: string[]
  /** The measure as a DOUBLE, given the names of the columns that hold each aggregated term. */
  combine(termColumns: readonly string[]): Sql
}

export interface MeasureContext {
  measures: readonly Measure[]
  /** The field for a column reference in a measure of `homeTableId`. Throws when it cannot be used. */
  resolve(homeTableId: string, ref: { table?: string; column: string }): ModelField
}

const PLACEHOLDER = '\u0001term'

function aggregateOf(node: Node): Aggregate | 'rows' | null {
  if (node.k !== 'call') return null
  const kind = MEASURE_FUNCTIONS[node.name.toUpperCase()]
  if (!kind) return null
  // MIN(a, b) and MAX(a, b) with several arguments are the scalar functions.
  if ((kind === 'min' || kind === 'max') && node.args.length !== 1) return null
  return kind
}

function map(node: Node, f: (node: Node) => Node): Node {
  switch (node.k) {
    case 'call': return { ...node, args: node.args.map(f) }
    case 'neg':
    case 'not': return { ...node, e: f(node.e) }
    case 'bin': return { ...node, l: f(node.l), r: f(node.r) }
    case 'if': return { ...node, c: f(node.c), t: f(node.t), e: f(node.e) }
    default: return node
  }
}

/** Compiles a measure for a pivot. Throws an `ExprError` with a message for the user. */
export function compileMeasure(measure: Measure, context: MeasureContext): CompiledMeasure {
  const terms: MeasureTerm[] = []
  const fields = new Set<string>()

  const message = (error: unknown) => (error instanceof Error ? error.message : String(error))

  /** A row-level expression inside an aggregate: columns become pivot fields. */
  const rowLevel = (node: Node, homeTableId: string, used: Map<string, Column>): Node => {
    if (node.k === 'call' && aggregateOf(node)) {
      throw new ExprError(`${node.name.toUpperCase()}() cannot be used inside another aggregate.`)
    }
    if (node.k === 'col') {
      let field: ModelField
      try {
        field = context.resolve(homeTableId, { table: node.table, column: node.name })
      } catch (error) {
        // `Table.Column` typed as one word means Table[Column].
        const dot = node.table ? -1 : node.name.indexOf('.')
        if (dot <= 0) throw new ExprError(message(error))
        try {
          field = context.resolve(homeTableId, { table: node.name.slice(0, dot), column: node.name.slice(dot + 1) })
        } catch {
          throw new ExprError(message(error))
        }
      }
      used.set(field.field, { ...field.column, name: field.field })
      fields.add(field.field)
      return { k: 'col', name: field.field }
    }
    return map(node, (child) => rowLevel(child, homeTableId, used))
  }

  const outer = (node: Node, homeTableId: string, stack: string[]): Node => {
    const kind = aggregateOf(node)
    if (kind && node.k === 'call') {
      if (kind === 'rows') {
        if (node.args.length > 1 || (node.args[0] && node.args[0].k !== 'col')) throw new ExprError('COUNTROWS() takes no argument, or the name of a table.')
        terms.push({ aggregate: 'count', input: sql`1` })
      } else {
        if (node.args.length !== 1) throw new ExprError(`${node.name.toUpperCase()}() takes one argument (a column or a row-level expression).`)
        const used = new Map<string, Column>()
        const input = compileNode(rowLevel(node.args[0], homeTableId, used), [...used.values()])
        const counting = kind === 'count' || kind === 'countDistinct'
        terms.push({ aggregate: kind, input: counting ? input.sql : asNumber(input) })
      }
      return { k: 'col', name: `${PLACEHOLDER}${terms.length - 1}` }
    }
    if (node.k === 'call' && node.name.toUpperCase() === 'DIVIDE') {
      if (node.args.length < 2 || node.args.length > 3) throw new ExprError('DIVIDE() takes 2 or 3 arguments: DIVIDE(numerator, denominator, [if zero]).')
      const [a, b, alternative] = node.args.map((arg) => outer(arg, homeTableId, stack))
      return { k: 'if', c: { k: 'bin', op: '<>', l: b, r: { k: 'num', v: 0 } }, t: { k: 'bin', op: '/', l: a, r: b }, e: alternative ?? { k: 'null' } }
    }
    if (node.k === 'col') {
      if (node.table) throw new ExprError(`${node.table}[${node.name}] is a column; put it inside an aggregate such as SUM(${node.table}[${node.name}]).`)
      const other = context.measures.find((candidate) => candidate.name === node.name) ?? context.measures.find((candidate) => candidate.name.toLowerCase() === node.name.toLowerCase())
      if (!other) throw new ExprError(`[${node.name}] is not a measure. A column must be inside an aggregate, e.g. SUM([${node.name}]).`)
      if (stack.includes(other.id)) throw new ExprError(`The measure "${other.name}" refers to itself (${[...stack.map((id) => context.measures.find((m) => m.id === id)?.name ?? '?'), other.name].join(' → ')}).`)
      if (stack.length > 20) throw new ExprError('Measures refer to each other too deeply.')
      let tree: Node
      try {
        tree = parse(other.expression)
      } catch (error) {
        throw new ExprError(`The measure "${other.name}" has an error: ${message(error)}`)
      }
      return outer(tree, other.tableId, [...stack, other.id])
    }
    return map(node, (child) => outer(child, homeTableId, stack))
  }

  const tree = outer(parse(measure.expression), measure.tableId, [measure.id])
  if (terms.length === 0) throw new ExprError('A measure needs at least one aggregate, such as SUM([Amount]) or COUNTROWS().')

  return {
    terms,
    fields: [...fields],
    combine(termColumns) {
      if (termColumns.length !== terms.length) throw new Error('Wrong number of term columns.')
      const rename = (node: Node): Node => {
        if (node.k === 'col' && node.name.startsWith(PLACEHOLDER)) return { k: 'col', name: termColumns[Number(node.name.slice(PLACEHOLDER.length))] }
        return map(node, rename)
      }
      const columns: Column[] = termColumns.map((name) => ({ name, type: 'DOUBLE', kind: 'number' }))
      return sql`CAST(${asNumber(compileNode(rename(tree), columns))} AS DOUBLE)`
    },
  }
}

/** Checks a measure; the message for the user, or null when it compiles. */
export function measureProblem(measure: Measure, context: MeasureContext): string | null {
  try {
    const compiled = compileMeasure(measure, context)
    // Building the combination checks the outer expression's functions and types too.
    compiled.combine(compiled.terms.map((_, i) => `t${i}`))
    return null
  } catch (error) {
    if (error instanceof ExprError) return error.message
    return error instanceof Error ? error.message : String(error)
  }
}
