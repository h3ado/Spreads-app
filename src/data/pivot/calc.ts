/**
 * Calculated fields and calculated items of a pivot table: a strict parser for Excel's
 * small formula language and its compilation to SQL. Pure.
 *
 *   Margin  = Revenue - Cost
 *   Per unit = IF(Units > 0, Revenue / Units, 0)
 *   N+S     = North + South            (a calculated item of the Region field)
 *
 * Grammar (Excel's precedence, lowest first): comparisons `= <> < > <= >=`, `+ -`,
 * `* /`, `^` (left to right, as in Excel), postfix `%`, unary `- +`. Operands are number
 * literals, TRUE/FALSE, names (a bare name or a 'quoted name' with '' for a quote) and
 * the functions IF, AND, OR, NOT, ROUND, ABS, MIN, MAX. Text, references to cells,
 * arrays and every other function are refused.
 *
 * Nothing typed becomes SQL text: a function name only selects SQL written here, a name
 * must match an existing field (calculated fields; it is then quoted) or becomes a bound
 * parameter (calculated items compare item labels), and a number is a bound parameter.
 *
 * Errors follow Excel: a division by zero (and any other non-finite result) is NaN in
 * SQL, which arithmetic carries along and every function passes through; the layout
 * shows it as #DIV/0!.
 */
import type { Column } from '../model'
import type { CompiledMeasure } from '../model/measures'
import { ident, join, type Sql, sql } from '../db/sql'
import type { CalculatedField, CalculatedItem } from './model'

export class CalcError extends Error {}

export type CalcOp = '+' | '-' | '*' | '/' | '^' | '=' | '<>' | '<' | '>' | '<=' | '>='

export type CalcNode =
  | { k: 'num'; v: number }
  | { k: 'ref'; name: string }
  | { k: 'neg'; e: CalcNode }
  | { k: 'pct'; e: CalcNode }
  | { k: 'bin'; op: CalcOp; l: CalcNode; r: CalcNode }
  | { k: 'call'; name: CalcFunction; args: CalcNode[] }

export const CALC_FUNCTIONS = ['IF', 'AND', 'OR', 'NOT', 'ROUND', 'ABS', 'MIN', 'MAX'] as const
export type CalcFunction = typeof CALC_FUNCTIONS[number]

const ARITY: Record<CalcFunction, [number, number]> = {
  IF: [2, 3], AND: [1, 30], OR: [1, 30], NOT: [1, 1], ROUND: [1, 2], ABS: [1, 1], MIN: [1, 30], MAX: [1, 30],
}

/** Longest formula accepted, and deepest nesting. */
export const MAX_FORMULA_LENGTH = 2000
const MAX_DEPTH = 60

type Token =
  | { t: 'num'; v: number; at: number }
  | { t: 'name'; v: string; quoted: boolean; at: number }
  | { t: 'op'; v: string; at: number }
  | { t: 'end'; at: number }

/** Characters a bare name may start with / continue with (letters of any script, `_`, and `.` inside). */
const NAME_START = /[\p{L}_\\]/u
const NAME_PART = /[\p{L}\p{N}_.\\]/u

function tokenize(text: string): Token[] {
  const tokens: Token[] = []
  let i = 0
  while (i < text.length) {
    const ch = text[i]
    if (/\s/.test(ch)) {
      i++
      continue
    }
    const at = i
    if (/[0-9.]/.test(ch)) {
      const match = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/.exec(text.slice(i))
      if (!match) throw new CalcError(`Unexpected "${ch}" at position ${i + 1}.`)
      const value = Number(match[0])
      if (!Number.isFinite(value)) throw new CalcError(`The number ${match[0]} is too large.`)
      tokens.push({ t: 'num', v: value, at })
      i += match[0].length
      continue
    }
    if (ch === "'") {
      let name = ''
      i++
      for (;;) {
        if (i >= text.length) throw new CalcError('A quoted name is missing its closing quote (\').')
        if (text[i] === "'") {
          if (text[i + 1] === "'") {
            name += "'"
            i += 2
            continue
          }
          i++
          break
        }
        name += text[i++]
      }
      if (!name.trim()) throw new CalcError('A quoted name cannot be empty.')
      tokens.push({ t: 'name', v: name, quoted: true, at })
      continue
    }
    if (NAME_START.test(ch)) {
      let name = ch
      i++
      while (i < text.length && NAME_PART.test(text[i])) name += text[i++]
      tokens.push({ t: 'name', v: name, quoted: false, at })
      continue
    }
    const two = text.slice(i, i + 2)
    if (two === '<>' || two === '<=' || two === '>=') {
      tokens.push({ t: 'op', v: two, at })
      i += 2
      continue
    }
    if ('+-*/^%=<>(),'.includes(ch)) {
      tokens.push({ t: 'op', v: ch, at })
      i++
      continue
    }
    if (ch === '"') throw new CalcError('Text is not allowed in this formula; use numbers and field names only.')
    if (ch === '&') throw new CalcError('Joining text with & is not allowed in this formula.')
    if (ch === '!' || ch === '$' || ch === '[' || ch === ']' || ch === '{' || ch === '}' || ch === ':' || ch === ';') {
      throw new CalcError(`"${ch}" is not allowed here: refer to fields by name (put names with spaces in single quotes, e.g. 'Unit Price').`)
    }
    throw new CalcError(`Unexpected "${ch}" at position ${i + 1}.`)
  }
  tokens.push({ t: 'end', at: text.length })
  return tokens
}

/**
 * Parses a formula. `resolve` maps a name to the canonical name it refers to, or throws
 * a CalcError (an unknown field).
 */
export function parseCalc(formula: string, resolve: (name: string) => string): CalcNode {
  if (typeof formula !== 'string') throw new CalcError('The formula is missing.')
  if (formula.length > MAX_FORMULA_LENGTH) throw new CalcError(`The formula is longer than ${MAX_FORMULA_LENGTH} characters.`)
  const text = formula.trim().replace(/^=/, '')
  if (!text.trim()) throw new CalcError('Type a formula, such as = Revenue - Cost.')
  const tokens = tokenize(text)
  let pos = 0
  let depth = 0
  const peek = () => tokens[pos]
  const isOp = (value: string) => {
    const token = tokens[pos]
    return token.t === 'op' && token.v === value
  }
  const expect = (value: string) => {
    if (!isOp(value)) throw new CalcError(`Expected "${value}" at position ${peek().at + 1}.`)
    pos++
  }
  const nest = <T>(work: () => T): T => {
    if (++depth > MAX_DEPTH) throw new CalcError('The formula is nested too deeply.')
    try {
      return work()
    } finally {
      depth--
    }
  }

  const comparison = (): CalcNode => {
    let left = additive()
    for (;;) {
      const token = peek()
      if (token.t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(token.v)) {
        pos++
        left = { k: 'bin', op: token.v as CalcOp, l: left, r: additive() }
      } else return left
    }
  }
  const additive = (): CalcNode => {
    let left = multiplicative()
    while (isOp('+') || isOp('-')) {
      const op = (peek() as { v: string }).v as CalcOp
      pos++
      left = { k: 'bin', op, l: left, r: multiplicative() }
    }
    return left
  }
  const multiplicative = (): CalcNode => {
    let left = power()
    while (isOp('*') || isOp('/')) {
      const op = (peek() as { v: string }).v as CalcOp
      pos++
      left = { k: 'bin', op, l: left, r: power() }
    }
    return left
  }
  const power = (): CalcNode => {
    let left = percent()
    while (isOp('^')) {
      pos++
      left = { k: 'bin', op: '^', l: left, r: percent() }
    }
    return left
  }
  const percent = (): CalcNode => {
    let node = unary()
    while (isOp('%')) {
      pos++
      node = { k: 'pct', e: node }
    }
    return node
  }
  const unary = (): CalcNode => nest(() => {
    if (isOp('-')) {
      pos++
      return { k: 'neg', e: unary() }
    }
    if (isOp('+')) {
      pos++
      return unary()
    }
    return primary()
  })
  const primary = (): CalcNode => {
    const token = peek()
    if (token.t === 'num') {
      pos++
      return { k: 'num', v: token.v }
    }
    if (token.t === 'op' && token.v === '(') {
      pos++
      const inner = nest(comparison)
      expect(')')
      return inner
    }
    if (token.t === 'name') {
      pos++
      if (!token.quoted && isOp('(')) {
        const upper = token.v.toUpperCase() as CalcFunction
        if (!CALC_FUNCTIONS.includes(upper)) {
          throw new CalcError(`${token.v} is not a function you can use here. Use ${CALC_FUNCTIONS.join(', ')}.`)
        }
        pos++
        const args: CalcNode[] = []
        if (!isOp(')')) {
          for (;;) {
            args.push(nest(comparison))
            if (isOp(',')) {
              pos++
              continue
            }
            break
          }
        }
        expect(')')
        const [min, max] = ARITY[upper]
        if (args.length < min || args.length > max) {
          throw new CalcError(min === max ? `${upper} takes ${min} argument${min === 1 ? '' : 's'}.` : `${upper} takes ${min} to ${max} arguments.`)
        }
        if (upper === 'ROUND' && args[1] && !isWholeLiteral(args[1])) throw new CalcError('ROUND needs a whole number of digits, such as ROUND(Margin, 2).')
        return { k: 'call', name: upper, args }
      }
      if (!token.quoted && /^(TRUE|FALSE)$/i.test(token.v)) return { k: 'num', v: /^TRUE$/i.test(token.v) ? 1 : 0 }
      return { k: 'ref', name: resolve(token.v) }
    }
    if (token.t === 'end') throw new CalcError('The formula ends too early.')
    throw new CalcError(`Unexpected "${token.v}" at position ${token.at + 1}.`)
  }

  const tree = comparison()
  if (peek().t !== 'end') {
    const token = peek() as Exclude<Token, { t: 'end' }>
    throw new CalcError(`Unexpected "${token.t === 'num' ? token.v : token.v}" at position ${token.at + 1}.`)
  }
  return tree
}

function isWholeLiteral(node: CalcNode): boolean {
  if (node.k === 'neg') return isWholeLiteral(node.e)
  return node.k === 'num' && Number.isInteger(node.v) && Math.abs(node.v) <= 15
}

/** Every name a formula refers to, in order of first use. */
export function refsOf(node: CalcNode, out: string[] = []): string[] {
  switch (node.k) {
    case 'ref':
      if (!out.includes(node.name)) out.push(node.name)
      break
    case 'neg':
    case 'pct':
      refsOf(node.e, out)
      break
    case 'bin':
      refsOf(node.l, out)
      refsOf(node.r, out)
      break
    case 'call':
      node.args.forEach((arg) => refsOf(arg, out))
      break
  }
  return out
}

// ------------------------------------------------------------------ to SQL

const NAN = sql`CAST('NaN' AS DOUBLE)`
const bad = (x: Sql) => sql`NOT isfinite(${x})`
const truth = (x: Sql) => sql`(${x}) <> 0`
const bool = (condition: Sql, operands: Sql[]) => sql`(CASE WHEN ${join(operands.map(bad), sql` OR `)} THEN ${NAN} WHEN ${condition} THEN CAST(1 AS DOUBLE) ELSE CAST(0 AS DOUBLE) END)`
const COMPARE: Partial<Record<CalcOp, Sql>> = { '=': sql`=`, '<>': sql`<>`, '<': sql`<`, '>': sql`>`, '<=': sql`<=`, '>=': sql`>=` }

/** SQL for a parsed formula (a DOUBLE; NaN or ±Infinity for an error). `ref` gives the SQL of a name. */
export function calcSql(node: CalcNode, ref: (name: string) => Sql): Sql {
  const go = (n: CalcNode): Sql => calcSql(n, ref)
  switch (node.k) {
    case 'num':
      return sql`CAST(${node.v} AS DOUBLE)`
    case 'ref':
      return sql`CAST(${ref(node.name)} AS DOUBLE)`
    case 'neg':
      return sql`(-(${go(node.e)}))`
    case 'pct':
      return sql`((${go(node.e)}) / 100)`
    case 'bin': {
      const l = go(node.l)
      const r = go(node.r)
      switch (node.op) {
        case '+':
          return sql`(${l} + ${r})`
        case '-':
          return sql`(${l} - ${r})`
        case '*':
          return sql`(${l} * ${r})`
        case '/':
          return sql`(CASE WHEN ${r} = 0 THEN ${NAN} ELSE ${l} / ${r} END)`
        case '^':
          // 0^0 and 0^-n are errors in Excel too.
          return sql`(CASE WHEN ${l} = 0 AND ${r} <= 0 THEN ${NAN} ELSE pow(${l}, ${r}) END)`
        default:
          return bool(sql`${l} ${COMPARE[node.op]!} ${r}`, [l, r])
      }
    }
    case 'call': {
      const args = node.args.map(go)
      switch (node.name) {
        case 'IF':
          return sql`(CASE WHEN ${bad(args[0])} THEN ${args[0]} WHEN ${truth(args[0])} THEN ${args[1]} ELSE ${args[2] ?? sql`CAST(0 AS DOUBLE)`} END)`
        case 'AND':
          return bool(join(args.map(truth), sql` AND `), args)
        case 'OR':
          return bool(join(args.map(truth), sql` OR `), args)
        case 'NOT':
          return bool(sql`(${args[0]}) = 0`, args)
        case 'ROUND': {
          const digits = node.args[1] ? literalOf(node.args[1]) : 0
          // Excel rounds halves away from zero; so does DuckDB's round on DOUBLE.
          return sql`round(${args[0]}, CAST(${digits} AS INTEGER))`
        }
        case 'ABS':
          return sql`abs(${args[0]})`
        case 'MIN':
        case 'MAX': {
          const pick = node.name === 'MIN' ? sql`least` : sql`greatest`
          if (args.length === 1) return args[0]
          const firstBad = args.map((arg) => sql`WHEN ${bad(arg)} THEN ${arg}`)
          return sql`(CASE ${join(firstBad, sql` `)} ELSE ${pick}(${join(args)}) END)`
        }
      }
    }
  }
}

function literalOf(node: CalcNode): number {
  if (node.k === 'neg') return -literalOf(node.e)
  return node.k === 'num' ? node.v : 0
}

// --------------------------------------------------------- calculated fields

/** Folds a name for comparison the way Excel does (case-insensitive). */
const fold = (name: string) => name.trim().toLowerCase()

/** Why a calculated field's name cannot be used, or null. */
export function calculatedFieldNameProblem(name: string, columns: readonly Column[], others: readonly CalculatedField[]): string | null {
  const trimmed = name.trim()
  if (!trimmed) return 'Give the calculated field a name.'
  if (trimmed.length > 255) return 'The name is longer than 255 characters.'
  // eslint-disable-next-line no-control-regex
  if (/[\u0000-\u001f\u007f]/.test(trimmed)) return 'The name cannot contain control characters.'
  if (/^(TRUE|FALSE)$/i.test(trimmed) || CALC_FUNCTIONS.includes(trimmed.toUpperCase() as CalcFunction)) return `"${trimmed}" is a reserved word; choose another name.`
  if (columns.some((column) => fold(column.name) === fold(trimmed))) return `The PivotTable field name "${trimmed}" already exists. Choose another name.`
  if (others.some((other) => fold(other.name) === fold(trimmed))) return `A calculated field named "${trimmed}" already exists.`
  return null
}

/** How a name is written in a formula: bare when it can be, else in single quotes. */
export function formulaName(name: string): string {
  return /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) && !/^(TRUE|FALSE)$/i.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

/**
 * Compiles a pivot's calculated field into the same shape as a data-model measure: one
 * SUM term per source field it uses (directly or through other calculated fields), and
 * the formula over those sums. Blank sums count as 0, as in Excel.
 */
export function compileCalculatedField(name: string, fields: readonly CalculatedField[], columns: readonly Column[]): CompiledMeasure {
  const byName = new Map(fields.map((field) => [fold(field.name), field]))
  const field = byName.get(fold(name))
  if (!field) throw new CalcError(`The calculated field "${name}" was deleted.`)
  const sources: string[] = []

  const expand = (current: CalculatedField, stack: string[]): CalcNode => {
    let tree: CalcNode
    try {
      tree = parseCalc(current.formula, (ref) => {
        const column = columns.find((candidate) => candidate.name === ref) ?? columns.find((candidate) => fold(candidate.name) === fold(ref))
        if (column) return `c:${column.name}`
        const other = byName.get(fold(ref))
        if (other) return `f:${other.name}`
        throw new CalcError(`"${ref}" is not a field of this PivotTable.`)
      })
    } catch (error) {
      if (stack.length > 1 && error instanceof CalcError) throw new CalcError(`The calculated field "${current.name}" has an error: ${error.message}`)
      throw error
    }
    const replace = (node: CalcNode): CalcNode => {
      switch (node.k) {
        case 'ref': {
          if (node.name.startsWith('c:')) {
            const column = node.name.slice(2)
            if (!sources.includes(column)) sources.push(column)
            return node
          }
          const other = byName.get(fold(node.name.slice(2)))!
          if (stack.includes(fold(other.name))) throw new CalcError(`The calculated field "${other.name}" refers to itself (${[...stack.map((n) => byName.get(n)?.name ?? n), other.name].join(' → ')}).`)
          if (stack.length > 20) throw new CalcError('Calculated fields refer to each other too deeply.')
          return expand(other, [...stack, fold(other.name)])
        }
        case 'neg':
        case 'pct':
          return { ...node, e: replace(node.e) }
        case 'bin':
          return { ...node, l: replace(node.l), r: replace(node.r) }
        case 'call':
          return { ...node, args: node.args.map(replace) }
        default:
          return node
      }
    }
    return replace(tree)
  }

  const tree = expand(field, [fold(field.name)])
  const kinds = new Map(columns.map((column) => [column.name, column.kind]))
  return {
    terms: sources.map((column) => {
      const col = sql`s.${ident(column)}`
      const kind = kinds.get(column)
      return { aggregate: 'sum' as const, input: kind === 'number' || kind === 'boolean' ? sql`CAST(${col} AS DOUBLE)` : sql`TRY_CAST(${col} AS DOUBLE)` }
    }),
    fields: [...sources],
    combine(termColumns) {
      if (termColumns.length !== sources.length) throw new Error('Wrong number of term columns.')
      return sql`CAST(${calcSql(tree, (ref) => sql`COALESCE(${ident(termColumns[sources.indexOf(ref.slice(2))])}, 0)`)} AS DOUBLE)`
    },
  }
}

/** Checks a calculated field against the source; the message for the user, or null. */
export function calculatedFieldProblem(field: CalculatedField, columns: readonly Column[], others: readonly CalculatedField[]): string | null {
  const nameProblem = calculatedFieldNameProblem(field.name, columns, others)
  if (nameProblem) return nameProblem
  try {
    const compiled = compileCalculatedField(field.name, [...others, field], columns)
    compiled.combine(compiled.terms.map((_, i) => `t${i}`))
    return null
  } catch (error) {
    return error instanceof Error ? error.message : String(error)
  }
}

// ---------------------------------------------------------- calculated items

/** A calculated item's formula, parsed: every name is an item of the item's own field. */
export function parseCalculatedItem(item: Pick<CalculatedItem, 'formula'>): CalcNode {
  return parseCalc(item.formula, (name) => name)
}

/** Why a calculated item cannot be used, or null. `items` are the field's existing item labels, when known. */
export function calculatedItemProblem(item: CalculatedItem, others: readonly CalculatedItem[], items?: readonly string[]): string | null {
  const name = item.name.trim()
  if (!name) return 'Give the calculated item a name.'
  if (name.length > 255) return 'The name is longer than 255 characters.'
  // eslint-disable-next-line no-control-regex
  if (/[\u0000-\u001f\u007f]/.test(name)) return 'The name cannot contain control characters.'
  if (others.some((other) => fold(other.field) === fold(item.field) && fold(other.name) === fold(name))) return `A calculated item named "${name}" already exists in ${item.field}.`
  if (items?.some((existing) => fold(existing) === fold(name))) return `The item name "${name}" already exists in ${item.field}. Choose another name.`
  let tree: CalcNode
  try {
    tree = parseCalculatedItem(item)
  } catch (error) {
    return error instanceof Error ? error.message : String(error)
  }
  if (refsOf(tree).some((ref) => fold(ref) === fold(name))) return 'A calculated item cannot refer to itself.'
  if (items) {
    const unknown = refsOf(tree).find((ref) => !items.some((existing) => fold(existing) === fold(ref)) && !others.some((other) => fold(other.field) === fold(item.field) && fold(other.name) === fold(ref)))
    if (unknown) return `"${unknown}" is not an item of ${item.field}.`
  }
  return null
}
