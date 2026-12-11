/**
 * The custom-column expression language: a small, safe language compiled to SQL.
 *
 *   if [Qty] > 10 then [Price] * 0.9 else [Price]
 *   UPPER(LEFT([Region], 3)) & "-" & TEXT(YEAR([Day]))
 *
 * - Columns: `[Name]` (a `]` inside the name is written `]]`), or a bare name when
 *   a column has it.
 * - Values: numbers, "text" (`""` for a quote), true, false, null.
 * - Operators: + - * / ^, & (join text), = <> < <= > >=, and, or, not.
 * - `if … then … else …`, and the functions in `FUNCTIONS` below.
 *
 * Nothing a user writes becomes statement text: a column becomes a quoted name,
 * a value becomes a bound parameter, and a function name only selects one of the
 * fragments written here. An unknown function is an error, so no other database
 * function can be reached.
 */
import type { Column } from '../data/model'
import { ident, join, type Sql, sql } from '../data/db/sql'

export type ExprType = 'number' | 'text' | 'boolean' | 'date' | 'datetime' | 'null' | 'other'

export type Node =
  | { k: 'num'; v: number }
  | { k: 'str'; v: string }
  | { k: 'bool'; v: boolean }
  | { k: 'null' }
  /** `table` is set for `Table[Column]`, which only measures (src/data/model/measures.ts) accept. */
  | { k: 'col'; name: string; table?: string }
  | { k: 'call'; name: string; args: Node[] }
  | { k: 'neg'; e: Node }
  | { k: 'not'; e: Node }
  | { k: 'bin'; op: string; l: Node; r: Node }
  | { k: 'if'; c: Node; t: Node; e: Node }

export class ExprError extends Error {
  constructor(message: string, readonly at?: number) {
    super(message)
    this.name = 'ExprError'
  }
}

interface Token {
  kind: 'num' | 'str' | 'col' | 'word' | 'op' | 'end'
  text: string
  value?: number | string
  at: number
}

const MAX_LENGTH = 10_000
const MAX_DEPTH = 100
const KEYWORDS = new Set(['if', 'then', 'else', 'and', 'or', 'not', 'true', 'false', 'null'])

export function tokenize(source: string): Token[] {
  if (source.length > MAX_LENGTH) throw new ExprError('The expression is too long.')
  const tokens: Token[] = []
  let i = 0
  while (i < source.length) {
    const ch = source[i]
    if (/\s/.test(ch)) {
      i++
      continue
    }
    const at = i
    if (ch === '"') {
      let text = ''
      i++
      for (;;) {
        if (i >= source.length) throw new ExprError('A text value is not closed (missing ").', at)
        if (source[i] === '"') {
          if (source[i + 1] === '"') {
            text += '"'
            i += 2
            continue
          }
          i++
          break
        }
        text += source[i++]
      }
      tokens.push({ kind: 'str', text: source.slice(at, i), value: text, at })
      continue
    }
    if (ch === '[') {
      let name = ''
      i++
      for (;;) {
        if (i >= source.length) throw new ExprError('A column name is not closed (missing ]).', at)
        if (source[i] === ']') {
          if (source[i + 1] === ']') {
            name += ']'
            i += 2
            continue
          }
          i++
          break
        }
        name += source[i++]
      }
      if (!name) throw new ExprError('Empty column name [].', at)
      tokens.push({ kind: 'col', text: source.slice(at, i), value: name, at })
      continue
    }
    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(source[i + 1] ?? ''))) {
      const m = /^(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?/.exec(source.slice(i))!
      i += m[0].length
      if (/[A-Za-z_]/.test(source[i] ?? '')) throw new ExprError(`"${m[0]}${source[i]}" is not a number.`, at)
      tokens.push({ kind: 'num', text: m[0], value: Number(m[0]), at })
      continue
    }
    if (/[\p{L}_]/u.test(ch)) {
      const m = /^[\p{L}_][\p{L}\p{N}_.]*/u.exec(source.slice(i))!
      i += m[0].length
      tokens.push({ kind: 'word', text: m[0], at })
      continue
    }
    const two = source.slice(i, i + 2)
    if (['<=', '>=', '<>', '!=', '=='].includes(two)) {
      tokens.push({ kind: 'op', text: two === '!=' ? '<>' : two === '==' ? '=' : two, at })
      i += 2
      continue
    }
    if ('+-*/^&=<>(),'.includes(ch)) {
      tokens.push({ kind: 'op', text: ch, at })
      i++
      continue
    }
    throw new ExprError(`Unexpected character "${ch}".`, at)
  }
  tokens.push({ kind: 'end', text: '', at: source.length })
  return tokens
}

/** Parses an expression into a syntax tree. Throws an `ExprError`. */
export function parse(source: string): Node {
  if (!source.trim()) throw new ExprError('The expression is empty.')
  const tokens = tokenize(source)
  let pos = 0
  let depth = 0
  const peek = () => tokens[pos]
  const isWord = (word: string) => peek().kind === 'word' && peek().text.toLowerCase() === word
  const isOp = (op: string) => peek().kind === 'op' && peek().text === op
  const expectOp = (op: string) => {
    if (!isOp(op)) throw new ExprError(`Expected "${op}"${peek().kind === 'end' ? ' at the end' : ` before "${peek().text}"`}.`, peek().at)
    pos++
  }
  const expectWord = (word: string) => {
    if (!isWord(word)) throw new ExprError(`Expected "${word}"${peek().kind === 'end' ? ' at the end' : ` before "${peek().text}"`}.`, peek().at)
    pos++
  }
  const deeper = <T>(f: () => T): T => {
    if (++depth > MAX_DEPTH) throw new ExprError('The expression is nested too deeply.')
    try {
      return f()
    } finally {
      depth--
    }
  }

  const expr = (): Node => deeper(() => {
    if (isWord('if') && !(tokens[pos + 1]?.kind === 'op' && tokens[pos + 1].text === '(')) {
      pos++
      const c = expr()
      expectWord('then')
      const t = expr()
      expectWord('else')
      const e = expr()
      return { k: 'if', c, t, e }
    }
    return or()
  })
  const or = (): Node => {
    let l = and()
    while (isWord('or')) {
      pos++
      l = { k: 'bin', op: 'or', l, r: and() }
    }
    return l
  }
  const and = (): Node => {
    let l = not()
    while (isWord('and')) {
      pos++
      l = { k: 'bin', op: 'and', l, r: not() }
    }
    return l
  }
  const not = (): Node => deeper(() => {
    if (isWord('not') && !(tokens[pos + 1]?.kind === 'op' && tokens[pos + 1].text === '(')) {
      pos++
      return { k: 'not', e: not() }
    }
    return compare()
  })
  const compare = (): Node => {
    const l = concat()
    const t = peek()
    if (t.kind === 'op' && ['=', '<>', '<', '<=', '>', '>='].includes(t.text)) {
      pos++
      return { k: 'bin', op: t.text, l, r: concat() }
    }
    return l
  }
  const concat = (): Node => {
    let l = add()
    while (isOp('&')) {
      pos++
      l = { k: 'bin', op: '&', l, r: add() }
    }
    return l
  }
  const add = (): Node => {
    let l = mul()
    while (isOp('+') || isOp('-')) {
      const op = tokens[pos++].text
      l = { k: 'bin', op, l, r: mul() }
    }
    return l
  }
  const mul = (): Node => {
    let l = unary()
    while (isOp('*') || isOp('/')) {
      const op = tokens[pos++].text
      l = { k: 'bin', op, l, r: unary() }
    }
    return l
  }
  const unary = (): Node => deeper(() => {
    if (isOp('-')) {
      pos++
      return { k: 'neg', e: unary() }
    }
    if (isOp('+')) {
      pos++
      return unary()
    }
    return power()
  })
  const power = (): Node => {
    const base = primary()
    if (isOp('^')) {
      pos++
      return { k: 'bin', op: '^', l: base, r: unary() }
    }
    return base
  }
  const primary = (): Node => {
    const t = peek()
    if (t.kind === 'num') {
      pos++
      return { k: 'num', v: t.value as number }
    }
    if (t.kind === 'str') {
      pos++
      return { k: 'str', v: t.value as string }
    }
    if (t.kind === 'col') {
      pos++
      return { k: 'col', name: t.value as string }
    }
    if (isOp('(')) {
      pos++
      const e = expr()
      expectOp(')')
      return e
    }
    if (t.kind === 'word') {
      const lower = t.text.toLowerCase()
      pos++
      if (isOp('(')) {
        pos++
        const args: Node[] = []
        if (!isOp(')')) {
          for (;;) {
            args.push(expr())
            if (isOp(',')) {
              pos++
              continue
            }
            break
          }
        }
        expectOp(')')
        return { k: 'call', name: t.text, args }
      }
      // Table[Column], written without a space between the two.
      const next = peek()
      if (next.kind === 'col' && next.at === t.at + t.text.length) {
        pos++
        return { k: 'col', name: next.value as string, table: t.text }
      }
      if (lower === 'true' || lower === 'false') return { k: 'bool', v: lower === 'true' }
      if (lower === 'null') return { k: 'null' }
      if (KEYWORDS.has(lower)) throw new ExprError(`"${t.text}" cannot be used here.`, t.at)
      return { k: 'col', name: t.text }
    }
    if (t.kind === 'end') throw new ExprError('The expression ends too early.', t.at)
    throw new ExprError(`Unexpected "${t.text}".`, t.at)
  }

  const tree = expr()
  if (peek().kind !== 'end') throw new ExprError(`Unexpected "${peek().text}".`, peek().at)
  return tree
}

// ------------------------------------------------------------------ compiling

export interface Typed {
  sql: Sql
  type: ExprType
}

export function exprTypeOfKind(kind: Column['kind']): ExprType {
  return kind === 'number' || kind === 'text' || kind === 'boolean' || kind === 'date' || kind === 'datetime' ? kind : 'other'
}

/** The fixed SQL type name for an expression type (never text taken from data). */
export function sqlTypeOf(type: ExprType): Sql {
  switch (type) {
    case 'number': return sql`DOUBLE`
    case 'boolean': return sql`BOOLEAN`
    case 'date': return sql`DATE`
    case 'datetime': return sql`TIMESTAMP`
    default: return sql`VARCHAR`
  }
}

export function columnTypeName(type: ExprType): string {
  return sqlTypeOf(type).text
}

const typed = (s: Sql, type: ExprType): Typed => ({ sql: s, type })

/** Text of any value; whole numbers without a trailing ".0". */
export function asText(e: Typed): Sql {
  switch (e.type) {
    case 'text': return e.sql
    case 'null': return sql`CAST(NULL AS VARCHAR)`
    case 'number': return sql`(CASE WHEN ${e.sql} = trunc(${e.sql}) AND abs(${e.sql}) < 1e15 THEN CAST(CAST(${e.sql} AS BIGINT) AS VARCHAR) ELSE CAST(${e.sql} AS VARCHAR) END)`
    case 'boolean': return sql`(CASE WHEN ${e.sql} THEN 'TRUE' WHEN NOT ${e.sql} THEN 'FALSE' END)`
    default: return sql`CAST(${e.sql} AS VARCHAR)`
  }
}

export function asNumber(e: Typed): Sql {
  switch (e.type) {
    case 'number': return e.sql
    case 'null': return sql`CAST(NULL AS DOUBLE)`
    case 'boolean': return sql`CAST(CAST(${e.sql} AS INTEGER) AS DOUBLE)`
    case 'date':
    case 'datetime': throw new ExprError('A date cannot be used as a number here; use YEAR(), MONTH(), DAY() or DAYS().')
    default: return sql`TRY_CAST(${e.sql} AS DOUBLE)`
  }
}

export function asBoolean(e: Typed): Sql {
  switch (e.type) {
    case 'boolean': return e.sql
    case 'null': return sql`CAST(NULL AS BOOLEAN)`
    case 'number': return sql`(${e.sql} <> 0)`
    case 'text': return sql`TRY_CAST(${e.sql} AS BOOLEAN)`
    default: throw new ExprError('This value cannot be used as true/false.')
  }
}

function asDate(e: Typed): Sql {
  switch (e.type) {
    case 'date': return e.sql
    case 'datetime': return sql`CAST(${e.sql} AS DATE)`
    case 'null': return sql`CAST(NULL AS DATE)`
    case 'text': return sql`TRY_CAST(${e.sql} AS DATE)`
    default: throw new ExprError('Expected a date.')
  }
}

function asDateTime(e: Typed): Sql {
  switch (e.type) {
    case 'datetime': return e.sql
    case 'date': return sql`CAST(${e.sql} AS TIMESTAMP)`
    case 'null': return sql`CAST(NULL AS TIMESTAMP)`
    case 'text': return sql`TRY_CAST(${e.sql} AS TIMESTAMP)`
    default: throw new ExprError('Expected a date or date/time.')
  }
}

/** Casts a value to a type, for branches of `if` that must agree. */
function as(e: Typed, type: ExprType): Sql {
  switch (type) {
    case 'number': return asNumber(e)
    case 'boolean': return asBoolean(e)
    case 'date': return asDate(e)
    case 'datetime': return asDateTime(e)
    default: return asText(e)
  }
}

/** The common type of two values (null joins anything). */
function unify(a: ExprType, b: ExprType): ExprType {
  if (a === 'null') return b
  if (b === 'null') return a
  if (a === b) return a
  if ((a === 'date' && b === 'datetime') || (a === 'datetime' && b === 'date')) return 'datetime'
  return 'text'
}

type FunctionSpec = { min: number; max: number; compile: (args: Typed[]) => Typed }

const text1 = (f: (s: Sql) => Sql): FunctionSpec => ({ min: 1, max: 1, compile: ([a]) => typed(f(asText(a)), 'text') })
const num1 = (f: (s: Sql) => Sql): FunctionSpec => ({ min: 1, max: 1, compile: ([a]) => typed(f(asNumber(a)), 'number') })
const datePart = (f: (s: Sql) => Sql): FunctionSpec => ({ min: 1, max: 1, compile: ([a]) => typed(sql`CAST(${f(a.type === 'datetime' ? a.sql : asDate(a))} AS DOUBLE)`, 'number') })
const timePart = (f: (s: Sql) => Sql): FunctionSpec => ({ min: 1, max: 1, compile: ([a]) => typed(sql`CAST(${f(asDateTime(a))} AS DOUBLE)`, 'number') })
const toInt = (s: Sql) => sql`CAST(${s} AS BIGINT)`
const toInt32 = (s: Sql) => sql`CAST(${s} AS INTEGER)`

/** Each name maps to SQL written here. Names are compared without case. */
const FUNCTIONS: Record<string, FunctionSpec> = {
  // text
  UPPER: text1((s) => sql`upper(${s})`),
  LOWER: text1((s) => sql`lower(${s})`),
  PROPER: text1((s) => properSql(s)),
  TRIM: text1((s) => sql`trim(${s})`),
  CLEAN: text1((s) => cleanSql(s)),
  LEN: { min: 1, max: 1, compile: ([a]) => typed(sql`CAST(length(${asText(a)}) AS DOUBLE)`, 'number') },
  LEFT: { min: 1, max: 2, compile: ([a, n]) => typed(sql`left(${asText(a)}, ${n ? toInt(asNumber(n)) : sql`1`})`, 'text') },
  RIGHT: { min: 1, max: 2, compile: ([a, n]) => typed(sql`right(${asText(a)}, ${n ? toInt(asNumber(n)) : sql`1`})`, 'text') },
  MID: { min: 3, max: 3, compile: ([a, s, n]) => typed(sql`substr(${asText(a)}, ${toInt(asNumber(s))}, ${toInt(asNumber(n))})`, 'text') },
  FIND: { min: 2, max: 2, compile: ([needle, hay]) => typed(sql`CAST(strpos(${asText(hay)}, ${asText(needle)}) AS DOUBLE)`, 'number') },
  CONTAINS: { min: 2, max: 2, compile: ([a, b]) => typed(sql`contains(${asText(a)}, ${asText(b)})`, 'boolean') },
  STARTSWITH: { min: 2, max: 2, compile: ([a, b]) => typed(sql`starts_with(${asText(a)}, ${asText(b)})`, 'boolean') },
  ENDSWITH: { min: 2, max: 2, compile: ([a, b]) => typed(sql`ends_with(${asText(a)}, ${asText(b)})`, 'boolean') },
  SUBSTITUTE: { min: 3, max: 3, compile: ([a, b, c]) => typed(sql`replace(${asText(a)}, ${asText(b)}, ${asText(c)})`, 'text') },
  CONCAT: { min: 1, max: 50, compile: (args) => typed(sql`concat(${join(args.map(asText))})`, 'text') },
  TEXT: { min: 1, max: 1, compile: ([a]) => typed(asText(a), 'text') },
  // numbers
  NUMBER: { min: 1, max: 1, compile: ([a]) => typed(asNumber(a), 'number') },
  ROUND: { min: 1, max: 2, compile: ([a, d]) => typed(sql`round(${asNumber(a)}, ${d ? toInt32(asNumber(d)) : sql`0`})`, 'number') },
  ABS: num1((s) => sql`abs(${s})`),
  FLOOR: num1((s) => sql`floor(${s})`),
  CEILING: num1((s) => sql`ceil(${s})`),
  INT: num1((s) => sql`floor(${s})`),
  SQRT: num1((s) => sql`(CASE WHEN ${s} >= 0 THEN sqrt(${s}) END)`),
  MOD: { min: 2, max: 2, compile: ([a, b]) => typed(sql`(CASE WHEN ${asNumber(b)} <> 0 THEN ${asNumber(a)} - ${asNumber(b)} * floor(${asNumber(a)} / ${asNumber(b)}) END)`, 'number') },
  POWER: { min: 2, max: 2, compile: ([a, b]) => typed(sql`pow(${asNumber(a)}, ${asNumber(b)})`, 'number') },
  MIN: { min: 1, max: 50, compile: (args) => typed(sql`least(${join(args.map(asNumber))})`, 'number') },
  MAX: { min: 1, max: 50, compile: (args) => typed(sql`greatest(${join(args.map(asNumber))})`, 'number') },
  // dates
  YEAR: datePart((s) => sql`year(${s})`),
  MONTH: datePart((s) => sql`month(${s})`),
  DAY: datePart((s) => sql`day(${s})`),
  QUARTER: datePart((s) => sql`quarter(${s})`),
  /** 1 = Sunday … 7 = Saturday, as Excel's WEEKDAY. */
  WEEKDAY: datePart((s) => sql`(dayofweek(${s}) + 1)`),
  HOUR: timePart((s) => sql`hour(${s})`),
  MINUTE: timePart((s) => sql`minute(${s})`),
  SECOND: timePart((s) => sql`second(${s})`),
  DATE: { min: 3, max: 3, compile: ([y, m, d]) => typed(sql`try(make_date(${toInt(asNumber(y))}, ${toInt(asNumber(m))}, ${toInt(asNumber(d))}))`, 'date') },
  DATEVALUE: { min: 1, max: 1, compile: ([a]) => typed(asDate(a), 'date') },
  /** Days from the second date to the first (Excel's DAYS(end, start)). */
  DAYS: { min: 2, max: 2, compile: ([end, start]) => typed(sql`CAST(date_diff('day', ${asDate(start)}, ${asDate(end)}) AS DOUBLE)`, 'number') },
  TODAY: { min: 0, max: 0, compile: () => typed(sql`current_date`, 'date') },
  // logic
  IF: { min: 2, max: 3, compile: ([c, t, e]) => ifSql(c, t, e ?? typed(sql`NULL`, 'null')) },
  AND: { min: 1, max: 50, compile: (args) => typed(sql`(${join(args.map((a) => sql`(${asBoolean(a)})`), sql` AND `)})`, 'boolean') },
  OR: { min: 1, max: 50, compile: (args) => typed(sql`(${join(args.map((a) => sql`(${asBoolean(a)})`), sql` OR `)})`, 'boolean') },
  NOT: { min: 1, max: 1, compile: ([a]) => typed(sql`(NOT ${asBoolean(a)})`, 'boolean') },
  ISBLANK: { min: 1, max: 1, compile: ([a]) => typed(a.type === 'text' ? sql`(${a.sql} IS NULL OR trim(${a.sql}) = '')` : sql`(${a.sql} IS NULL)`, 'boolean') },
  COALESCE: { min: 1, max: 50, compile: (args) => coalesceSql(args) },
}
FUNCTIONS.IFNULL = FUNCTIONS.COALESCE
FUNCTIONS.REPLACE = FUNCTIONS.SUBSTITUTE
FUNCTIONS.VALUE = FUNCTIONS.NUMBER
FUNCTIONS.LENGTH = FUNCTIONS.LEN
FUNCTIONS.CEIL = FUNCTIONS.CEILING

export const FUNCTION_NAMES = Object.keys(FUNCTIONS).sort()

/** Capitalises the first letter of each space-separated word. */
export function properSql(s: Sql): Sql {
  return sql`array_to_string(list_transform(string_split(lower(${s}), ' '), lambda w: upper(left(w, 1)) || substr(w, 2)), ' ')`
}

/** Removes control characters (Excel's CLEAN). */
export function cleanSql(s: Sql): Sql {
  return sql`regexp_replace(${s}, '[\\x00-\\x1F\\x7F]', '', 'g')`
}

function ifSql(c: Typed, t: Typed, e: Typed): Typed {
  const type = unify(t.type, e.type)
  const out = type === 'null' ? 'text' : type
  return typed(sql`(CASE WHEN ${asBoolean(c)} THEN ${as(t, out)} ELSE ${as(e, out)} END)`, out)
}

function coalesceSql(args: Typed[]): Typed {
  const type = args.reduce<ExprType>((acc, a) => unify(acc, a.type), 'null')
  const out = type === 'null' ? 'text' : type
  return typed(sql`coalesce(${join(args.map((a) => as(a, out)))})`, out)
}

function literal(value: string | number | boolean | null): Typed {
  if (value === null) return typed(sql`NULL`, 'null')
  if (typeof value === 'number') return typed(sql`CAST(${value} AS DOUBLE)`, 'number')
  if (typeof value === 'boolean') return typed(sql`CAST(${value} AS BOOLEAN)`, 'boolean')
  return typed(sql`CAST(${value} AS VARCHAR)`, 'text')
}

function compare(op: string, l: Typed, r: Typed): Typed {
  const sqlOp = op === '=' ? sql`=` : op === '<>' ? sql`<>` : op === '<' ? sql`<` : op === '<=' ? sql`<=` : op === '>' ? sql`>` : sql`>=`
  let type = unify(l.type, r.type)
  // Numbers against text compare as numbers; dates against text as dates.
  if (type === 'text' && l.type !== r.type && l.type !== 'null' && r.type !== 'null') {
    const other = l.type === 'text' ? r.type : r.type === 'text' ? l.type : 'text'
    if (other === 'number' || other === 'date' || other === 'datetime' || other === 'boolean') type = other
  }
  if (type === 'null') return typed(sql`CAST(NULL AS BOOLEAN)`, 'boolean')
  return typed(sql`(${as(l, type)} ${sqlOp} ${as(r, type)})`, 'boolean')
}

function arithmetic(op: string, l: Typed, r: Typed): Typed {
  const isDate = (t: ExprType) => t === 'date' || t === 'datetime'
  if (op === '+' || op === '-') {
    if (isDate(l.type) && isDate(r.type) && op === '-') return typed(sql`CAST(date_diff('day', ${asDate(r)}, ${asDate(l)}) AS DOUBLE)`, 'number')
    if (isDate(l.type) && !isDate(r.type)) {
      const days = sql`CAST(round(${asNumber(r)}) AS INTEGER)`
      return typed(op === '+' ? sql`(${l.sql} + ${days})` : sql`(${l.sql} - ${days})`, l.type)
    }
    if (isDate(r.type) && op === '+') return typed(sql`(${r.sql} + CAST(round(${asNumber(l)}) AS INTEGER))`, r.type)
  }
  const a = asNumber(l)
  const b = asNumber(r)
  switch (op) {
    case '+': return typed(sql`(${a} + ${b})`, 'number')
    case '-': return typed(sql`(${a} - ${b})`, 'number')
    case '*': return typed(sql`(${a} * ${b})`, 'number')
    case '/': return typed(sql`(CASE WHEN ${b} <> 0 THEN ${a} / ${b} END)`, 'number')
    default: return typed(sql`pow(${a}, ${b})`, 'number')
  }
}

/** Finds a column: exact name first, then ignoring case (the database ignores case too). */
export function findColumn(columns: readonly Column[], name: string): Column | null {
  return columns.find((c) => c.name === name) ?? columns.find((c) => c.name.toLowerCase() === name.toLowerCase()) ?? null
}

/** Compiles a parsed expression against the columns it may read. Throws an `ExprError`. */
export function compileNode(node: Node, columns: readonly Column[]): Typed {
  switch (node.k) {
    case 'num': return literal(node.v)
    case 'str': return literal(node.v)
    case 'bool': return literal(node.v)
    case 'null': return literal(null)
    case 'col': {
      if (node.table) throw new ExprError(`${node.table}[${node.name}]: other tables can only be referred to in measures; use [${node.name}].`)
      const column = findColumn(columns, node.name)
      if (!column) throw new ExprError(`Column "${node.name}" not found.`)
      return typed(ident(column.name), exprTypeOfKind(column.kind))
    }
    case 'neg': return typed(sql`(-${asNumber(compileNode(node.e, columns))})`, 'number')
    case 'not': return typed(sql`(NOT ${asBoolean(compileNode(node.e, columns))})`, 'boolean')
    case 'if': return ifSql(compileNode(node.c, columns), compileNode(node.t, columns), compileNode(node.e, columns))
    case 'call': {
      const spec = FUNCTIONS[node.name.toUpperCase()]
      if (!spec) throw new ExprError(`Unknown function ${node.name}(). Available: ${FUNCTION_NAMES.join(', ')}.`)
      if (node.args.length < spec.min || node.args.length > spec.max) {
        const want = spec.min === spec.max ? `${spec.min}` : spec.max >= 50 ? `at least ${spec.min}` : `${spec.min} to ${spec.max}`
        throw new ExprError(`${node.name.toUpperCase()}() takes ${want} argument${spec.max === 1 && spec.min === 1 ? '' : 's'}, not ${node.args.length}.`)
      }
      return spec.compile(node.args.map((arg) => compileNode(arg, columns)))
    }
    case 'bin': {
      const l = compileNode(node.l, columns)
      const r = compileNode(node.r, columns)
      if (node.op === 'and') return typed(sql`(${asBoolean(l)} AND ${asBoolean(r)})`, 'boolean')
      if (node.op === 'or') return typed(sql`(${asBoolean(l)} OR ${asBoolean(r)})`, 'boolean')
      if (node.op === '&') return typed(sql`concat(${asText(l)}, ${asText(r)})`, 'text')
      if (['=', '<>', '<', '<=', '>', '>='].includes(node.op)) return compare(node.op, l, r)
      return arithmetic(node.op, l, r)
    }
  }
}

export type CompiledExpr = { ok: true; sql: Sql; type: ExprType } | { ok: false; error: string }

/**
 * Compiles an expression against the columns it may read. The result is cast to its
 * type, so the column it makes has exactly the type the editor shows.
 */
export function compileExpression(source: string, columns: readonly Column[]): CompiledExpr {
  try {
    const result = compileNode(parse(source), columns)
    const type = result.type === 'null' || result.type === 'other' ? 'text' : result.type
    return { ok: true, sql: sql`CAST(${result.type === 'other' ? asText(result) : result.sql} AS ${sqlTypeOf(type)})`, type }
  } catch (error) {
    if (error instanceof ExprError) return { ok: false, error: error.message }
    throw error
  }
}
