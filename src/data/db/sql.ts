/**
 * A small SQL builder whose only job is to make injection impossible by construction.
 *
 * Statement text can come from exactly two places: the constant parts of a `sql`
 * template literal (written by a programmer, never by a user) and `ident()`, which
 * quotes a name. Everything else that is interpolated becomes a bound parameter.
 * There is deliberately no function that turns an arbitrary string into SQL text.
 */

export type SqlValue = string | number | boolean | null

export interface Sql {
  readonly text: string
  readonly params: readonly SqlValue[]
}

const BRAND = Symbol('sql')

interface Branded extends Sql {
  readonly [BRAND]: true
}

function make(text: string, params: readonly SqlValue[]): Sql {
  return Object.freeze({ text, params, [BRAND]: true }) as Branded
}

function isSql(value: unknown): value is Sql {
  return typeof value === 'object' && value !== null && (value as Partial<Branded>)[BRAND] === true
}

/** Quotes a name as an identifier: wrapped in double quotes, with embedded quotes doubled. */
function quote(name: string): string {
  if (typeof name !== 'string' || name.length === 0) throw new Error('An identifier cannot be empty.')
  // A NUL would end the string early inside the database's C++ parser.
  if (name.includes('\0')) throw new Error('An identifier cannot contain a NUL character.')
  return `"${name.replace(/"/g, '""')}"`
}

/** A quoted identifier, or a dotted path of them (`ident('schema', 'table')`). */
export function ident(...path: string[]): Sql {
  if (path.length === 0) throw new Error('An identifier needs at least one part.')
  return make(path.map(quote).join('.'), [])
}

/** A bound parameter. */
export function param(value: SqlValue): Sql {
  if (typeof value === 'number' && !Number.isFinite(value)) throw new Error('A parameter must be a finite number.')
  return make('?', [value])
}

/**
 * A whole number written into the statement, for the places a parameter cannot go
 * (LIMIT and OFFSET are typed before binding). Anything but a safe non-negative
 * integer is refused, so this cannot carry text.
 */
export function int(value: number): Sql {
  if (!Number.isSafeInteger(value) || value < 0) throw new Error(`Expected a non-negative whole number, got ${String(value)}.`)
  return make(String(value), [])
}

/**
 * Tagged template: constant parts are statement text, interpolated `Sql` fragments
 * are spliced in, and any other interpolated value becomes a parameter.
 */
export function sql(strings: TemplateStringsArray, ...parts: Array<Sql | SqlValue>): Sql {
  let text = strings[0]
  const params: SqlValue[] = []
  parts.forEach((part, i) => {
    const fragment = isSql(part) ? part : param(part as SqlValue)
    text += fragment.text + strings[i + 1]
    params.push(...fragment.params)
  })
  return make(text, params)
}

/** Fragments joined by a separator given as a `sql` fragment (default: a comma). */
export function join(parts: readonly Sql[], separator: Sql = sql`, `): Sql {
  const params: SqlValue[] = []
  const text = parts.map((part) => {
    params.push(...part.params)
    return part.text
  }).join(separator.text)
  if (separator.params.length) throw new Error('A separator cannot carry parameters.')
  return make(text, params)
}

/**
 * A statement typed by the user (`=SQL()`, the viewer's query box). This is the one
 * place where text that no programmer wrote becomes a statement, and it must only
 * ever be called by `db/guard.ts` after the text passed the read-only guard.
 */
export function guardedStatement(text: string, params: readonly SqlValue[]): Sql {
  return make(text, params)
}

/** `a AND b AND c`, each side parenthesised; `TRUE` when there is nothing to combine. */
export function and(parts: readonly Sql[]): Sql {
  if (parts.length === 0) return sql`TRUE`
  return join(parts.map((part) => sql`(${part})`), sql` AND `)
}

export function or(parts: readonly Sql[]): Sql {
  if (parts.length === 0) return sql`FALSE`
  return join(parts.map((part) => sql`(${part})`), sql` OR `)
}

/** A list of bound values, for `IN (...)`. */
export function values(list: readonly SqlValue[]): Sql {
  return join(list.map(param))
}

/**
 * The statement with every parameter written as a literal. For logs, tests and
 * the one engine path that cannot bind (streamed statements); strings are quoted
 * with the standard doubling rule, which is complete for DuckDB string literals.
 */
export function inline(statement: Sql): string {
  let index = 0
  // Parameters are the only `?` the builder emits outside quoted names and constant
  // text values, so the text is walked once, skipping both kinds of quotes.
  let out = ''
  let quoted: string | null = null
  for (let i = 0; i < statement.text.length; i++) {
    const ch = statement.text[i]
    if (quoted) {
      if (ch === quoted) quoted = null
    } else if (ch === '"' || ch === "'") quoted = ch
    if (ch === '?' && !quoted) out += literal(statement.params[index++])
    else out += ch
  }
  return out
}

function literal(value: SqlValue | undefined): string {
  if (value === null || value === undefined) return 'NULL'
  if (typeof value === 'number') return Number.isFinite(value) ? String(value) : 'NULL'
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (value.includes('\0')) throw new Error('A text value cannot contain a NUL character.')
  return `'${value.replace(/'/g, "''")}'`
}
