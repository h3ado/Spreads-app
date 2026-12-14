/**
 * The read-only guard for SQL a user types: `=SQL()` in a cell and the viewer's query box.
 *
 * Three independent layers, any of which refuses on its own:
 *  1. `guardSelect` (here, lexical): one statement, starting with SELECT or WITH, no
 *     statement keyword that changes or reaches outside the database, no file-reading
 *     function, no quoted file name used as a table.
 *  2. `checkAst` (here, structural): DuckDB's own parser serialises the statement
 *     (`json_serialize_sql`, which only accepts SELECT); every table it reads must be
 *     one of the workbook's tables or an argument, and every table function must be on
 *     a short allow-list. A file path or URL can therefore not be read under any spelling.
 *  3. The engine runs it as a sub-query of a prepared statement (`db/engine.ts`),
 *     which DuckDB refuses for anything that is not a single query.
 *
 * Extension auto-loading is switched off for the whole database, so `httpfs` and
 * friends cannot be pulled in by a query either.
 */
import { guardedStatement, ident, type Sql, type SqlValue } from './sql'

export type GuardResult = { ok: true; statement: string } | { ok: false; reason: string }

interface Token {
  kind: 'word' | 'string' | 'quoted' | 'placeholder' | 'question' | 'punct' | 'number'
  text: string
  /** Offsets into the source text. */
  start: number
  end: number
}

const MAX_LENGTH = 100_000

/** Statement keywords that have no place in a query. Checked as bare words, outside strings and quoted names. */
const DENIED_WORDS = new Set([
  'ATTACH', 'DETACH', 'COPY', 'INSTALL', 'LOAD', 'EXPORT', 'IMPORT', 'PRAGMA', 'CALL', 'SET', 'RESET',
  'CREATE', 'INSERT', 'UPDATE', 'DELETE', 'DROP', 'ALTER', 'TRUNCATE', 'VACUUM', 'CHECKPOINT', 'EXECUTE',
  'PREPARE', 'DEALLOCATE', 'USE', 'GRANT', 'REVOKE', 'MERGE', 'ANALYZE', 'EXPLAIN', 'DESCRIBE', 'SHOW', 'SUMMARIZE',
  'BEGIN', 'COMMIT', 'ROLLBACK', 'ABORT', 'TRANSACTION', 'COMMENT', 'FORCE', 'UNPIVOT_TABLE',
])

/** Functions that read files, the network, the environment or run text as SQL. */
const DENIED_FUNCTION = /^(read_.*|.*_scan|.*_scanner|scan_.*|glob|query|query_table|getenv|sniff_csv|parquet_.*|duckdb_.*|pragma_.*|sqlite_.*|postgres_.*|mysql_.*|iceberg_.*|delta_.*|http_.*|st_read.*|load_.*|install_.*|read|which_secret|from_substrait.*|json_execute_serialized_sql|shell.*|system.*|copy_.*|export_.*|import_.*|force_.*|checkpoint|arrow_scan.*|python_.*|pandas_.*|test_.*|in_search_path|current_setting|set_.*)$/i

/** Table functions a query may call. Everything else that produces rows must be a table. */
const ALLOWED_TABLE_FUNCTIONS = new Set(['range', 'generate_series', 'unnest', 'repeat_row'])

/** A name that looks like a file path or URL (DuckDB would read such a "table" from the file system or the network). */
const PATH_LIKE = /[:/\\]/

/** Table-reference node types of DuckDB's parse tree that are harmless by themselves. */
const ALLOWED_REF_TYPES = new Set(['BASE_TABLE', 'SUBQUERY', 'JOIN', 'TABLE_FUNCTION', 'EXPRESSION_LIST', 'EMPTY', 'EMPTY_FROM', 'PIVOT', 'CTE', 'COLUMN_DATA'])

const isWordStart = (ch: string) => /[A-Za-z_\u0080-￿]/.test(ch)
const isWordPart = (ch: string) => /[A-Za-z0-9_\u0080-￿]/.test(ch)
const isDigit = (ch: string) => ch >= '0' && ch <= '9'

/** Splits SQL into tokens, dropping comments. Returns a reason instead when something is left open. */
export function tokenize(source: string): Token[] | string {
  const tokens: Token[] = []
  let i = 0
  const n = source.length
  while (i < n) {
    const ch = source[i]
    if (/\s/.test(ch)) {
      i++
      continue
    }
    if (ch === '-' && source[i + 1] === '-') {
      const end = source.indexOf('\n', i)
      i = end === -1 ? n : end + 1
      continue
    }
    if (ch === '/' && source[i + 1] === '*') {
      // Block comments nest, as in PostgreSQL.
      let depth = 1
      let j = i + 2
      while (j < n && depth > 0) {
        if (source[j] === '/' && source[j + 1] === '*') {
          depth++
          j += 2
        } else if (source[j] === '*' && source[j + 1] === '/') {
          depth--
          j += 2
        } else j++
      }
      if (depth > 0) return 'A comment is not closed.'
      i = j
      continue
    }
    if (ch === "'" || ch === '"') {
      let j = i + 1
      for (;;) {
        if (j >= n) return ch === "'" ? 'A text value is not closed.' : 'A quoted name is not closed.'
        if (source[j] === ch) {
          if (source[j + 1] === ch) {
            j += 2
            continue
          }
          break
        }
        j++
      }
      tokens.push({ kind: ch === "'" ? 'string' : 'quoted', text: source.slice(i, j + 1), start: i, end: j + 1 })
      i = j + 1
      continue
    }
    if (ch === '$') {
      // $1 is an argument; $$...$$ and $tag$...$tag$ are text values.
      let j = i + 1
      if (isDigit(source[j] ?? '')) {
        while (j < n && isDigit(source[j])) j++
        tokens.push({ kind: 'placeholder', text: source.slice(i, j), start: i, end: j })
        i = j
        continue
      }
      while (j < n && isWordPart(source[j])) j++
      if (source[j] === '$') {
        const tag = source.slice(i, j + 1)
        const close = source.indexOf(tag, j + 1)
        if (close === -1) return 'A text value is not closed.'
        tokens.push({ kind: 'string', text: source.slice(i, close + tag.length), start: i, end: close + tag.length })
        i = close + tag.length
        continue
      }
      return 'A "$" must be followed by an argument number, as in $1.'
    }
    if (isWordStart(ch)) {
      let j = i + 1
      while (j < n && isWordPart(source[j])) j++
      tokens.push({ kind: 'word', text: source.slice(i, j), start: i, end: j })
      i = j
      continue
    }
    if (isDigit(ch)) {
      let j = i + 1
      while (j < n && /[0-9A-Za-z_.]/.test(source[j])) j++
      tokens.push({ kind: 'number', text: source.slice(i, j), start: i, end: j })
      i = j
      continue
    }
    tokens.push({ kind: ch === '?' ? 'question' : 'punct', text: ch, start: i, end: i + 1 })
    i++
  }
  return tokens
}

/**
 * The lexical layer. Returns the statement without a trailing semicolon, or why it is refused.
 */
export function guardSelect(source: string): GuardResult {
  if (typeof source !== 'string' || !source.trim()) return { ok: false, reason: 'The query is empty.' }
  if (source.length > MAX_LENGTH) return { ok: false, reason: 'The query is too long.' }
  if (source.includes('\0')) return { ok: false, reason: 'The query contains a character that cannot be used.' }
  const tokens = tokenize(source)
  if (typeof tokens === 'string') return { ok: false, reason: tokens }
  if (tokens.length === 0) return { ok: false, reason: 'The query is empty.' }

  let end = source.length
  let last = tokens.length
  while (last > 0 && tokens[last - 1].kind === 'punct' && tokens[last - 1].text === ';') {
    last--
    end = tokens[last].start
  }
  const body = tokens.slice(0, last)
  if (body.length === 0) return { ok: false, reason: 'The query is empty.' }
  if (body.some((token) => token.kind === 'punct' && token.text === ';')) {
    return { ok: false, reason: 'Only one statement is allowed.' }
  }
  const first = body[0]
  if (first.kind !== 'word' || !['SELECT', 'WITH'].includes(first.text.toUpperCase())) {
    return { ok: false, reason: 'Only SELECT queries are allowed (the query must start with SELECT or WITH).' }
  }
  for (let i = 0; i < body.length; i++) {
    const token = body[i]
    const next = body[i + 1]
    if (token.kind === 'question') return { ok: false, reason: 'Use $1, $2, … for arguments, not "?".' }
    if (token.kind !== 'word') continue
    const upper = token.text.toUpperCase()
    if (DENIED_WORDS.has(upper)) {
      return { ok: false, reason: `${upper} is not allowed: only SELECT queries can run here. If "${token.text}" is a column or table name, put it in double quotes.` }
    }
    if (next?.kind === 'punct' && next.text === '(' && DENIED_FUNCTION.test(token.text)) {
      return { ok: false, reason: `The function ${token.text}() is not allowed: queries can only read the workbook's data tables.` }
    }
    if ((upper === 'FROM' || upper === 'JOIN') && next?.kind === 'string') {
      return { ok: false, reason: 'Reading files or web addresses is not allowed: queries can only read the workbook\'s data tables.' }
    }
  }
  return { ok: true, statement: source.slice(0, end).trim() }
}

export type SqlArgument = { kind: 'table'; name: string } | { kind: 'value'; value: SqlValue }

/**
 * Replaces `$1`, `$2`, … in a guarded statement: a table argument becomes its (quoted)
 * table name, a value argument becomes a bound parameter.
 */
export function bindArguments(statement: string, args: readonly SqlArgument[]): { ok: true; sql: Sql } | { ok: false; reason: string } {
  const tokens = tokenize(statement)
  if (typeof tokens === 'string') return { ok: false, reason: tokens }
  let text = ''
  let at = 0
  const params: SqlValue[] = []
  for (const token of tokens) {
    if (token.kind !== 'placeholder') continue
    const index = Number(token.text.slice(1))
    const arg = args[index - 1]
    if (!arg) return { ok: false, reason: `The query uses ${token.text}, but only ${args.length} argument${args.length === 1 ? ' was' : 's were'} given.` }
    text += statement.slice(at, token.start)
    if (arg.kind === 'table') text += ident(arg.name).text
    else {
      text += '?'
      params.push(arg.value)
    }
    at = token.end
  }
  text += statement.slice(at)
  return { ok: true, sql: guardedStatement(text, params) }
}

interface AstNode {
  [key: string]: unknown
}

/**
 * The structural layer: walks DuckDB's serialised parse tree.
 * @param serialized output of `json_serialize_sql(statement)`
 * @param allowedTables names (any case) the query may read
 * @returns why the query is refused, or null when it is fine
 */
export function checkAst(serialized: string, allowedTables: Iterable<string>): string | null {
  let tree: AstNode
  try {
    tree = JSON.parse(serialized) as AstNode
  } catch {
    return 'The query could not be checked.'
  }
  if (tree.error) {
    const message = typeof tree.error_message === 'string' ? tree.error_message : 'The query is not a valid SELECT.'
    return message
  }
  const statements = tree.statements
  if (!Array.isArray(statements) || statements.length !== 1) return 'Only one statement is allowed.'

  const allowed = new Set([...allowedTables].map((name) => name.toLowerCase()))
  let problem: string | null = null
  // Names defined by WITH anywhere in the statement can be read like tables. The allow-list is
  // not scoped, so a WITH name in one sub-query also lets the same name through elsewhere, where
  // DuckDB would read it as a file or web address ("replacement scan"). Names that look like a
  // path or URL are therefore refused outright, as WITH names and as tables.
  const collect = (node: unknown): void => {
    if (Array.isArray(node)) return node.forEach(collect)
    if (!node || typeof node !== 'object') return
    const object = node as AstNode
    const map = (object.cte_map as { map?: Array<{ key?: unknown }> } | undefined)?.map
    if (Array.isArray(map)) {
      for (const entry of map) {
        if (typeof entry.key !== 'string') continue
        if (PATH_LIKE.test(entry.key)) problem ??= `"${entry.key}" cannot be a WITH name: names with : / or \\ are not allowed.`
        else allowed.add(entry.key.toLowerCase())
      }
    }
    for (const value of Object.values(object)) collect(value)
  }
  collect(statements)
  if (problem) return problem

  const visit = (node: unknown): void => {
    if (problem) return
    if (Array.isArray(node)) return node.forEach(visit)
    if (!node || typeof node !== 'object') return
    const object = node as AstNode
    const type = typeof object.type === 'string' ? object.type : ''
    // Table references carry `alias` and `sample`; expressions carry `class`; query nodes carry `modifiers`.
    if (!('class' in object) && !('modifiers' in object) && 'sample' in object && 'alias' in object && type) {
      if (!ALLOWED_REF_TYPES.has(type)) problem = 'This kind of query is not allowed here.'
      else if (type === 'BASE_TABLE') {
        const name = String(object.table_name ?? '')
        if (object.catalog_name || object.schema_name) problem = `Tables are referred to by name only; "${String(object.schema_name || object.catalog_name)}.${name}" is not allowed.`
        else if (PATH_LIKE.test(name)) problem = `There is no data table named "${name}" (files and web addresses cannot be read).`
        else if (!allowed.has(name.toLowerCase())) problem = `There is no data table named "${name}".`
      } else if (type === 'TABLE_FUNCTION') {
        const fn = String((object.function as AstNode | undefined)?.function_name ?? '').toLowerCase()
        if (!ALLOWED_TABLE_FUNCTIONS.has(fn)) problem = `The function ${fn || '?'}() is not allowed: queries can only read the workbook's data tables.`
      }
    }
    if (object.class === 'FUNCTION' && typeof object.function_name === 'string' && DENIED_FUNCTION.test(object.function_name)) {
      problem = `The function ${object.function_name}() is not allowed.`
    }
    for (const value of Object.values(object)) visit(value)
  }
  visit(statements)
  return problem
}
