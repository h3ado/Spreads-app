/**
 * Excel structured references (`Table1[Sales]`, `[@Qty]`, `Table1[[#Totals],[Sales]]`…)
 * turned into the A1 ranges they stand for, and the text edits that keep them right
 * when a table or a column is renamed or a file is read or written.
 *
 * The formula engine never sees a structured reference: before it parses a formula
 * (src/functions/rewrite.ts, on both threads) every one becomes an absolute A1
 * reference, `#REF!` (unknown table or column, a part the table does not have) or
 * `#VALUE!` (this row asked for outside the table's rows), as Excel answers. The
 * cell keeps the text the user typed.
 *
 * Absolute references because Univer moves the references of a filled (shared)
 * formula by the cell's offset from the first one; `$B$3` is never moved, so the
 * row worked out from the cell's own position stays right.
 *
 * Grammar (inside the outer brackets of `Table[...]`):
 *   (empty)                     the data body, every column (also `Table` alone)
 *   Col / [Col]                 one column's data
 *   [A]:[B]                     columns A to B
 *   #All #Data #Headers #Totals #This Row          a part of the table, every column
 *   [#Headers],[#Data],[Sales]  parts (Headers+Data or Data+Totals may be combined) then columns
 *   @ / @Col / @[Col Name] / @[A]:[B]              this row (= [#This Row],…)
 * Inside a name `'` escapes the next character (`[ ] # '` must be escaped).
 * Table and column names are matched without regard to case.
 *
 * Pure: no engine, no DOM.
 */
import { columnLabel, quoteSheet, type Token, tokenize } from '../audit/formula/parse'

export interface TableRange {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/** One table as the rewrite needs it. `range` covers the header and data rows (Univer's range); totals rows sit below it. */
export interface TableInfo {
  name: string
  sheetName: string
  range: TableRange
  /** Column names, left to right. */
  columns: string[]
  hasHeader: boolean
  totalsRowCount: number
}

export interface StructuredRefContext {
  tables: TableInfo[]
  /** The cell that holds the formula (0-based row and column). Without it `@` and table-less references use fallbacks. */
  current?: { sheetName: string; row: number; column: number }
  /** Tables this context does not list but the engine knows by itself (left as written for it). */
  knownElsewhere?: (tableName: string) => boolean
}

export type Special = 'all' | 'data' | 'headers' | 'totals'

/** What a structured reference asks for. */
export interface Specifier {
  specials: Special[]
  thisRow: boolean
  /** One column, or the first and last of a column range; null for every column. */
  columns: [string] | [string, string] | null
}

/** A structured reference (or a bare table name) found in formula text. */
export interface FoundReference {
  start: number
  end: number
  /** The table name as written; '' for `[Col]`, `[@Col]` written inside a table. */
  table: string
  /** The text between the outer brackets; null for a bare name (`=SUM(Table1)`), which may be a defined name instead. */
  body: string | null
}

// ------------------------------------------------------------------ finding

const SPECIALS: Record<string, Special | 'thisRow'> = { '#all': 'all', '#data': 'data', '#headers': 'headers', '#totals': 'totals', '#this row': 'thisRow' }

const specialOf = (text: string): Special | 'thisRow' | undefined => SPECIALS[text.trim().replace(/\s+/g, ' ').toLowerCase()]

/** Quick test before tokenizing: nothing to do for most formulas. */
export function mayHaveStructuredReferences(formula: string, tableNames?: RegExp | null): boolean {
  if (typeof formula !== 'string') return false
  if (formula.includes('[')) return true
  return !!tableNames && tableNames.test(formula)
}

/** A pattern that finds any of these table names as a word (for the quick test). Null when there are none. */
export function tableNamePattern(names: string[]): RegExp | null {
  if (!names.length) return null
  const escaped = names.map((name) => name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
  return new RegExp(`(?:^|[^A-Za-z0-9_.\\\\])(?:${escaped.join('|')})(?![A-Za-z0-9_.\\\\(])`, 'i')
}

/**
 * Every structured reference in `formula` (outside string literals), plus every bare
 * name not followed by `(` — the caller decides whether a bare name is a table.
 * References to other workbooks (`[Book2.xlsx]Sheet1!A1`, `[Book2.xlsx]!Name`) are not structured references.
 */
export function findStructuredReferences(formula: string): FoundReference[] {
  if (typeof formula !== 'string') return []
  const tokens = tokenize(formula)
  const out: FoundReference[] = []
  tokens.forEach((token, i) => {
    if (token.kind === 'table') {
      const found = splitTableToken(token, formula)
      if (found) out.push(found)
    } else if (token.kind === 'name' && !token.text.includes('!')) {
      const next = nextSolid(tokens, i)
      if (next?.kind === 'open' || formula[token.end] === '[') return
      out.push({ start: token.start, end: token.end, table: token.text, body: null })
    }
  })
  return out
}

function nextSolid(tokens: Token[], i: number): Token | undefined {
  for (let j = i + 1; j < tokens.length; j++) if (tokens[j].kind !== 'space') return tokens[j]
  return undefined
}

function splitTableToken(token: Token, formula: string): FoundReference | null {
  const { text } = token
  // `[Book2.xlsx]!Name`, `[1]!Name`: a workbook-level name in another workbook.
  if (formula[token.end] === '!') return null
  const open = text.indexOf('[')
  if (open < 0 || !text.endsWith(']')) return null
  const table = text.slice(0, open)
  // `Sheet1!Table1[...]` is not valid Excel, and `[Book.xlsx]Sheet!…` is taken as a reference before this.
  if (table.includes('!') || (table && !/^[A-Za-z_\\¡-￿][A-Za-z0-9_.\\?¡-￿]*$/.test(table))) return null
  return { start: token.start, end: token.end, table, body: text.slice(open + 1, -1) }
}

// ------------------------------------------------------------------ the specifier

const unescapeName = (text: string) => text.replace(/'(.)/g, '$1')

/** Reads `[name]` items separated by `,` or `:` (with spaces). Null when the text is not that. */
function bracketItems(text: string): { items: Array<{ name: string; special: boolean }>; seps: string[] } | null {
  const items: Array<{ name: string; special: boolean }> = []
  const seps: string[] = []
  let i = 0
  const skip = () => {
    while (i < text.length && /\s/.test(text[i])) i++
  }
  for (;;) {
    skip()
    if (text[i] !== '[') return null
    let raw = ''
    i++
    while (i < text.length && text[i] !== ']') {
      if (text[i] === "'" && i + 1 < text.length) {
        raw += text.slice(i, i + 2)
        i += 2
      } else if (text[i] === '[') return null
      else raw += text[i++]
    }
    if (text[i] !== ']') return null
    i++
    items.push({ name: unescapeName(raw), special: raw.trimStart().startsWith('#') })
    skip()
    if (i >= text.length) break
    if (text[i] !== ',' && text[i] !== ':') return null
    seps.push(text[i++])
  }
  return { items, seps }
}

/** The meaning of the text between a structured reference's outer brackets; null when it is not valid. */
export function parseSpecifier(body: string): Specifier | null {
  const s = body.trim()
  const spec: Specifier = { specials: [], thisRow: false, columns: null }
  if (!s) return spec
  if (s[0] === '@') {
    spec.thisRow = true
    const rest = s.slice(1).trim()
    if (!rest) return spec
    if (rest[0] !== '[') {
      spec.columns = [unescapeName(rest)]
      return spec
    }
    const parsed = bracketItems(rest)
    if (!parsed || parsed.items.some((item) => item.special)) return null
    return columnsFrom(parsed.items.map((item) => item.name), parsed.seps, spec)
  }
  if (s[0] === '#') {
    const special = specialOf(s)
    if (!special) return null
    if (special === 'thisRow') spec.thisRow = true
    else spec.specials.push(special)
    return spec
  }
  if (s[0] !== '[') {
    // Simple form: Table1[Sales]. Names with special characters should be in a second pair of brackets; accepted anyway.
    spec.columns = [unescapeName(body)]
    return spec
  }
  const parsed = bracketItems(s)
  if (!parsed) return null
  const { items, seps } = parsed
  let i = 0
  for (; i < items.length && items[i].special; i++) {
    if (i > 0 && seps[i - 1] !== ',') return null
    const special = specialOf(items[i].name)
    if (!special) return null
    if (special === 'thisRow') spec.thisRow = true
    else if (!spec.specials.includes(special)) spec.specials.push(special)
  }
  // `#This Row` goes with nothing but columns.
  if (spec.thisRow && spec.specials.length) return null
  const names = items.slice(i).map((item) => item.name)
  if (!names.length) return spec
  if (i > 0 && seps[i - 1] !== ',') return null
  return columnsFrom(names, seps.slice(i), spec)
}

function columnsFrom(names: string[], seps: string[], spec: Specifier): Specifier | null {
  if (names.length === 1) spec.columns = [names[0]]
  else if (names.length === 2 && seps[0] === ':') spec.columns = [names[0], names[1]]
  else return null
  return spec
}

// ------------------------------------------------------------------ writing a specifier back

const SPECIAL_TEXT: Record<Special, string> = { all: '#All', data: '#Data', headers: '#Headers', totals: '#Totals' }

export const escapeColumnName = (name: string) => name.replace(/['#[\]]/g, "'$&")

/** Whether a column name must be written in its own brackets (`[@[Unit Price]]`). */
export const needsOwnBrackets = (name: string) => /[\s,:.[\]#'"{}$^&*+=\-<>/@!%()~`;?\\|]/.test(name) || name === ''

/**
 * Body text for a specifier, as Excel shows it: `@` for this row (`fileForm` writes
 * `[#This Row],` the way files store it).
 */
export function formatSpecifier(spec: Specifier, fileForm = false): string {
  const cols = spec.columns
  const bracketed = cols ? cols.map((name) => `[${escapeColumnName(name)}]`).join(':') : ''
  if (spec.thisRow && !fileForm) {
    if (!cols) return '@'
    if (cols.length === 1 && !needsOwnBrackets(cols[0])) return `@${escapeColumnName(cols[0])}`
    return `@${bracketed}`
  }
  const parts = spec.thisRow ? ['#This Row'] : spec.specials.map((special) => SPECIAL_TEXT[special])
  if (!cols) return parts.length === 1 ? parts[0] : parts.map((part) => `[${part}]`).join(',')
  if (!parts.length) return cols.length === 1 && !needsOwnBrackets(cols[0]) ? escapeColumnName(cols[0]) : bracketed
  return `${parts.map((part) => `[${part}]`).join(',')},${bracketed}`
}

// ------------------------------------------------------------------ resolving

const key = (name: string) => name.toLowerCase()

export function findTable(ctx: StructuredRefContext, name: string): TableInfo | undefined {
  const wanted = key(name)
  return ctx.tables.find((table) => key(table.name) === wanted)
}

/** Data rows of a table (first, last). */
export function dataRows(table: TableInfo): [number, number] {
  return [table.range.startRow + (table.hasHeader ? 1 : 0), table.range.endRow]
}

/** Whether a cell is in a table: header, data or totals rows. */
export function tableAt(ctx: StructuredRefContext, sheetName: string, row: number, column: number): TableInfo | undefined {
  const sheet = key(sheetName)
  return ctx.tables.find((table) => key(table.sheetName) === sheet
    && row >= table.range.startRow && row <= table.range.endRow + (table.totalsRowCount || 0)
    && column >= table.range.startColumn && column <= table.range.endColumn)
}

function columnIndex(table: TableInfo, name: string): number {
  const wanted = key(name)
  let index = table.columns.findIndex((column) => key(column) === wanted)
  if (index < 0) index = table.columns.findIndex((column) => key(column.trim()) === key(name.trim()))
  return index
}

type Resolved =
  | { kind: 'range'; startRow: number; endRow: number; startColumn: number; endColumn: number }
  /** This row, with no cell to say which: rows and columns of the data body to pick from. */
  | { kind: 'rowOf'; startRow: number; endRow: number; startColumn: number; endColumn: number }
  | { kind: 'error'; error: '#REF!' | '#VALUE!' }

/** The cells a specifier means in `table`, for a formula in `current` (if known). */
export function resolveSpecifier(table: TableInfo, spec: Specifier, current?: StructuredRefContext['current']): Resolved {
  let startColumn = table.range.startColumn
  let endColumn = table.range.endColumn
  if (spec.columns) {
    const a = columnIndex(table, spec.columns[0])
    const b = spec.columns.length === 2 ? columnIndex(table, spec.columns[1]) : a
    if (a < 0 || b < 0) return { kind: 'error', error: '#REF!' }
    startColumn = table.range.startColumn + Math.min(a, b)
    endColumn = table.range.startColumn + Math.max(a, b)
  }
  const [dataStart, dataEnd] = dataRows(table)
  const totals = table.totalsRowCount || 0
  if (spec.thisRow) {
    if (!current) return { kind: 'rowOf', startRow: dataStart, endRow: dataEnd, startColumn, endColumn }
    // Excel: the row of the formula, on whatever sheet it is; outside the data rows it is #VALUE!.
    if (current.row < dataStart || current.row > dataEnd) return { kind: 'error', error: '#VALUE!' }
    return { kind: 'range', startRow: current.row, endRow: current.row, startColumn, endColumn }
  }
  const has = new Set(spec.specials)
  const header = table.hasHeader ? table.range.startRow : -1
  let rows: [number, number] | null
  if (has.has('all')) rows = [table.hasHeader ? header : dataStart, dataEnd + totals]
  else if (has.has('headers') && has.has('totals')) rows = null
  else if (has.has('headers')) rows = header < 0 ? null : [header, has.has('data') ? dataEnd : header]
  else if (has.has('totals')) rows = totals ? [has.has('data') ? dataStart : dataEnd + 1, dataEnd + totals] : has.has('data') ? [dataStart, dataEnd] : null
  else rows = [dataStart, dataEnd]
  if (!rows) return { kind: 'error', error: '#REF!' }
  return { kind: 'range', startRow: rows[0], endRow: rows[1], startColumn, endColumn }
}

const cell = (row: number, column: number) => `$${columnLabel(column)}$${row + 1}`

function rangeText(sheet: string, range: { startRow: number; endRow: number; startColumn: number; endColumn: number }, current?: StructuredRefContext['current']): string {
  const prefix = current && key(current.sheetName) === key(sheet) ? '' : `${quoteSheet(sheet)}!`
  const a = cell(range.startRow, range.startColumn)
  const b = cell(range.endRow, range.endColumn)
  return a === b ? `${prefix}${a}` : `${prefix}${a}:${b}`
}

/** The table an unqualified reference (`[Sales]`, `[@Qty]`) belongs to. */
function implicitTable(ctx: StructuredRefContext, spec: Specifier | null): TableInfo | undefined {
  if (ctx.current) return tableAt(ctx, ctx.current.sheetName, ctx.current.row, ctx.current.column)
  // No cell to go by (a formula evaluated on its own): the one table with those columns, if there is exactly one.
  if (!spec?.columns) return ctx.tables.length === 1 ? ctx.tables[0] : undefined
  const candidates = ctx.tables.filter((table) => spec.columns!.every((name) => columnIndex(table, name) >= 0))
  return candidates.length === 1 ? candidates[0] : undefined
}

export interface RewriteResult {
  text: string
  /** Whether the result depends on the cell the formula is in (so it must not be shared between cells). */
  positional: boolean
  /** Whether any structured reference was replaced. */
  changed: boolean
}

/** Text for one reference; `positional` is set when the answer depended on `ctx.current`. */
function replacement(found: FoundReference, ctx: StructuredRefContext, flags: { positional: boolean }): string | null {
  if (found.body === null) {
    const table = findTable(ctx, found.table)
    if (!table) return null
    const resolved = resolveSpecifier(table, { specials: [], thisRow: false, columns: null })
    return resolved.kind === 'range' ? rangeText(table.sheetName, resolved, ctx.current) : resolved.kind === 'error' ? resolved.error : null
  }
  const spec = parseSpecifier(found.body)
  let table: TableInfo | undefined
  if (found.table) {
    table = findTable(ctx, found.table)
    if (!table && ctx.knownElsewhere?.(found.table)) return null
  } else {
    table = implicitTable(ctx, spec)
    if (ctx.current) flags.positional = true
  }
  if (!table || !spec) return '#REF!'
  if (spec.thisRow && ctx.current) flags.positional = true
  const resolved = resolveSpecifier(table, spec, ctx.current)
  if (resolved.kind === 'error') return resolved.error
  if (resolved.kind === 'range') return rangeText(table.sheetName, resolved, ctx.current)
  // This row with no cell to go by: pick the row of whichever cell evaluates it.
  const block = rangeText(table.sheetName, resolved)
  const first = resolved.startRow + 1
  const last = resolved.endRow + 1
  const many = resolved.startColumn !== resolved.endColumn
  return `IF(OR(ROW()<${first},ROW()>${last}),#VALUE!,INDEX(${block},ROW()-${first - 1}${many ? ',0' : ''}))`
}

/**
 * Structured references replaced by A1 references (or Excel's error), with what the result depends on.
 * `only`: replace only the references to that table and leave every other one as written.
 */
export function rewriteStructuredReferencesDetailed(formula: string, ctx: StructuredRefContext, only?: string): RewriteResult {
  const unchanged = { text: formula, positional: false, changed: false }
  if (typeof formula !== 'string' || formula.length < 2) return unchanged
  const names = ctx.tables.length ? tableNamePattern(ctx.tables.map((table) => table.name)) : null
  if (!mayHaveStructuredReferences(formula, names)) return unchanged
  const found = findStructuredReferences(formula)
  if (!found.length) return unchanged
  const flags = { positional: false }
  let out = ''
  let at = 0
  let changed = false
  const own = only !== undefined && ctx.current ? tableAt(ctx, ctx.current.sheetName, ctx.current.row, ctx.current.column) : undefined
  for (const ref of found) {
    if (only !== undefined && key(ref.table || (ref.body === null ? '' : own?.name ?? '')) !== key(only)) continue
    const text = replacement(ref, ctx, flags)
    if (text === null) continue
    out += formula.slice(at, ref.start) + text
    at = ref.end
    changed = true
  }
  if (!changed) return unchanged
  return { text: out + formula.slice(at), positional: flags.positional, changed }
}

/** Structured references in `formula` turned into A1 references the engine understands. Text without any comes back unchanged. */
export function rewriteStructuredReferences(formula: string, ctx: StructuredRefContext): string {
  return rewriteStructuredReferencesDetailed(formula, ctx).text
}

// ------------------------------------------------------------------ text edits

function edit(formula: string, change: (ref: FoundReference) => string | null): string {
  if (typeof formula !== 'string') return formula
  let out = ''
  let at = 0
  let changed = false
  for (const ref of findStructuredReferences(formula)) {
    const text = change(ref)
    if (text === null || text === formula.slice(ref.start, ref.end)) continue
    out += formula.slice(at, ref.start) + text
    at = ref.end
    changed = true
  }
  return changed ? out + formula.slice(at) : formula
}

/** Every reference to table `from` (named in the text) renamed to `to`. */
export function renameTableInFormula(formula: string, from: string, to: string): string {
  if (typeof formula !== 'string' || !formula.toLowerCase().includes(from.toLowerCase())) return formula
  const wanted = key(from)
  return edit(formula, (ref) => (ref.table && key(ref.table) === wanted ? `${to}${ref.body === null ? '' : `[${ref.body}]`}` : null))
}

/**
 * Every reference to column `from` of table `tableName` renamed to `to`. References that
 * name no table (`[@Qty]`) belong to the table holding the formula (`ctx.current`).
 */
export function renameColumnInFormula(formula: string, ctx: StructuredRefContext, tableName: string, from: string, to: string): string {
  if (typeof formula !== 'string' || !formula.includes('[')) return formula
  const wantedTable = key(tableName)
  const wanted = key(from)
  const own = ctx.current ? tableAt(ctx, ctx.current.sheetName, ctx.current.row, ctx.current.column) : undefined
  return edit(formula, (ref) => {
    if (ref.body === null) return null
    const table = ref.table ? ref.table : own?.name
    if (!table || key(table) !== wantedTable) return null
    const spec = parseSpecifier(ref.body)
    if (!spec?.columns || !spec.columns.some((name) => key(name) === wanted)) return null
    const columns = spec.columns.map((name) => (key(name) === wanted ? to : name)) as Specifier['columns']
    return `${ref.table}[${formatSpecifier({ ...spec, columns })}]`
  })
}

/** A reference to a removed table or column becomes #REF!, as in Excel. */
export function removeReferencesInFormula(formula: string, ctx: StructuredRefContext, tableName: string, column?: string): string {
  if (typeof formula !== 'string') return formula
  const wantedTable = key(tableName)
  const own = ctx.current ? tableAt(ctx, ctx.current.sheetName, ctx.current.row, ctx.current.column) : undefined
  return edit(formula, (ref) => {
    const table = ref.table ? ref.table : own?.name
    if (!table || key(table) !== wantedTable) return null
    if (ref.body === null) return column === undefined && findTable(ctx, ref.table) ? '#REF!' : null
    if (column === undefined) return '#REF!'
    const spec = parseSpecifier(ref.body)
    return spec?.columns?.some((name) => key(name) === key(column)) ? '#REF!' : null
  })
}

/**
 * The text Excel stores in a file: every reference names its table and this row is
 * `[#This Row]` (files never hold `@`). References the context cannot place are left.
 */
export function toFileForm(formula: string, ctx: StructuredRefContext): string {
  if (typeof formula !== 'string' || !formula.includes('[')) return formula
  const own = ctx.current ? tableAt(ctx, ctx.current.sheetName, ctx.current.row, ctx.current.column) : undefined
  return edit(formula, (ref) => {
    if (ref.body === null) return null
    const table = ref.table || own?.name
    if (!table) return null
    const spec = parseSpecifier(ref.body)
    if (!spec) return null
    const body = spec.thisRow ? formatSpecifier(spec, true) : ref.body
    return `${table}[${body}]`
  })
}

/**
 * The text Excel shows: `[#This Row],` as `@`, and (with a cell in `ctx`) no table
 * name on references to the table the formula is in, as Excel writes them there.
 */
export function toDisplayForm(formula: string, ctx?: StructuredRefContext): string {
  if (typeof formula !== 'string' || !formula.includes('[')) return formula
  const own = ctx?.current ? tableAt(ctx, ctx.current.sheetName, ctx.current.row, ctx.current.column) : undefined
  return edit(formula, (ref) => {
    if (ref.body === null) return null
    const spec = parseSpecifier(ref.body)
    if (!spec || !spec.thisRow) return null
    const table = own && ref.table && key(ref.table) === key(own.name) ? '' : ref.table
    return `${table}[${formatSpecifier(spec)}]`
  })
}

// ------------------------------------------------------------------ formula entry help

export interface CompletionContext {
  /** Offset in the text where the replaced part starts. */
  from: number
  /** Table the suggestions are for; '' when the reference names none (inside a table). */
  table: string
  /** What has been typed of the item so far. */
  query: string
  /** Whether the item is already inside its own bracket (`Table1[[`, `[@[`), so suggestions close one bracket. */
  inner: boolean
  /** Whether `@` was typed before the query. */
  at: boolean
}

/**
 * Where the caret is inside an unfinished structured reference: after `Table1[`,
 * `Table1[Sa`, `[@`, `Table1[[#Totals],[`…. Null anywhere else.
 */
export function completionAt(text: string, caret: number): CompletionContext | null {
  const before = text.slice(0, caret)
  if (!before.startsWith('=')) return null
  // Not inside a string literal.
  if (((before.match(/"/g) ?? []).length) % 2 === 1) return null
  // The innermost unclosed bracket run that starts a structured reference.
  let depth = 0
  let start = -1
  for (let i = before.length - 1; i >= 0; i--) {
    const ch = before[i]
    if (ch === ']' && before[i - 1] !== "'") depth++
    else if (ch === '[' && before[i - 1] !== "'") {
      if (depth === 0) {
        // Walk out to the outermost unclosed bracket.
        start = i
        let j = i - 1
        let d = 0
        for (; j >= 0; j--) {
          if (before[j] === ']' && before[j - 1] !== "'") d++
          else if (before[j] === '[' && before[j - 1] !== "'") {
            if (d === 0) start = j
            else d--
          } else if (d === 0 && !/[\s,:#@A-Za-z0-9_.']/.test(before[j])) break
        }
        break
      }
      depth--
    }
  }
  if (start < 0) return null
  const nameMatch = /([A-Za-z_\\¡-￿][A-Za-z0-9_.\\?¡-￿]*)$/.exec(before.slice(0, start))
  const table = nameMatch ? nameMatch[1] : ''
  const inside = before.slice(start + 1)
  const lastOpen = inside.lastIndexOf('[')
  const segment = lastOpen >= 0 ? inside.slice(lastOpen + 1) : inside
  if (segment.includes(']')) {
    // Right after `]`: nothing to complete until `,` or `:` and a new `[`.
    return null
  }
  const at = segment.startsWith('@')
  const query = at ? segment.slice(1) : segment
  if (/[,:]/.test(query)) return null
  return { from: caret - query.length, table, query, inner: lastOpen >= 0, at }
}

export interface Completion {
  label: string
  /** Text to insert in place of the query. */
  insert: string
  kind: 'column' | 'special'
}

/** Column names and specials that fit what has been typed. */
export function completionsFor(table: TableInfo, place: CompletionContext): Completion[] {
  const query = place.query.toLowerCase()
  const out: Completion[] = []
  for (const name of table.columns) {
    if (!name.toLowerCase().startsWith(query) && !name.toLowerCase().includes(query)) continue
    const escaped = escapeColumnName(name)
    let insert: string
    if (place.inner) insert = `${escaped}]`
    else if (place.at) insert = needsOwnBrackets(name) ? `[${escaped}]]` : `${escaped}]`
    else insert = needsOwnBrackets(name) ? `[${escaped}]]` : `${escaped}]`
    out.push({ label: name, insert, kind: 'column' })
  }
  if (!place.at) {
    for (const special of ['#All', '#Data', '#Headers', '#Totals', '#This Row']) {
      if (special === '#Headers' && !table.hasHeader) continue
      if (special === '#Totals' && !table.totalsRowCount) continue
      if (!special.toLowerCase().startsWith(query) && !(query === '' || special.toLowerCase().includes(query))) continue
      out.push({ label: special, insert: `${special}]`, kind: 'special' })
    }
    if (!place.inner && '@'.startsWith(query)) out.push({ label: '@ - This Row', insert: '@', kind: 'special' })
  }
  // Names that start with the query first.
  return out.sort((a, b) => Number(!a.label.toLowerCase().startsWith(query)) - Number(!b.label.toLowerCase().startsWith(query)))
}
