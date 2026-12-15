/**
 * What the measure editor needs from the language: highlighting that never fails on
 * half-typed text, and suggestions for the word at the caret. Pure.
 */
import { DAX_FUNCTIONS, DAX_KEYWORDS } from './functions'
import { columnRef, DaxError, type Token, tableRef, tokenize } from './parser'

export type HighlightKind = 'fn' | 'keyword' | 'table' | 'column' | 'measure' | 'str' | 'num' | 'op' | 'comment' | 'space' | 'text' | 'error'

export interface Highlight {
  kind: HighlightKind
  text: string
  at: number
}

export interface Catalog {
  tables: ReadonlyArray<{ name: string; columns: readonly string[] }>
  measures: readonly string[]
  /** The table of the measure being edited: its columns are offered after a bare `[`. */
  home?: string
}

/** Tokens of possibly unfinished text: from the first thing that does not tokenize, one `error` run. */
function looseTokens(text: string): Array<Token & { error?: boolean }> {
  try {
    return tokenize(text)
  } catch (error) {
    // Everything before the error's position tokenizes (errors point at the token that failed).
    const at = error instanceof DaxError ? Math.min(error.at, text.length) : 0
    const good = at > 0 ? looseTokens(text.slice(0, at)).filter((token) => token.kind !== 'end') : []
    return [...good, { kind: 'op', text: text.slice(at), at, end: text.length, error: true }]
  }
}

/** Runs of text with a kind each, covering the whole text in order. */
export function highlight(text: string, catalog?: Catalog): Highlight[] {
  const measures = new Set((catalog?.measures ?? []).map((name) => name.toLowerCase()))
  const tokens = looseTokens(text).filter((token) => token.kind !== 'end')
  const out: Highlight[] = []
  tokens.forEach((token, i) => {
    const slice = text.slice(token.at, token.end)
    if (token.error) {
      out.push({ kind: 'error', text: slice, at: token.at })
      return
    }
    const next = tokens.slice(i + 1).find((t) => t.kind !== 'space' && t.kind !== 'comment')
    const previous = tokens[i - 1]
    let kind: HighlightKind
    switch (token.kind) {
      case 'word': {
        const upper = token.text.toUpperCase()
        if (next?.kind === 'op' && next.text === '(') kind = 'fn'
        else if (next?.kind === 'col' && next.at === token.end) kind = 'table'
        else if ((DAX_KEYWORDS as readonly string[]).includes(upper) || upper === 'TRUE' || upper === 'FALSE' || upper === 'NOT') kind = 'keyword'
        else kind = 'table'
        break
      }
      case 'table':
        kind = 'table'
        break
      case 'col': {
        const qualified = previous && (previous.kind === 'word' || previous.kind === 'table') && previous.end === token.at
        kind = !qualified && measures.has(token.text.toLowerCase()) ? 'measure' : 'column'
        break
      }
      case 'str':
        kind = 'str'
        break
      case 'num':
        kind = 'num'
        break
      case 'comment':
        kind = 'comment'
        break
      case 'space':
        kind = 'space'
        break
      default:
        kind = 'op'
    }
    out.push({ kind, text: slice, at: token.at })
  })
  return out
}

export interface Suggestion {
  label: string
  /** Text that replaces `from..to`. */
  insert: string
  kind: 'function' | 'table' | 'column' | 'measure'
  detail: string
}

export interface Suggestions {
  from: number
  to: number
  items: Suggestion[]
}

const MAX = 12

/** Where the caret is: inside text, a bracketed name, a quoted table name, or a plain word. */
function contextAt(text: string, caret: number): { kind: 'none' | 'bracket' | 'quote' | 'word'; start: number } {
  let state: 'code' | 'str' | 'bracket' | 'quote' = 'code'
  let start = 0
  for (let i = 0; i < caret; i++) {
    const ch = text[i]
    if (state === 'code') {
      if (ch === '"') state = 'str'
      else if (ch === '[') {
        state = 'bracket'
        start = i
      } else if (ch === "'") {
        state = 'quote'
        start = i
      } else if ((ch === '/' && text[i + 1] === '/') || (ch === '-' && text[i + 1] === '-')) {
        const end = text.indexOf('\n', i)
        if (end < 0 || end >= caret) return { kind: 'none', start: caret }
        i = end
      }
    } else if (state === 'str') {
      if (ch === '"') state = 'code'
    } else if (state === 'bracket') {
      if (ch === ']') {
        if (text[i + 1] === ']' && i + 1 < caret) i++
        else state = 'code'
      }
    } else if (ch === "'") {
      if (text[i + 1] === "'" && i + 1 < caret) i++
      else state = 'code'
    }
  }
  if (state === 'str') return { kind: 'none', start: caret }
  if (state === 'bracket') return { kind: 'bracket', start }
  if (state === 'quote') return { kind: 'quote', start }
  const word = /[A-Za-z_À-￿][A-Za-z0-9_.À-￿]*$/.exec(text.slice(0, caret))
  return word ? { kind: 'word', start: caret - word[0].length } : { kind: 'none', start: caret }
}

const starts = (name: string, prefix: string) => name.toLowerCase().startsWith(prefix.toLowerCase())
const contains = (name: string, prefix: string) => name.toLowerCase().includes(prefix.toLowerCase())

/** Ranks names starting with the prefix first, then names containing it. */
function rank<T>(items: T[], name: (item: T) => string, prefix: string): T[] {
  if (!prefix) return items
  return [...items.filter((item) => starts(name(item), prefix)), ...items.filter((item) => !starts(name(item), prefix) && contains(name(item), prefix))]
}

/** Suggestions for the caret position, or null when there is nothing to offer. */
export function suggest(text: string, caret: number, catalog: Catalog): Suggestions | null {
  const at = contextAt(text, caret)
  // The rest of a name already typed after the caret is replaced too.
  const restOf = (pattern: RegExp) => {
    const match = pattern.exec(text.slice(caret))
    return caret + (match ? match[0].length : 0)
  }
  if (at.kind === 'bracket') {
    const prefix = text.slice(at.start + 1, caret)
    const before = text.slice(0, at.start)
    const quoted = /'((?:[^']|'')+)'$/.exec(before)
    const plain = /([A-Za-z_À-￿][A-Za-z0-9_.À-￿]*)$/.exec(before)
    const tableName = quoted ? quoted[1].replace(/''/g, "'") : plain ? plain[1] : null
    const to = restOf(/^(?:[^\]]|\]\])*\]?/)
    if (tableName) {
      const table = catalog.tables.find((t) => t.name.toLowerCase() === tableName.toLowerCase())
      if (!table) return null
      const items = rank([...table.columns], (c) => c, prefix).slice(0, MAX)
        .map((column): Suggestion => ({ label: column, insert: `[${column.replace(/]/g, ']]')}]`, kind: 'column', detail: `Column of ${table.name}` }))
      return items.length ? { from: at.start, to, items } : null
    }
    const measures = rank([...catalog.measures], (m) => m, prefix).map((name): Suggestion => ({ label: name, insert: `[${name.replace(/]/g, ']]')}]`, kind: 'measure', detail: 'Measure' }))
    const home = catalog.tables.find((t) => t.name === catalog.home)
    const columns = home ? rank([...home.columns], (c) => c, prefix).map((column): Suggestion => ({ label: column, insert: `[${column.replace(/]/g, ']]')}]`, kind: 'column', detail: `Column of ${home.name}` })) : []
    const items = [...measures, ...columns].slice(0, MAX)
    return items.length ? { from: at.start, to, items } : null
  }
  if (at.kind === 'quote') {
    const prefix = text.slice(at.start + 1, caret)
    const to = restOf(/^(?:[^']|'')*'?/)
    const items = rank([...catalog.tables], (t) => t.name, prefix).slice(0, MAX)
      .map((table): Suggestion => ({ label: table.name, insert: tableRef(table.name).startsWith("'") ? tableRef(table.name) : `'${table.name}'`, kind: 'table', detail: `Table, ${table.columns.length} columns` }))
    return items.length ? { from: at.start, to, items } : null
  }
  if (at.kind === 'word') {
    const prefix = text.slice(at.start, caret)
    const to = restOf(/^[A-Za-z0-9_.À-￿]*/)
    const functions = rank([...DAX_FUNCTIONS], (fn) => fn.name, prefix).filter((fn) => starts(fn.name, prefix))
      .map((fn): Suggestion => ({ label: fn.name, insert: `${fn.name}(`, kind: 'function', detail: fn.signature }))
    const tables = rank([...catalog.tables], (t) => t.name, prefix)
      .map((table): Suggestion => ({ label: table.name, insert: tableRef(table.name), kind: 'table', detail: `Table, ${table.columns.length} columns` }))
    // Typing a table name then a column: offer Table[Column] directly too.
    const columns = catalog.tables.flatMap((table) => (starts(table.name, prefix) ? table.columns.map((column): Suggestion => ({ label: `${table.name}[${column}]`, insert: columnRef(table.name, column), kind: 'column', detail: `Column of ${table.name}` })) : []))
    const items = [...functions, ...tables, ...columns].slice(0, MAX)
    return items.length ? { from: at.start, to, items } : null
  }
  return null
}

/** Applies a suggestion: the new text and where the caret goes. */
export function applySuggestion(text: string, suggestions: Suggestions, item: Suggestion): { text: string; caret: number } {
  const next = text.slice(0, suggestions.from) + item.insert + text.slice(suggestions.to)
  return { text: next, caret: suggestions.from + item.insert.length }
}

// ------------------------------------------------------------------ formats

export type FormatKind = 'general' | 'number' | 'percent' | 'currency'

/** A number format pattern from a kind and a number of decimals. */
export function formatPattern(kind: FormatKind, decimals: number): string {
  const d = Math.max(0, Math.min(10, Math.floor(decimals)))
  const fraction = d ? `.${'0'.repeat(d)}` : ''
  switch (kind) {
    case 'general':
      return ''
    case 'number':
      return `#,##0${fraction}`
    case 'percent':
      return `0${fraction}%`
    case 'currency':
      return `$#,##0${fraction}`
  }
}

/** The kind and decimals of a pattern written by `formatPattern` (others count as number formats). */
export function parseFormat(pattern: string | undefined): { kind: FormatKind; decimals: number } {
  if (!pattern) return { kind: 'general', decimals: 2 }
  const decimals = /\.(0+)/.exec(pattern)?.[1].length ?? 0
  if (pattern.endsWith('%')) return { kind: 'percent', decimals }
  if (pattern.startsWith('$')) return { kind: 'currency', decimals }
  return { kind: 'number', decimals }
}

/** A value shown the way a pattern from `formatPattern` would show it (for the preview). */
export function formatValue(value: number | null, pattern: string | undefined): string {
  if (value === null) return '(blank)'
  const { kind, decimals } = parseFormat(pattern)
  const fixed = (n: number) => n.toLocaleString('en-US', { minimumFractionDigits: decimals, maximumFractionDigits: decimals })
  switch (kind) {
    case 'general':
      return String(Number(value.toPrecision(12)))
    case 'number':
      return fixed(value)
    case 'percent':
      return `${(value * 100).toFixed(decimals)}%`
    case 'currency':
      return value < 0 ? `-$${fixed(-value)}` : `$${fixed(value)}`
  }
}
