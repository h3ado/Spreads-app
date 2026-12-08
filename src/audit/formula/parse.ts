/**
 * A parser for formula text that keeps source positions.
 *
 * The reference graph does NOT use this: which cells a formula reads is asked
 * of the engine (see ../engine.ts). This parser serves the tools that need to
 * know where things are in the text the user typed: Evaluate Formula
 * (underline a sub-expression, replace it by its value), the error-checking
 * rules (R1C1 comparison, numeric literals and the function argument they sit
 * in), Apply Names, and the engine-gap rewrites in src/functions.
 *
 * Pure: no engine, no DOM. Part of the worker bundle through src/functions.
 */

export type TokenKind =
  | 'number' | 'string' | 'error' | 'array'
  /** A cell, a range of cells, whole rows or whole columns, with an optional sheet prefix. */
  | 'ref'
  /** An identifier: a function when `(` follows, otherwise TRUE/FALSE, a defined name or a LET/LAMBDA parameter. */
  | 'name'
  /** A table structured reference: `Table1[Column]`, `[@Column]`. */
  | 'table'
  | 'op' | 'open' | 'close' | 'comma' | 'space'

export interface Token {
  kind: TokenKind
  text: string
  /** Offsets into the formula text, `end` exclusive. */
  start: number
  end: number
}

const SHEET = String.raw`(?:(?:\[[^\]]+\])?(?:'(?:[^']|'')+'|[A-Za-z0-9_.¡-￿]+)!)`
const CELL = String.raw`\$?[A-Za-z]{1,3}\$?[0-9]{1,7}`
const COLS = String.raw`\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}`
const ROWS = String.raw`\$?[0-9]{1,7}:\$?[0-9]{1,7}`
/** `Sheet1!A1:B2`, `A1:Sheet1!B2` is not valid Excel; a second prefix is accepted because Univer writes `Sheet1!A1:Sheet1!B2`. */
const REF = new RegExp(String.raw`^${SHEET}?(?:${CELL}(?::${SHEET}?${CELL})?|${COLS}|${ROWS})(?![A-Za-z0-9_.(¡-￿])`)
const REF_ERROR = new RegExp(String.raw`^${SHEET}#REF!`)
const NUMBER = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/
const NAME = /^[A-Za-z_\\¡-￿][A-Za-z0-9_.\\?¡-￿]*/
const ERROR = /^#(?:N\/A|NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|SPILL!|CALC!|GETTING_DATA|CONNECT!|BLOCKED!|FIELD!|UNKNOWN!|CYCLE!)/i
const OPERATORS = ['<>', '<=', '>=', '+', '-', '*', '/', '^', '&', '=', '<', '>', '%', ':', '#', '@']

/** Reads from an opening bracket to its partner, honouring strings and nesting. Returns the offset after the partner, or -1. */
function matchBracket(text: string, from: number, open: string, close: string): number {
  let depth = 0
  for (let i = from; i < text.length; i++) {
    const ch = text[i]
    if (ch === '"' && open !== '[') {
      i = skipString(text, i) - 1
      if (i < 0) return -1
    } else if (ch === "'" && open === '[') i++ // escape inside a structured reference
    else if (ch === open) depth++
    else if (ch === close && --depth === 0) return i + 1
  }
  return -1
}

/** Offset after the string that starts at `from`; the end of the text when it is not closed. */
function skipString(text: string, from: number): number {
  for (let i = from + 1; i < text.length; i++) {
    if (text[i] !== '"') continue
    if (text[i + 1] === '"') i++
    else return i + 1
  }
  return text.length
}

/**
 * Tokens of a formula, with or without its leading `=`. Offsets refer to the
 * text as given. Never throws: text that fits nothing becomes an `op` token.
 */
export function tokenize(formula: string): Token[] {
  const tokens: Token[] = []
  let i = 0
  const push = (kind: TokenKind, end: number) => {
    tokens.push({ kind, text: formula.slice(i, end), start: i, end })
    i = end
  }
  if (formula[0] === '=') i = 1
  while (i < formula.length) {
    const ch = formula[i]
    const rest = formula.slice(i)
    let m: RegExpExecArray | null
    if (/\s/.test(ch)) {
      push('space', i + /^\s+/.exec(rest)![0].length)
    } else if (ch === '"') {
      push('string', skipString(formula, i))
    } else if (ch === '{') {
      const end = matchBracket(formula, i, '{', '}')
      push('array', end < 0 ? formula.length : end)
    } else if (ch === '(') push('open', i + 1)
    else if (ch === ')') push('close', i + 1)
    else if (ch === ',' || ch === ';') push('comma', i + 1)
    else if ((m = REF_ERROR.exec(rest)) || (m = ERROR.exec(rest))) push('error', i + m[0].length)
    else if ((m = REF.exec(rest))) push('ref', i + m[0].length)
    else if (ch === '[') {
      const end = matchBracket(formula, i, '[', ']')
      push('table', end < 0 ? formula.length : end)
    } else if ((m = NUMBER.exec(rest)) && !/^[A-Za-z_]/.test(rest.slice(m[0].length))) push('number', i + m[0].length)
    else if (ch === "'") {
      // A quoted sheet name that the reference pattern did not take, e.g. before a defined name: 'My Sheet'!Total.
      const quoted = /^'(?:[^']|'')+'!/.exec(rest)
      const name = quoted && NAME.exec(rest.slice(quoted[0].length))
      if (quoted && name) push('name', i + quoted[0].length + name[0].length)
      else push('op', i + 1)
    } else if ((m = NAME.exec(rest))) {
      let end = i + m[0].length
      // Sheet-scoped name (Sheet1!Total) or a table reference (Table1[Col]).
      if (formula[end] === '!') {
        const scoped = NAME.exec(formula.slice(end + 1))
        if (scoped) end += 1 + scoped[0].length
      }
      if (formula[end] === '[') {
        const close = matchBracket(formula, end, '[', ']')
        push('table', close < 0 ? formula.length : close)
      } else push('name', end)
    } else {
      const op = OPERATORS.find((candidate) => rest.startsWith(candidate))
      push('op', i + (op?.length ?? 1))
    }
  }
  return tokens
}

// ------------------------------------------------------------------ the tree

export type Node =
  | { kind: 'number' | 'string' | 'error' | 'array' | 'boolean' | 'ref' | 'name' | 'table'; text: string; start: number; end: number }
  /** A function call. `args` holds null where an argument was left empty: `IF(A1,,2)`. */
  | { kind: 'call'; name: string; args: Array<Node | null>; start: number; end: number; nameEnd: number }
  /** Calling the result of an expression: `LAMBDA(x,x*2)(5)`. */
  | { kind: 'invoke'; callee: Node; args: Array<Node | null>; start: number; end: number }
  | { kind: 'unary'; op: string; operand: Node; start: number; end: number }
  | { kind: 'postfix'; op: string; operand: Node; start: number; end: number }
  /** `op` is an operator, or ' ' for the intersection of two references. */
  | { kind: 'binary'; op: string; left: Node; right: Node; start: number; end: number }
  | { kind: 'paren'; inner: Node; start: number; end: number }

export class FormulaSyntaxError extends Error {}

/** Binding powers. Excel: comparison < & < +- < * / < ^ < unary minus < % < intersection < range. */
const INFIX: Record<string, number> = {
  '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1,
  '&': 2,
  '+': 3, '-': 3,
  '*': 4, '/': 4,
  '^': 5,
  ' ': 8,
  ':': 9,
}
const PREFIX_POWER = 6
const POSTFIX_POWER = 7

/**
 * The expression tree of a formula (text with or without its leading `=`).
 * Throws FormulaSyntaxError for text that is not one complete expression.
 */
export function parseFormula(formula: string): Node {
  const all = tokenize(formula)
  let at = 0
  /** Skips whitespace; reports whether any was skipped. */
  const skipSpace = () => {
    let skipped = false
    while (all[at]?.kind === 'space') {
      at++
      skipped = true
    }
    return skipped
  }
  const fail = (message: string): never => {
    throw new FormulaSyntaxError(message)
  }
  const startsOperand = (token: Token | undefined) =>
    !!token && (token.kind === 'ref' || token.kind === 'name' || token.kind === 'table' || token.kind === 'open')

  const args = (): { list: Array<Node | null>; end: number } => {
    // `at` is just past the opening parenthesis.
    const list: Array<Node | null> = []
    skipSpace()
    if (all[at]?.kind === 'close') return { list, end: all[at++].end }
    for (;;) {
      skipSpace()
      if (all[at]?.kind === 'comma' || all[at]?.kind === 'close') list.push(null)
      else list.push(expression(0))
      skipSpace()
      const token = all[at++]
      if (!token) return fail('A closing parenthesis is missing.')
      if (token.kind === 'close') return { list, end: token.end }
      if (token.kind !== 'comma') return fail(`Unexpected "${token.text}".`)
    }
  }

  const primary = (): Node => {
    skipSpace()
    const token = all[at++]
    if (!token) return fail('The formula ends unexpectedly.')
    const { start, end, text } = token
    switch (token.kind) {
      case 'number': case 'string': case 'error': case 'array': case 'ref': case 'table':
        return { kind: token.kind, text, start, end }
      case 'name': {
        if (all[at]?.kind === 'open') {
          at++
          const { list, end: close } = args()
          return { kind: 'call', name: text, args: list, start, end: close, nameEnd: end }
        }
        const upper = text.toUpperCase()
        return { kind: upper === 'TRUE' || upper === 'FALSE' ? 'boolean' : 'name', text, start, end }
      }
      case 'open': {
        const inner = expression(0)
        skipSpace()
        const close = all[at++]
        if (close?.kind !== 'close') return fail('A closing parenthesis is missing.')
        return { kind: 'paren', inner, start, end: close.end }
      }
      case 'op':
        if (text === '-' || text === '+' || text === '@') {
          const operand = expression(PREFIX_POWER)
          return { kind: 'unary', op: text, operand, start, end: operand.end }
        }
        return fail(`Unexpected "${text}".`)
      default:
        return fail(`Unexpected "${text}".`)
    }
  }

  const expression = (minPower: number): Node => {
    let left = primary()
    for (;;) {
      const mark = at
      const spaced = skipSpace()
      const token = all[at]
      if (!token) break
      // Calling whatever came before: LAMBDA(...)(5), or a parenthesised lambda.
      if (token.kind === 'open' && !spaced && (left.kind === 'call' || left.kind === 'invoke' || left.kind === 'paren')) {
        at++
        const { list, end } = args()
        left = { kind: 'invoke', callee: left, args: list, start: left.start, end }
        continue
      }
      if (token.kind === 'op' && (token.text === '%' || token.text === '#')) {
        if (POSTFIX_POWER < minPower) {
          at = mark
          break
        }
        at++
        left = { kind: 'postfix', op: token.text, operand: left, start: left.start, end: token.end }
        continue
      }
      let op: string | null = null
      if (token.kind === 'op' && INFIX[token.text] !== undefined) op = token.text
      // Whitespace between two operands is the intersection operator.
      else if (spaced && startsOperand(token) && isReferenceLike(left)) op = ' '
      if (op === null || INFIX[op] < minPower) {
        at = mark
        break
      }
      if (op !== ' ') at++
      // Every binary operator in Excel associates to the left, exponent included.
      const right = expression(INFIX[op] + 1)
      left = { kind: 'binary', op, left, right, start: left.start, end: right.end }
    }
    return left
  }

  const root = expression(0)
  skipSpace()
  if (at < all.length) fail(`Unexpected "${all[at].text}".`)
  return root
}

function isReferenceLike(node: Node): boolean {
  return node.kind === 'ref' || node.kind === 'name' || node.kind === 'table' || node.kind === 'paren'
    || node.kind === 'call' || (node.kind === 'binary' && (node.op === ':' || node.op === ' '))
}

/** Direct children in source order. */
export function childrenOf(node: Node): Node[] {
  switch (node.kind) {
    case 'call': return node.args.filter((arg): arg is Node => arg !== null)
    case 'invoke': return [node.callee, ...node.args.filter((arg): arg is Node => arg !== null)]
    case 'unary': case 'postfix': return [node.operand]
    case 'binary': return [node.left, node.right]
    case 'paren': return [node.inner]
    default: return []
  }
}

/** Depth-first, parents before children. `parents` is the chain from the root. */
export function walk(node: Node, visit: (node: Node, parents: Node[]) => void, parents: Node[] = []): void {
  visit(node, parents)
  const chain = [...parents, node]
  for (const child of childrenOf(node)) walk(child, visit, chain)
}

// --------------------------------------------------------------- references

export interface ParsedRef {
  /** Sheet name without quotes, when the reference names one. */
  sheet?: string
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
  /** Which parts carry a `$`. Whole rows have no columns and the other way round. */
  absolute: { startRow: boolean; endRow: boolean; startColumn: boolean; endColumn: boolean }
  wholeRows: boolean
  wholeColumns: boolean
}

export const MAX_ROW = 1048575
export const MAX_COLUMN = 16383

function columnIndex(name: string): number {
  let n = 0
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n - 1
}

export function columnLabel(index: number): string {
  let n = index + 1
  let name = ''
  while (n > 0) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name
    n = Math.floor((n - 1) / 26)
  }
  return name
}

const REF_PARTS = new RegExp(String.raw`^(${SHEET})?(.*)$`)
const CELL_PARTS = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/

/** Splits a `ref` token. Null for text that is not a reference. */
export function parseRef(text: string): ParsedRef | null {
  const m = REF_PARTS.exec(text)
  if (!m) return null
  const sheet = m[1] ? unquoteSheet(m[1].slice(0, -1)) : undefined
  let [a, b] = m[2].split(':') as [string, string | undefined]
  // The second half may repeat the sheet prefix.
  if (b !== undefined) b = b.replace(new RegExp(`^${SHEET}`), '')
  const cellA = CELL_PARTS.exec(a)
  const cellB = b === undefined ? cellA : CELL_PARTS.exec(b)
  if (cellA && cellB) {
    const rows = [Number(cellA[4]) - 1, Number(cellB[4]) - 1]
    const columns = [columnIndex(cellA[2]), columnIndex(cellB[2])]
    const swapRows = rows[0] > rows[1]
    const swapColumns = columns[0] > columns[1]
    return {
      sheet,
      startRow: Math.min(...rows),
      endRow: Math.max(...rows),
      startColumn: Math.min(...columns),
      endColumn: Math.max(...columns),
      absolute: {
        startRow: (swapRows ? cellB : cellA)[3] === '$',
        endRow: (swapRows ? cellA : cellB)[3] === '$',
        startColumn: (swapColumns ? cellB : cellA)[1] === '$',
        endColumn: (swapColumns ? cellA : cellB)[1] === '$',
      },
      wholeRows: false,
      wholeColumns: false,
    }
  }
  if (b === undefined) return null
  const columnPair = [/^(\$?)([A-Za-z]{1,3})$/.exec(a), /^(\$?)([A-Za-z]{1,3})$/.exec(b)]
  if (columnPair[0] && columnPair[1]) {
    const columns = [columnIndex(columnPair[0][2]), columnIndex(columnPair[1][2])]
    return {
      sheet,
      startRow: 0,
      endRow: MAX_ROW,
      startColumn: Math.min(...columns),
      endColumn: Math.max(...columns),
      absolute: { startRow: true, endRow: true, startColumn: columnPair[0][1] === '$', endColumn: columnPair[1][1] === '$' },
      wholeRows: false,
      wholeColumns: true,
    }
  }
  const rowPair = [/^(\$?)(\d+)$/.exec(a), /^(\$?)(\d+)$/.exec(b)]
  if (rowPair[0] && rowPair[1]) {
    const rows = [Number(rowPair[0][2]) - 1, Number(rowPair[1][2]) - 1]
    return {
      sheet,
      startRow: Math.min(...rows),
      endRow: Math.max(...rows),
      startColumn: 0,
      endColumn: MAX_COLUMN,
      absolute: { startRow: rowPair[0][1] === '$', endRow: rowPair[1][1] === '$', startColumn: true, endColumn: true },
      wholeRows: true,
      wholeColumns: false,
    }
  }
  return null
}

export function unquoteSheet(name: string): string {
  const bare = name.replace(/^\[[^\]]+\]/, '')
  return bare.startsWith("'") ? bare.slice(1, -1).replace(/''/g, "'") : bare
}

/** Quotes a sheet name when a formula needs it quoted. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

/**
 * The formula with every reference written relative to the cell that holds it
 * (R1C1 notation), so two formulas that "do the same thing" in different cells
 * compare equal. Text outside references is upper-cased and whitespace dropped.
 * Null when the text cannot be tokenized into anything meaningful.
 */
export function toRelativeForm(formula: string, row: number, column: number): string {
  let out = ''
  for (const token of tokenize(formula)) {
    if (token.kind === 'space') continue
    if (token.kind === 'string' || token.kind === 'array') {
      out += token.text
      continue
    }
    const ref = token.kind === 'ref' ? parseRef(token.text) : null
    if (!ref) {
      out += token.text.toUpperCase()
      continue
    }
    const part = (letter: string, index: number, absolute: boolean, origin: number) =>
      absolute ? `${letter}${index + 1}` : index === origin ? letter : `${letter}[${index - origin}]`
    const { absolute } = ref
    const first = (ref.wholeColumns ? '' : part('R', ref.startRow, absolute.startRow, row))
      + (ref.wholeRows ? '' : part('C', ref.startColumn, absolute.startColumn, column))
    const last = (ref.wholeColumns ? '' : part('R', ref.endRow, absolute.endRow, row))
      + (ref.wholeRows ? '' : part('C', ref.endColumn, absolute.endColumn, column))
    const single = !ref.wholeRows && !ref.wholeColumns && !token.text.includes(':')
    out += `${ref.sheet !== undefined ? `${quoteSheet(ref.sheet).toUpperCase()}!` : ''}${single ? first : `${first}:${last}`}`
  }
  return out
}
