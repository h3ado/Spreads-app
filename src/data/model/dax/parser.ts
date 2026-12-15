/**
 * The DAX-like measure language: tokens and syntax tree. Pure.
 *
 *   Total Sales := SUM(Sales[Amount])
 *   Sales West  := CALCULATE([Total Sales], Region[Name] = "West")
 *   Sales YTD   := TOTALYTD([Total Sales], 'Date'[Date])
 *
 * Nothing here knows about tables or SQL: `compile.ts` gives the tree its meaning.
 * Every node keeps its source position (`at`..`end`, offsets into the text) so
 * errors can point at what is wrong.
 */

export class DaxError extends Error {
  constructor(message: string, readonly at = 0, readonly end = at) {
    super(message)
  }
}

export type TokenKind = 'num' | 'str' | 'col' | 'table' | 'word' | 'op' | 'comment' | 'space' | 'end'

export interface Token {
  kind: TokenKind
  /** Number value for `num`, unescaped text for `str`, `col` (inside the brackets) and `table` (inside the quotes), else the source text. */
  text: string
  at: number
  end: number
}

const OPERATORS = [':=', '==', '<>', '<=', '>=', '&&', '||', '=', '<', '>', '+', '-', '*', '/', '^', '&', '(', ')', ',', '{', '}', ';']

/**
 * Splits text into tokens, including spaces and comments (the editor highlights
 * them; the parser skips them). Throws a positioned `DaxError` on an unclosed
 * string, bracket or quote, or a character the language does not use.
 */
export function tokenize(text: string): Token[] {
  const out: Token[] = []
  let i = 0
  const closed = (open: string, close: string, kind: TokenKind, what: string) => {
    const start = i
    let value = ''
    i++
    for (;;) {
      if (i >= text.length) throw new DaxError(`This ${what} is not closed: add ${close}.`, start, text.length)
      const ch = text[i]
      if (ch === close) {
        // A doubled closing character stands for itself.
        if (text[i + 1] === close) {
          value += close
          i += 2
          continue
        }
        i++
        break
      }
      value += ch
      i++
    }
    out.push({ kind, text: value, at: start, end: i })
    void open
  }
  while (i < text.length) {
    const ch = text[i]
    const start = i
    if (/\s/.test(ch)) {
      while (i < text.length && /\s/.test(text[i])) i++
      out.push({ kind: 'space', text: text.slice(start, i), at: start, end: i })
      continue
    }
    if ((ch === '/' && text[i + 1] === '/') || (ch === '-' && text[i + 1] === '-')) {
      while (i < text.length && text[i] !== '\n') i++
      out.push({ kind: 'comment', text: text.slice(start, i), at: start, end: i })
      continue
    }
    if (ch === '/' && text[i + 1] === '*') {
      const close = text.indexOf('*/', i + 2)
      if (close < 0) throw new DaxError('This comment is not closed: add */.', start, text.length)
      i = close + 2
      out.push({ kind: 'comment', text: text.slice(start, i), at: start, end: i })
      continue
    }
    if (ch === '"') {
      closed('"', '"', 'str', 'text')
      continue
    }
    if (ch === '[') {
      closed('[', ']', 'col', 'column or measure name')
      continue
    }
    if (ch === "'") {
      closed("'", "'", 'table', 'table name')
      continue
    }
    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(text[i + 1] ?? ''))) {
      const match = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/.exec(text.slice(i))!
      i += match[0].length
      out.push({ kind: 'num', text: match[0], at: start, end: i })
      continue
    }
    if (/[A-Za-z_À-￿]/.test(ch)) {
      while (i < text.length && /[A-Za-z0-9_.À-￿]/.test(text[i])) i++
      out.push({ kind: 'word', text: text.slice(start, i), at: start, end: i })
      continue
    }
    const op = OPERATORS.find((candidate) => text.startsWith(candidate, i))
    if (!op) throw new DaxError(`"${ch}" cannot be used here.`, start, start + 1)
    i += op.length
    out.push({ kind: 'op', text: op, at: start, end: i })
  }
  out.push({ kind: 'end', text: '', at: text.length, end: text.length })
  return out
}

// ------------------------------------------------------------------- tree

interface Span {
  at: number
  end: number
}

export type Node = Span & (
  | { k: 'num'; v: number }
  | { k: 'str'; v: string }
  | { k: 'bool'; v: boolean }
  /** `Table[Column]`, `'Table'[Column]` or `[Name]` (a measure, or a column in a row context). */
  | { k: 'col'; table?: string; name: string }
  /** A bare name or a quoted `'Table'`: a table, or a keyword such as MONTH in DATEADD. */
  | { k: 'name'; name: string; quoted: boolean }
  | { k: 'call'; name: string; args: Node[] }
  | { k: 'bin'; op: BinaryOp; l: Node; r: Node }
  | { k: 'neg'; e: Node }
  | { k: 'not'; e: Node }
)

export type BinaryOp = '+' | '-' | '*' | '/' | '^' | '&' | '=' | '==' | '<>' | '<' | '>' | '<=' | '>=' | '&&' | '||'

const COMPARISONS = new Set(['=', '==', '<>', '<', '>', '<=', '>='])

/**
 * Parses an expression. Precedence, highest first (as DAX): `^`, sign, `* /`,
 * `+ -`, `&`, comparisons, NOT, `&&`, `||`. So `-2^2` is -4 and `1 + 2 & "x"` is "3x".
 */
export function parse(text: string): Node {
  const tokens = tokenize(text).filter((token) => token.kind !== 'space' && token.kind !== 'comment')
  let pos = 0
  const peek = () => tokens[pos]
  const next = () => tokens[pos++]
  const isOp = (op: string) => peek().kind === 'op' && peek().text === op
  const isWord = (word: string) => peek().kind === 'word' && peek().text.toUpperCase() === word
  const expect = (op: string, what: string) => {
    const token = peek()
    if (token.kind !== 'op' || token.text !== op) throw unexpected(token, what)
    return next()
  }
  const unexpected = (token: Token, wanted?: string): DaxError => {
    if (token.kind === 'end') return new DaxError(wanted ? `The formula ends too early: expected ${wanted}.` : 'The formula ends too early.', token.at, token.end)
    const shown = token.kind === 'str' ? `"${token.text}"` : token.kind === 'col' ? `[${token.text}]` : token.kind === 'table' ? `'${token.text}'` : token.text
    return new DaxError(`Unexpected ${shown}${wanted ? `: expected ${wanted}` : ''}.`, token.at, token.end)
  }
  const span = (at: number, end: number) => ({ at, end })

  const binary = (ops: (token: Token) => boolean, operand: () => Node) => (): Node => {
    let left = operand()
    while (ops(peek())) {
      const op = next().text as BinaryOp
      const right = operand()
      left = { k: 'bin', op, l: left, r: right, ...span(left.at, right.end) }
    }
    return left
  }

  const primary = (): Node => {
    const token = peek()
    switch (token.kind) {
      case 'num': {
        next()
        return { k: 'num', v: Number(token.text), ...span(token.at, token.end) }
      }
      case 'str':
        next()
        return { k: 'str', v: token.text, ...span(token.at, token.end) }
      case 'col':
        next()
        if (!token.text.trim()) throw new DaxError('A name in brackets cannot be empty.', token.at, token.end)
        return { k: 'col', name: token.text, ...span(token.at, token.end) }
      case 'table': {
        next()
        if (!token.text.trim()) throw new DaxError('A table name in quotes cannot be empty.', token.at, token.end)
        if (peek().kind === 'col') {
          const column = next()
          return { k: 'col', table: token.text, name: column.text, ...span(token.at, column.end) }
        }
        return { k: 'name', name: token.text, quoted: true, ...span(token.at, token.end) }
      }
      case 'word': {
        next()
        const upper = token.text.toUpperCase()
        if (upper === 'VAR' || upper === 'RETURN' || upper === 'EVALUATE' || upper === 'DEFINE') {
          throw new DaxError(`${upper} is not supported in measures here. Write the expression directly, or split it into other measures.`, token.at, token.end)
        }
        if (isOp('(')) {
          next()
          const args: Node[] = []
          if (!isOp(')')) {
            for (;;) {
              args.push(expression())
              if (isOp(',')) {
                next()
                continue
              }
              break
            }
          }
          const close = expect(')', `"," or ")" to close ${upper}(`)
          if (upper === 'TRUE' || upper === 'FALSE') {
            if (args.length) throw new DaxError(`${upper}() takes no arguments.`, token.at, close.end)
            return { k: 'bool', v: upper === 'TRUE', ...span(token.at, close.end) }
          }
          return { k: 'call', name: upper, args, ...span(token.at, close.end) }
        }
        if (peek().kind === 'col') {
          const column = next()
          return { k: 'col', table: token.text, name: column.text, ...span(token.at, column.end) }
        }
        if (upper === 'TRUE' || upper === 'FALSE') return { k: 'bool', v: upper === 'TRUE', ...span(token.at, token.end) }
        return { k: 'name', name: token.text, quoted: false, ...span(token.at, token.end) }
      }
      case 'op':
        if (token.text === '(') {
          next()
          const inner = expression()
          const close = expect(')', '")"')
          return { ...inner, ...span(token.at, close.end) }
        }
        if (token.text === '{') throw new DaxError('Table constructors { … } are not supported.', token.at, token.end)
        throw unexpected(token, 'a value, a column or a function')
      default:
        throw unexpected(token, 'a value, a column or a function')
    }
  }

  // `^` binds tighter than a sign; its right side may carry one (2^-1).
  const signed = (): Node => {
    const token = peek()
    if (token.kind === 'op' && (token.text === '-' || token.text === '+')) {
      next()
      const operand = signed()
      return token.text === '-' ? { k: 'neg', e: operand, ...span(token.at, operand.end) } : { ...operand, ...span(token.at, operand.end) }
    }
    return power()
  }
  const power = (): Node => {
    let left = primary()
    while (isOp('^')) {
      next()
      const right = powerOperand()
      left = { k: 'bin', op: '^', l: left, r: right, ...span(left.at, right.end) }
    }
    return left
  }
  const powerOperand = (): Node => {
    const token = peek()
    if (token.kind === 'op' && (token.text === '-' || token.text === '+')) {
      next()
      const operand = powerOperand()
      return token.text === '-' ? { k: 'neg', e: operand, ...span(token.at, operand.end) } : operand
    }
    return primary()
  }
  const opIn = (set: readonly string[]) => (token: Token) => token.kind === 'op' && set.includes(token.text)
  const product = binary(opIn(['*', '/']), signed)
  const sum = binary(opIn(['+', '-']), product)
  const concat = binary(opIn(['&']), sum)
  const comparison = binary((token) => token.kind === 'op' && COMPARISONS.has(token.text), concat)
  const negation = (): Node => {
    // NOT x, and NOT(x) which reads the same way.
    if (isWord('NOT')) {
      const token = next()
      const operand = negation()
      return { k: 'not', e: operand, ...span(token.at, operand.end) }
    }
    return comparison()
  }
  const conjunction = binary(opIn(['&&']), negation)
  const disjunction = binary(opIn(['||']), conjunction)
  function expression(): Node {
    return disjunction()
  }

  if (peek().kind === 'end') throw new DaxError('The formula is empty.', 0, 0)
  const tree = expression()
  if (peek().kind !== 'end') {
    const token = peek()
    if (token.kind === 'op' && token.text === ':=') throw new DaxError('":=" can only follow the measure name at the start.', token.at, token.end)
    throw unexpected(token, 'an operator or the end of the formula')
  }
  return tree
}

/**
 * `Name := expression` as typed in one box. The name may be bracketed (`[Total Sales] := …`)
 * or plain words; a missing `:=` gives a null name.
 */
export function parseDefinition(text: string): { name: string | null; expression: string; offset: number } {
  // The first := outside text, brackets and quotes.
  let quote: string | null = null
  for (let i = 0; i < text.length - 1; i++) {
    const ch = text[i]
    if (quote) {
      if (ch === quote) quote = null
      continue
    }
    if (ch === '"' || ch === "'") quote = ch
    else if (ch === '[') quote = ']'
    else if (ch === '(') break
    else if (ch === ':' && text[i + 1] === '=') {
      let name = text.slice(0, i).trim()
      if (name.startsWith('[') && name.endsWith(']')) name = name.slice(1, -1).replace(/]]/g, ']').trim()
      if (!name) throw new DaxError('Write the measure name before ":=".', 0, i)
      return { name, expression: text.slice(i + 2), offset: i + 2 }
    }
  }
  return { name: null, expression: text, offset: 0 }
}

/** Every node of a tree, depth first. */
export function walk(node: Node, visit: (node: Node) => void): void {
  visit(node)
  switch (node.k) {
    case 'call':
      node.args.forEach((arg) => walk(arg, visit))
      break
    case 'bin':
      walk(node.l, visit)
      walk(node.r, visit)
      break
    case 'neg':
    case 'not':
      walk(node.e, visit)
      break
    default:
  }
}

/** How a table name is written: plain when it is one word, else in single quotes. */
export function tableRef(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

/** `Table[Column]` as typed, quoting what needs it. */
export function columnRef(table: string, column: string): string {
  return `${tableRef(table)}[${column.replace(/]/g, ']]')}]`
}
