/**
 * Evaluate Formula, as a state machine over the formula's expression tree.
 *
 * The tree (formula/parse.ts) says where each sub-expression sits in the text
 * and in which order Excel evaluates them: innermost first, left to right,
 * operators by precedence, and only the branch that is taken for IF, IFS,
 * CHOOSE, SWITCH, IFERROR and IFNA. It does NOT compute anything: the value of
 * every sub-expression is obtained by handing its original text to the real
 * formula engine, in the cell's context (`evaluate` below). Values already
 * shown are never substituted into what the engine is asked, so nothing is
 * lost to rounding or to an array being shortened for display.
 *
 * Pure: the engine is a function passed in.
 */
import type { EvalScalar, EvalValue } from '../engine'
import { FormulaSyntaxError, type Node, parseFormula, parseRef } from '../formula/parse'

export type Evaluate = (expressions: string[]) => Promise<EvalValue[]>

export interface Segment {
  text: string
  /** A value that replaced a sub-expression. */
  italic?: boolean
  /** Part of the sub-expression that is evaluated next. */
  underline?: boolean
}

/** Shown in the dialog for arrays: this many items, then a count. */
export const ARRAY_DISPLAY_ITEMS = 20

/**
 * Functions that take their arguments as references: Excel hands them the cells, so a
 * single-cell argument is not evaluated on its own before the call (`SUM(A1,B1)` is one step).
 */
const REFERENCE_ARGUMENTS = new Set([
  'SUM', 'AVERAGE', 'AVERAGEA', 'COUNT', 'COUNTA', 'COUNTBLANK', 'MAX', 'MAXA', 'MIN', 'MINA', 'PRODUCT', 'MEDIAN', 'MODE', 'MODE.SNGL', 'MODE.MULT',
  'STDEV', 'STDEV.S', 'STDEV.P', 'STDEVP', 'STDEVA', 'STDEVPA', 'VAR', 'VAR.S', 'VAR.P', 'VARP', 'VARA', 'VARPA', 'SUMSQ', 'SUMPRODUCT',
  'AND', 'OR', 'XOR', 'CONCAT', 'CONCATENATE', 'TEXTJOIN', 'NPV', 'IRR', 'MIRR', 'XNPV', 'XIRR', 'SUBTOTAL', 'AGGREGATE',
  'ROW', 'COLUMN', 'ROWS', 'COLUMNS', 'AREAS', 'OFFSET', 'INDEX', 'ISREF', 'ISFORMULA', 'FORMULATEXT', 'CELL', 'SHEET', 'SHEETS',
  'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS', 'MAXIFS', 'MINIFS', 'RANK', 'RANK.EQ', 'RANK.AVG', 'LARGE', 'SMALL',
  'GEOMEAN', 'HARMEAN', 'AVEDEV', 'DEVSQ', 'KURT', 'SKEW', 'GCD', 'LCM', 'MULTINOMIAL', 'CORREL', 'COVAR', 'SLOPE', 'INTERCEPT',
])

/** Calls that bind names; nothing inside them can be evaluated on its own, so each is a single step. */
const BINDING = new Set(['LET', 'LAMBDA'])

function formatNumber(value: number): string {
  if (!Number.isFinite(value)) return String(value)
  const rounded = Number(value.toPrecision(15))
  return Math.abs(rounded) >= 1e15 || (Math.abs(rounded) < 1e-9 && rounded !== 0) ? rounded.toExponential(9).replace(/\.?0+e/, 'E') : String(rounded)
}

export function formatScalar(value: EvalScalar): string {
  switch (value.type) {
    case 'number': return formatNumber(value.value)
    case 'string': return `"${value.value.replace(/"/g, '""')}"`
    case 'boolean': return value.value ? 'TRUE' : 'FALSE'
    case 'error': return value.value
    // Excel shows a reference to an empty cell as 0.
    case 'empty': return '0'
  }
}

/** `{1,2;3,4}`; beyond 20 items the rest is replaced by a count. */
export function formatValue(value: EvalValue): string {
  if (value.type === 'lambda') return 'LAMBDA(…)'
  if (value.type !== 'array') return formatScalar(value)
  const total = value.rows * value.columns
  const shown = Math.min(total, ARRAY_DISPLAY_ITEMS, value.items.length)
  let text = '{'
  for (let i = 0; i < shown; i++) {
    if (i > 0) text += i % value.columns === 0 ? ';' : ','
    text += formatScalar(value.items[i])
  }
  return total > shown ? `${text},…} (${total} items)` : `${text}}`
}

const ATOMS = new Set<Node['kind']>(['number', 'string', 'boolean', 'error', 'array', 'table'])

export class Stepper {
  /** The formula without its leading `=`; node positions are shifted to match. */
  readonly text: string
  private readonly root: Node | null
  private readonly values = new Map<Node, EvalValue>()
  private final: EvalValue | null = null
  private offset = 0

  constructor(formula: string, private readonly evaluate: Evaluate) {
    this.offset = formula.startsWith('=') ? 1 : 0
    this.text = formula.slice(this.offset)
    let root: Node | null = null
    try {
      root = parseFormula(formula)
    } catch (error) {
      // Text this parser cannot read may still be a formula the engine can: evaluate it in one step.
      if (!(error instanceof FormulaSyntaxError)) throw error
    }
    this.root = root
  }

  get done(): boolean {
    return this.final !== null
  }

  /** The value of the whole formula, once every step is taken. */
  get result(): EvalValue | null {
    return this.final
  }

  private source(node: Node): string {
    return this.text.slice(node.start - this.offset, node.end - this.offset)
  }

  // ----------------------------------------------------------- what is next

  private valueOf(node: Node): EvalValue | undefined {
    const own = this.values.get(node)
    if (own) return own
    // Parentheses show the value of what they hold.
    return node.kind === 'paren' ? this.valueOf(node.inner) : undefined
  }

  /** A node that is shown as written and never evaluated on its own. */
  private isAtom(node: Node): boolean {
    if (ATOMS.has(node.kind)) return true
    if (node.kind === 'ref') return !isSingleCell(node.text)
    if (node.kind === 'paren') return this.isAtom(node.inner)
    // A signed number is a constant; a spill reference and a range built with `:` or a space are references.
    if (node.kind === 'unary') return node.op !== '@' && node.operand.kind === 'number'
    if (node.kind === 'postfix') return node.op === '#'
    if (node.kind === 'binary') return node.op === ':' || node.op === ' '
    return false
  }

  private truth(node: Node): boolean | 'error' | 'unknown' {
    const value = this.valueOf(node) ?? literalValue(node)
    if (!value) return 'unknown'
    if (value.type === 'boolean') return value.value
    if (value.type === 'number') return value.value !== 0
    if (value.type === 'empty') return false
    if (value.type === 'error') return 'error'
    if (value.type === 'string') return /^true$/i.test(value.value) ? true : /^false$/i.test(value.value) ? false : 'error'
    return 'unknown'
  }

  /** The next node to evaluate inside `node` (possibly `node` itself); null when it has a value or is an atom. */
  private next(node: Node, asReference = false): Node | null {
    if (this.valueOf(node) || this.isAtom(node)) return null
    switch (node.kind) {
      case 'ref':
        return asReference ? null : node
      case 'name':
        return node
      case 'paren':
        return this.next(node.inner, asReference)
      case 'unary':
      case 'postfix':
        return this.next(node.operand) ?? node
      case 'binary':
        return this.next(node.left) ?? this.next(node.right) ?? node
      case 'invoke':
        // Calling a LAMBDA on the spot: its body uses its parameters, so it is one step.
        return node
      case 'call':
        return this.nextInCall(node)
      default:
        return null
    }
  }

  private nextInCall(node: Extract<Node, { kind: 'call' }>): Node | null {
    const name = node.name.toUpperCase()
    const args = node.args
    if (BINDING.has(name) || args.some((arg) => arg?.kind === 'call' && arg.name.toUpperCase() === 'LAMBDA')) return node
    const step = (arg: Node | null | undefined) => (arg ? this.next(arg, REFERENCE_ARGUMENTS.has(name)) : null)
    const all = () => {
      for (const arg of args) {
        const found = step(arg)
        if (found) return found
      }
      return node
    }
    if (name === 'IF' && args[0]) {
      const pending = step(args[0])
      if (pending) return pending
      const truth = this.truth(args[0])
      // A condition that is an array makes IF return an array: every branch is used.
      if (truth === 'unknown') return all()
      if (truth === 'error') return node
      return step(truth ? args[1] : args[2]) ?? node
    }
    if ((name === 'IFERROR' || name === 'IFNA') && args[0]) {
      const pending = step(args[0])
      if (pending) return pending
      const value = this.valueOf(args[0])
      if (!value || value.type === 'array') return all()
      const failed = value.type === 'error' && (name === 'IFERROR' || value.value === '#N/A')
      return (failed ? step(args[1]) : null) ?? node
    }
    if (name === 'IFS') {
      for (let i = 0; i + 1 < args.length; i += 2) {
        const condition = args[i]
        if (!condition) return node
        const pending = step(condition)
        if (pending) return pending
        const truth = this.truth(condition)
        if (truth === 'unknown') return all()
        if (truth === 'error') return node
        if (truth) return step(args[i + 1]) ?? node
      }
      return node
    }
    if (name === 'CHOOSE' && args[0]) {
      const pending = step(args[0])
      if (pending) return pending
      const index = this.valueOf(args[0]) ?? literalValue(args[0])
      if (!index || index.type !== 'number') return index?.type === 'array' ? all() : node
      return step(args[Math.trunc(index.value)]) ?? node
    }
    if (name === 'SWITCH' && args[0]) {
      const pending = step(args[0])
      if (pending) return pending
      const subject = this.valueOf(args[0]) ?? literalValue(args[0])
      if (!subject || subject.type === 'array' || subject.type === 'lambda') return all()
      if (subject.type === 'error') return node
      for (let i = 1; i + 1 < args.length; i += 2) {
        const candidate = args[i]
        if (!candidate) continue
        const waiting = step(candidate)
        if (waiting) return waiting
        const value = this.valueOf(candidate) ?? literalValue(candidate)
        if (!value || value.type === 'array' || value.type === 'lambda') return all()
        if (sameScalar(subject, value)) return step(args[i + 1]) ?? node
      }
      // No match: the default, when there is one (an even number of arguments in all).
      return (args.length % 2 === 0 ? step(args[args.length - 1]) : null) ?? node
    }
    return all()
  }

  /** The sub-expression that the next press of Evaluate replaces by its value. */
  pending(): { text: string; kind: Node['kind'] | 'formula' } | null {
    if (this.final) return null
    if (!this.root) return { text: this.text, kind: 'formula' }
    const node = this.next(this.root) ?? this.root
    return { text: this.source(node), kind: node.kind }
  }

  private pendingNode(): Node | null {
    if (this.final || !this.root) return null
    return this.next(this.root) ?? this.root
  }

  /** Evaluates the pending sub-expression. Returns its value. */
  async step(): Promise<EvalValue | null> {
    if (this.final) return null
    const node = this.pendingNode()
    const [value] = await this.evaluate([node ? this.source(node) : this.text])
    const result = value ?? { type: 'error', value: '#VALUE!' }
    // Parentheses around a whole formula are a last step of their own: `(3)` then `3`, as Excel shows it.
    if (!node || node === this.root) this.final = result
    else this.values.set(node, result)
    return result
  }

  /** Takes every remaining step. */
  async finish(): Promise<EvalValue> {
    while (!this.final) await this.step()
    return this.final
  }

  // ---------------------------------------------------------------- display

  /** The formula as the dialog shows it now: values in italics, the next sub-expression underlined. */
  display(): Segment[] {
    if (this.final) return [{ text: formatValue(this.final), italic: true }]
    if (!this.root) return [{ text: this.text, underline: true }]
    const target = this.pendingNode()
    const out: Segment[] = []
    const push = (text: string, italic: boolean, underline: boolean) => {
      if (!text) return
      const last = out[out.length - 1]
      if (last && !!last.italic === italic && !!last.underline === underline) last.text += text
      else out.push({ text, ...(italic ? { italic } : {}), ...(underline ? { underline } : {}) })
    }
    const render = (node: Node, underline: boolean) => {
      const marked = underline || node === target
      const value = this.values.get(node)
      if (value) {
        push(formatValue(value), true, marked)
        return
      }
      let at = node.start
      for (const child of orderedChildren(node)) {
        push(this.text.slice(at - this.offset, child.start - this.offset), false, marked)
        render(child, marked)
        at = child.end
      }
      push(this.text.slice(at - this.offset, node.end - this.offset), false, marked)
    }
    // Text outside the root (spaces) is kept so positions match what the user typed.
    push(this.text.slice(0, this.root.start - this.offset), false, false)
    render(this.root, false)
    push(this.text.slice(this.root.end - this.offset), false, false)
    return out
  }

  /** The display as one string, the pending part between `«` and `»`. For tests and logs. */
  displayText(): string {
    let text = ''
    let open = false
    for (const segment of this.display()) {
      if (!!segment.underline !== open) {
        text += open ? '»' : '«'
        open = !open
      }
      text += segment.text
    }
    return open ? `${text}»` : text
  }

  /** A single-cell reference waiting to be evaluated: the candidate for Step In. */
  pendingReference(): { sheet?: string; row: number; column: number } | null {
    const node = this.pendingNode()
    if (!node || node.kind !== 'ref') return null
    const ref = parseRef(node.text)
    return ref ? { sheet: ref.sheet, row: ref.startRow, column: ref.startColumn } : null
  }
}

function orderedChildren(node: Node): Node[] {
  switch (node.kind) {
    case 'call': return node.args.filter((arg): arg is Node => arg !== null)
    case 'invoke': return [node.callee, ...node.args.filter((arg): arg is Node => arg !== null)]
    case 'unary': case 'postfix': return [node.operand]
    case 'binary': return [node.left, node.right]
    case 'paren': return [node.inner]
    default: return []
  }
}

function isSingleCell(text: string): boolean {
  const ref = parseRef(text)
  return !!ref && !ref.wholeRows && !ref.wholeColumns && ref.startRow === ref.endRow && ref.startColumn === ref.endColumn
}

/** The value of a constant written in the formula, for deciding a branch without asking the engine. */
function literalValue(node: Node): EvalScalar | undefined {
  if (node.kind === 'paren') return literalValue(node.inner)
  if (node.kind === 'number') return { type: 'number', value: Number(node.text) }
  if (node.kind === 'boolean') return { type: 'boolean', value: node.text.toUpperCase() === 'TRUE' }
  if (node.kind === 'string') return { type: 'string', value: node.text.slice(1, -1).replace(/""/g, '"') }
  if (node.kind === 'error') return { type: 'error', value: node.text.toUpperCase() }
  if (node.kind === 'unary' && node.operand.kind === 'number' && node.op !== '@') return { type: 'number', value: Number(node.operand.text) * (node.op === '-' ? -1 : 1) }
  return undefined
}

/** Equality as SWITCH and `=` see it: text without regard to case, an empty cell equal to 0 and "". */
function sameScalar(a: EvalScalar, b: EvalScalar): boolean {
  if (a.type === 'empty' || b.type === 'empty') {
    const other = a.type === 'empty' ? b : a
    return other.type === 'empty' || (other.type === 'number' && other.value === 0) || (other.type === 'string' && other.value === '')
  }
  if (a.type !== b.type) return false
  if (a.type === 'string') return a.value.toLowerCase() === String(b.value).toLowerCase()
  return a.value === b.value
}
