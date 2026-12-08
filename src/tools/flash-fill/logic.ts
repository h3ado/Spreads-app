/**
 * Flash Fill: programming by example over a small string-transformation language.
 *
 * A program is a concatenation of atoms. An atom is a constant string, a
 * substring of one source column (optionally re-cased), a part of a date, or a
 * number written with a chosen number of decimals. A substring is delimited by
 * two positions, and a position is either a character offset from one end or
 * "the start/end of the k-th token of class C" counted from either end, where
 * the token classes are words, numbers, uppercase runs, delimiters and so on.
 *
 * Synthesis is a shortest-path search. A state records how much of every
 * example's output has been produced so far; an atom is an edge when, run on
 * each example's inputs, it yields exactly the next piece of that example's
 * output. The cheapest path to "all outputs complete" is the simplest program
 * consistent with all examples. Candidate atoms are enumerated from the first
 * example only (every program must reproduce it), and an atom is admitted only
 * if it also produces something on every row still to be filled, so the program
 * found is guaranteed to fill the whole column.
 */
import { MONTHS, parseDate, parseNumber, serialParts, WEEKDAYS } from '../shared/cells'

// ------------------------------------------------------------------ language

type Case = 'none' | 'lower' | 'upper' | 'proper' | 'sentence'

/** A place in a string: an offset from the start (`k >= 0`) or the end (`end`), or a token boundary. */
type Position =
  | { kind: 'abs'; k: number; fromEnd: boolean }
  | { kind: 'token'; cls: number; k: number; side: 0 | 1 }

type End = Position | { kind: 'length'; n: number }

export type Atom =
  | { kind: 'const'; text: string }
  | { kind: 'sub'; column: number; start: Position; end: End; case: Case }
  | { kind: 'date'; column: number; part: DatePart }
  | { kind: 'number'; column: number; decimals: number; grouping: boolean }

export type Program = Atom[]

type DatePart = 'd' | 'dd' | 'm' | 'mm' | 'mmm' | 'mmmm' | 'yy' | 'yyyy' | 'ddd' | 'dddd'
const DATE_PARTS: DatePart[] = ['d', 'dd', 'm', 'mm', 'mmm', 'mmmm', 'yy', 'yyyy', 'ddd', 'dddd']

interface TokenClass {
  name: string
  pattern: RegExp
  /** Added to the cost of a position that uses this class; rarer, more telling delimiters cost less. */
  cost: number
}

const delimiter = (ch: string, cost: number): TokenClass => ({ name: `"${ch}"`, pattern: new RegExp(ch.replace(/[.()/-]/g, '\\$&'), 'g'), cost })

const CLASSES: TokenClass[] = [
  { name: 'word', pattern: /\p{L}+/gu, cost: 0 },
  { name: 'number', pattern: /\d+/g, cost: 0 },
  { name: 'alphanumeric run', pattern: /[\p{L}\p{N}]+/gu, cost: 0.06 },
  { name: 'decimal number', pattern: /\d+(?:\.\d+)?/g, cost: 0.04 },
  { name: 'uppercase run', pattern: /\p{Lu}+/gu, cost: 0.1 },
  { name: 'lowercase run', pattern: /\p{Ll}+/gu, cost: 0.12 },
  { name: 'capital letter', pattern: /\p{Lu}/gu, cost: 0.1 },
  { name: 'space-separated part', pattern: /\S+/g, cost: 0.1 },
  { name: 'space', pattern: /\s+/g, cost: 0.1 },
  delimiter('@', -0.1),
  delimiter(',', 0),
  delimiter('.', 0),
  delimiter('-', 0),
  delimiter('_', 0),
  delimiter('/', 0),
  delimiter(':', 0),
  delimiter(';', 0),
  delimiter('(', 0),
  delimiter(')', 0),
]

// ---------------------------------------------------------------- evaluation

type Spans = Int32Array

/** Token spans per string and class, flattened as start, end, start, end… Strings repeat a lot in a column, so this is keyed by text. */
class Tokens {
  private readonly cache = new Map<string, (Spans | undefined)[]>()

  of(text: string, cls: number): Spans {
    let perClass = this.cache.get(text)
    if (!perClass) this.cache.set(text, perClass = [])
    let spans = perClass[cls]
    if (!spans) {
      const found: number[] = []
      const pattern = CLASSES[cls].pattern
      pattern.lastIndex = 0
      for (let m = pattern.exec(text); m; m = pattern.exec(text)) found.push(m.index, m.index + m[0].length)
      perClass[cls] = spans = Int32Array.from(found)
    }
    return spans
  }
}

function resolve(tokens: Tokens, position: Position, text: string): number {
  if (position.kind === 'abs') {
    const at = position.fromEnd ? text.length - position.k : position.k
    return at < 0 || at > text.length ? -1 : at
  }
  const spans = tokens.of(text, position.cls)
  const count = spans.length / 2
  const index = position.k > 0 ? position.k - 1 : count + position.k
  return index < 0 || index >= count ? -1 : spans[index * 2 + position.side]
}

function properCase(text: string): string {
  return text.toLowerCase().replace(/(^|[^\p{L}\p{N}'’])(\p{L})/gu, (_, before: string, letter: string) => before + letter.toUpperCase())
}

function sentenceCase(text: string): string {
  return text.charAt(0).toUpperCase() + text.slice(1).toLowerCase()
}

function recase(text: string, mode: Case): string {
  if (mode === 'lower') return text.toLowerCase()
  if (mode === 'upper') return text.toUpperCase()
  if (mode === 'proper') return properCase(text)
  if (mode === 'sentence') return sentenceCase(text)
  return text
}

function datePart(serial: number, part: DatePart): string {
  const { year, month, day, weekday } = serialParts(serial)
  switch (part) {
    case 'd': return String(day)
    case 'dd': return String(day).padStart(2, '0')
    case 'm': return String(month)
    case 'mm': return String(month).padStart(2, '0')
    case 'mmm': return MONTHS[month - 1].slice(0, 3)
    case 'mmmm': return MONTHS[month - 1]
    case 'yy': return String(year % 100).padStart(2, '0')
    case 'yyyy': return String(year)
    case 'ddd': return WEEKDAYS[weekday].slice(0, 3)
    default: return WEEKDAYS[weekday]
  }
}

function formatNumber(value: number, decimals: number, grouping: boolean): string {
  const fixed = Math.abs(value).toFixed(decimals)
  const [whole, fraction] = fixed.split('.')
  const grouped = grouping ? whole.replace(/\B(?=(\d{3})+$)/g, ',') : whole
  const negative = value < 0 && Number(fixed) !== 0
  return (negative ? '-' : '') + grouped + (fraction ? `.${fraction}` : '')
}

/** Per-column readings of the source text as dates and numbers, worked out once. */
class Columns {
  private readonly dates = new Map<number, (number | null)[] | null>()
  private readonly numbers = new Map<number, (number | null)[] | null>()

  constructor(private readonly sources: string[][], private readonly rows: number[]) {}

  /** Serial per row when every used row of the column is a date (in one consistent order), else `null`. */
  dateColumn(column: number): (number | null)[] | null {
    if (this.dates.has(column)) return this.dates.get(column)!
    let found: (number | null)[] | null = null
    for (const order of ['MDY', 'DMY'] as const) {
      const serials: (number | null)[] = new Array(this.sources.length).fill(null)
      let ok = this.rows.length > 0
      for (const row of this.rows) {
        const serial = parseDate(this.sources[row][column] ?? '', order)
        if (serial === null) {
          ok = false
          break
        }
        serials[row] = serial
      }
      if (ok) {
        found = serials
        break
      }
    }
    this.dates.set(column, found)
    return found
  }

  numberColumn(column: number): (number | null)[] | null {
    if (this.numbers.has(column)) return this.numbers.get(column)!
    let values: (number | null)[] | null = new Array(this.sources.length).fill(null)
    for (const row of this.rows) {
      const value = parseNumber(this.sources[row][column] ?? '')
      if (value === null) {
        values = null
        break
      }
      values[row] = value
    }
    this.numbers.set(column, values)
    return values
  }
}

interface Context {
  sources: string[][]
  tokens: Tokens
  columns: Columns
}

/** Runs one atom on one row. `null` means the atom does not apply there (a token is missing, the piece is empty…). */
function runAtom(context: Context, atom: Atom, row: number): string | null {
  if (atom.kind === 'const') return atom.text
  const text = context.sources[row][atom.column] ?? ''
  if (atom.kind === 'sub') {
    const start = resolve(context.tokens, atom.start, text)
    if (start < 0) return null
    const end = atom.end.kind === 'length' ? start + atom.end.n : resolve(context.tokens, atom.end, text)
    if (end <= start || end > text.length) return null
    return recase(text.slice(start, end), atom.case)
  }
  if (atom.kind === 'date') {
    const serial = context.columns.dateColumn(atom.column)?.[row]
    return serial === null || serial === undefined ? null : datePart(serial, atom.part)
  }
  const value = context.columns.numberColumn(atom.column)?.[row]
  return value === null || value === undefined ? null : formatNumber(value, atom.decimals, atom.grouping)
}

// --------------------------------------------------------------------- costs

function positionCost(position: Position): number {
  if (position.kind === 'abs') return position.k === 0 ? 0.15 : (position.fromEnd ? 0.65 : 0.6) + 0.01 * position.k
  return 0.2 + CLASSES[position.cls].cost + 0.02 * (Math.abs(position.k) - 1) + (position.k < 0 ? 0.05 : 0)
}

const CASE_COST: Record<Case, number> = { none: 0, lower: 0.1, upper: 0.1, proper: 0.12, sentence: 0.14 }

/** Classes whose tokens are content (words, numbers…) rather than separators. */
const CONTENT_CLASSES = 8

function subCost(start: Position, end: End, mode: Case): number {
  let cost = 0.5 + positionCost(start) + CASE_COST[mode]
  if (end.kind === 'length') return cost + 0.3 + 0.01 * end.n
  cost += positionCost(end)
  const startContent = start.kind === 'token' && start.cls < CONTENT_CLASSES
  const endContent = end.kind === 'token' && end.cls < CONTENT_CLASSES
  if (start.kind === 'abs' && end.kind === 'abs' && start.k === 0 && end.k === 0) {
    // The whole cell.
    cost -= 0.1
  } else if (start.kind === 'token' && end.kind === 'token' && start.cls === end.cls && startContent) {
    // "The whole k-th word" is the most natural reading of all; a stretch from one word to another a little less so.
    cost += start.k === end.k && start.side === 0 && end.side === 1 ? -0.1 : 0.08
  } else if (startContent || endContent) {
    // From a word boundary to a separator or a fixed offset is rarely what an example means:
    // "everything after the last slash" is likelier than "from the last word to the end".
    cost += 0.12
  }
  return cost
}

/**
 * Punctuation and spaces are cheap to keep as constants; letters and digits are expensive, so they are copied
 * from the input when possible. The price is mostly a fixed fee: were it per character, a typed constant such
 * as "corp.io" would be cheaper as "corp.i" plus a stray "o" copied from the input.
 */
function constCost(text: string, inputs: string[]): number {
  const runs = text.match(/[\p{L}\p{N}]+/gu)
  if (!runs) return 0.6 + 0.1 * text.length
  let cost = 2.4 + 0.2 * text.length
  // Letters that also occur in the input were more likely meant to be copied from it than typed as a constant.
  const haystacks = inputs.map((input) => input.toLowerCase())
  for (const run of runs) {
    if (run.length < 2) continue
    const needle = run.toLowerCase()
    // Three letters in a row are enough to suspect a copy ("jdoe" contains the input's "doe").
    const size = Math.min(3, needle.length)
    let copied = false
    for (let i = 0; !copied && i + size <= needle.length; i++) {
      const piece = needle.slice(i, i + size)
      copied = haystacks.some((input) => input.includes(piece))
    }
    if (copied) cost += 2.5
  }
  return cost
}

// ---------------------------------------------------------------- candidates

interface Candidate {
  atom: Atom
  cost: number
  key: string
}

function positionKey(p: End): string {
  if (p.kind === 'length') return `l${p.n}`
  return p.kind === 'abs' ? `a${p.fromEnd ? '-' : ''}${p.k}` : `t${p.cls}.${p.k}.${p.side}`
}

function positionsAt(tokens: Tokens, text: string, index: number): Position[] {
  const found: Position[] = [{ kind: 'abs', k: index, fromEnd: false }]
  // Offsets from the end other than the end itself are rarely what an example means; they are kept short to bound the search.
  if (text.length - index <= 12) found.push({ kind: 'abs', k: text.length - index, fromEnd: true })
  for (let cls = 0; cls < CLASSES.length; cls++) {
    const spans = tokens.of(text, cls)
    const count = spans.length / 2
    for (let i = 0; i < count; i++) {
      for (const side of [0, 1] as const) {
        if (spans[i * 2 + side] !== index) continue
        found.push({ kind: 'token', cls, k: i + 1, side }, { kind: 'token', cls, k: i - count, side })
      }
    }
  }
  return found
}

/** Every atom that produces `target` from the first example's inputs, cheapest first. */
function candidatesFor(context: Context, row: number, target: string): Candidate[] {
  const found: Candidate[] = [{ atom: { kind: 'const', text: target }, cost: constCost(target, context.sources[row]), key: `c${target}` }]
  const inputs = context.sources[row]
  const lowerTarget = target.toLowerCase()
  for (let column = 0; column < inputs.length; column++) {
    const text = inputs[column] ?? ''
    if (!text) continue
    const lowerText = text.toLowerCase()
    // Lowercasing can change the length of exotic characters; then offsets no longer line up and only exact matches are used.
    const aligned = lowerText.length === text.length && lowerTarget.length === target.length
    const haystack = aligned ? lowerText : text
    const needle = aligned ? lowerTarget : target
    for (let at = haystack.indexOf(needle); at >= 0; at = haystack.indexOf(needle, at + 1)) {
      const piece = text.slice(at, at + target.length)
      const modes: Case[] = []
      if (piece === target) modes.push('none')
      else {
        if (piece.toLowerCase() === target) modes.push('lower')
        if (piece.toUpperCase() === target) modes.push('upper')
        if (properCase(piece) === target) modes.push('proper')
        else if (sentenceCase(piece) === target) modes.push('sentence')
      }
      if (!modes.length) continue
      const starts = positionsAt(context.tokens, text, at)
      const ends: End[] = [...positionsAt(context.tokens, text, at + target.length), { kind: 'length', n: target.length }]
      for (const start of starts) {
        for (const end of ends) {
          for (const mode of modes) {
            found.push({
              atom: { kind: 'sub', column, start, end, case: mode },
              cost: subCost(start, end, mode),
              key: `s${column}|${positionKey(start)}|${positionKey(end)}|${mode}`,
            })
          }
        }
      }
    }
    const serial = context.columns.dateColumn(column)?.[row]
    if (serial !== null && serial !== undefined) {
      for (const part of DATE_PARTS) {
        if (datePart(serial, part) === target) found.push({ atom: { kind: 'date', column, part }, cost: 0.9 + 0.01 * part.length, key: `d${column}|${part}` })
      }
    }
    const value = context.columns.numberColumn(column)?.[row]
    if (value !== null && value !== undefined && target !== text) {
      for (let decimals = 0; decimals <= 4; decimals++) {
        for (const grouping of [false, true]) {
          if (grouping && Math.abs(value) < 1000) continue
          if (formatNumber(value, decimals, grouping) === target) {
            found.push({ atom: { kind: 'number', column, decimals, grouping }, cost: 1 + 0.02 * decimals + (grouping ? 0.05 : 0), key: `n${column}|${decimals}|${grouping}` })
          }
        }
      }
    }
  }
  return found.sort((a, b) => a.cost - b.cost)
}

// -------------------------------------------------------------------- search

export interface FlashFillInput {
  /** One entry per row: the text of each source column, as displayed. */
  sources: string[][]
  /** One entry per row: the output the user typed, or `null` where the tool should fill. */
  examples: (string | null)[]
}

export interface FlashFillResult {
  program: Program
  /** The program in words, for the status message. */
  description: string
  /** Output per row; `null` for rows that have no input and are left alone. */
  outputs: (string | null)[]
  /** Rows that were filled (they had no example). */
  filled: number[]
}

const MAX_OUTPUT = 160

interface Node {
  cost: number
  positions: number[]
  dynamic: boolean
  previous: Node | null
  atom: Atom | null
  done: boolean
}

/**
 * Finds the simplest program that reproduces every example and fills every
 * other row that has input. Returns `null` when there is none: the examples
 * contradict each other, they need knowledge the language lacks (arithmetic,
 * lookups), nothing in the output comes from the input, or the pattern does
 * not apply to some remaining row.
 */
export function flashFill(input: FlashFillInput): FlashFillResult | null {
  const { sources } = input
  const exampleRows: number[] = []
  const fillRows: number[] = []
  for (let r = 0; r < sources.length; r++) {
    const example = input.examples[r]
    if (example !== null && example !== undefined && example !== '') exampleRows.push(r)
    else if (sources[r].some((text) => text !== '' && text !== undefined)) fillRows.push(r)
  }
  if (!exampleRows.length || !fillRows.length) return null
  const outputs = exampleRows.map((r) => input.examples[r] as string)
  if (outputs.some((text) => text.length > MAX_OUTPUT)) return null
  // An example row whose inputs are all empty cannot have been derived from anything.
  if (exampleRows.some((r) => sources[r].every((text) => !text))) return null

  const context: Context = { sources, tokens: new Tokens(), columns: new Columns(sources, [...exampleRows, ...fillRows]) }
  const first = exampleRows[0]
  const firstOutput = outputs[0]

  const candidateCache = new Map<string, Candidate[]>()
  const candidates = (target: string) => {
    let list = candidateCache.get(target)
    if (!list) candidateCache.set(target, list = candidatesFor(context, first, target))
    return list
  }
  /** Whether an atom yields something on every row to fill; checked once per atom, and only for atoms the search wants to use. */
  const fillsCache = new Map<string, boolean>()
  const fillsEveryRow = (candidate: Candidate) => {
    if (candidate.atom.kind === 'const') return true
    let ok = fillsCache.get(candidate.key)
    if (ok === undefined) {
      ok = true
      for (const row of fillRows) {
        if (runAtom(context, candidate.atom, row) === null) {
          ok = false
          break
        }
      }
      fillsCache.set(candidate.key, ok)
    }
    return ok
  }

  const nodes = new Map<string, Node>()
  const start: Node = { cost: 0, positions: outputs.map(() => 0), dynamic: false, previous: null, atom: null, done: false }
  nodes.set(`${start.positions.join(',')}|0`, start)
  let goal: Node | null = null

  for (;;) {
    // The frontier stays small (one node per reachable prefix combination), so a linear scan is enough.
    let current: Node | null = null
    for (const node of nodes.values()) if (!node.done && (!current || node.cost < current.cost)) current = node
    if (!current) break
    current.done = true
    if (current.dynamic && current.positions.every((p, i) => p === outputs[i].length)) {
      goal = current
      break
    }
    const at = current.positions[0]
    for (let end = at + 1; end <= firstOutput.length; end++) {
      for (const candidate of candidates(firstOutput.slice(at, end))) {
        const cost = current.cost + candidate.cost
        const positions = [end]
        let consistent = true
        for (let i = 1; i < exampleRows.length; i++) {
          const piece = runAtom(context, candidate.atom, exampleRows[i])
          if (piece === null || !outputs[i].startsWith(piece, current.positions[i])) {
            consistent = false
            break
          }
          positions.push(current.positions[i] + piece.length)
        }
        if (!consistent) continue
        const dynamic = current.dynamic || candidate.atom.kind !== 'const'
        const key = `${positions.join(',')}|${dynamic ? 1 : 0}`
        const known = nodes.get(key)
        if (known && (known.done || known.cost <= cost)) continue
        if (!fillsEveryRow(candidate)) continue
        nodes.set(key, { cost, positions, dynamic, previous: current, atom: candidate.atom, done: false })
      }
    }
  }
  if (!goal) return null

  const program: Program = []
  for (let node: Node | null = goal; node?.atom; node = node.previous) program.unshift(node.atom)

  const result: (string | null)[] = new Array(sources.length).fill(null)
  exampleRows.forEach((row, i) => (result[row] = outputs[i]))
  for (const row of fillRows) {
    const text = runProgram(context, program, row)
    if (!text) return null
    result[row] = text
  }
  return { program, description: describeProgram(program), outputs: result, filled: fillRows }
}

function runProgram(context: Context, program: Program, row: number): string | null {
  let text = ''
  for (const atom of program) {
    const piece = runAtom(context, atom, row)
    if (piece === null) return null
    text += piece
  }
  return text
}

/** Runs a synthesised program on new rows (used by tests to check that a program generalises). */
export function applyProgram(program: Program, sources: string[][]): (string | null)[] {
  const rows = sources.map((_, i) => i)
  const context: Context = { sources, tokens: new Tokens(), columns: new Columns(sources, rows) }
  return rows.map((row) => runProgram(context, program, row))
}

// --------------------------------------------------------------- description

function ordinal(k: number): string {
  if (k === -1) return 'last'
  if (k < 0) return `${ordinalNumber(-k)} from last`
  return ordinalNumber(k)
}

function ordinalNumber(n: number): string {
  const tens = n % 100
  const suffix = tens >= 11 && tens <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] ?? 'th'
  return `${n}${suffix}`
}

function describePosition(position: End): string {
  if (position.kind === 'length') return `${position.n} character${position.n === 1 ? '' : 's'}`
  if (position.kind === 'abs') {
    if (position.k === 0) return position.fromEnd ? 'the end' : 'the start'
    return position.fromEnd ? `${position.k} from the end` : `character ${position.k + 1}`
  }
  return `the ${position.side === 0 ? 'start' : 'end'} of the ${ordinal(position.k)} ${CLASSES[position.cls].name}`
}

/** @param names what to call each source column, e.g. "column B"; numbered when omitted */
export function describeProgram(program: Program, names?: string[]): string {
  return program.map((atom) => {
    if (atom.kind === 'const') return JSON.stringify(atom.text)
    const column = names?.[atom.column] ?? `column ${atom.column + 1}`
    if (atom.kind === 'date') return `${atom.part} of the date in ${column}`
    if (atom.kind === 'number') return `${column} as a number with ${atom.decimals} decimals${atom.grouping ? ' and thousands separators' : ''}`
    const { start, end } = atom
    let what: string
    if (start.kind === 'token' && end.kind === 'token' && start.cls === end.cls && start.k === end.k) what = `the ${ordinal(start.k)} ${CLASSES[start.cls].name}`
    else if (start.kind === 'abs' && start.k === 0 && !start.fromEnd && end.kind === 'abs' && end.k === 0 && end.fromEnd) what = 'all'
    else if (end.kind === 'length') what = `${describePosition(end)} from ${describePosition(start)}`
    else what = `from ${describePosition(start)} to ${describePosition(end)}`
    const cased = atom.case === 'none' ? '' : `, ${atom.case} case`
    return `${what} of ${column}${cased}`
  }).join(' + ')
}
