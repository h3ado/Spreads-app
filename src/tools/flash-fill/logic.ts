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
  /** The first letter of every word, joined by `sep` (and after the last one when `trailing`): "JRT", "J.R.T.", "j r t". */
  | { kind: 'initials'; column: number; sep: string; trailing: boolean; case: 'none' | 'upper' | 'lower' }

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

const INITIAL_SEPARATORS = ['', '.', '. ', ' ', '-']

/** First letters of the words of `text` (words split on spaces and hyphens), or null when it has none. */
function initialsOf(text: string, sep: string, trailing: boolean, mode: 'none' | 'upper' | 'lower'): string | null {
  const letters = text.split(/[\s\-]+/).map((word) => word.match(/\p{L}|\p{N}/u)?.[0]).filter((c): c is string => !!c)
  if (!letters.length) return null
  const cased = letters.map((c) => (mode === 'upper' ? c.toUpperCase() : mode === 'lower' ? c.toLowerCase() : c))
  return cased.join(sep) + (trailing ? sep.trimEnd() : '')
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
  if (atom.kind === 'initials') return initialsOf(text, atom.sep, atom.trailing, atom.case)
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
export function constCost(text: string, inputs: string[]): number {
  const runs = text.match(/[\p{L}\p{N}]+/gu)
  if (!runs) return 0.6 + 0.1 * text.length
  let cost = 2.4 + 0.2 * text.length
  // Letters that also occur in the input were more likely meant to be copied from it than typed as a constant.
  const haystacks = inputs.map((input) => input.toLowerCase())
  for (const run of runs) {
    if (run.length < 2 && !/\d/.test(run)) continue
    const needle = run.toLowerCase()
    // Three letters in a row are enough to suspect a copy ("jdoe" contains the input's "doe").
    const size = Math.min(3, needle.length)
    let copied = false
    for (let i = 0; !copied && i + size <= needle.length; i++) {
      const piece = needle.slice(i, i + size)
      copied = haystacks.some((input) => input.includes(piece))
    }
    if (copied) cost += 2.5
    // Digits the input also has ("FY24" from 2024) were likelier copied, and a number typed as a constant is rarely meant.
    else if ((run.match(/\d+/g) ?? []).some((digits) => haystacks.some((input) => input.includes(digits)))) cost += 4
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
    // Initials of every word: one atom, so names with different numbers of words share one rule.
    if (target.length <= 24 && /\s|-/.test(text.trim())) {
      for (const sep of INITIAL_SEPARATORS) {
        for (const trailing of sep.trim() ? [false, true] : [false]) {
          for (const mode of ['none', 'upper', 'lower'] as const) {
            if (initialsOf(text, sep, trailing, mode) !== target) continue
            found.push({ atom: { kind: 'initials', column, sep, trailing, case: mode }, cost: 0.85 + (mode === 'none' ? 0 : 0.05) + (sep ? 0.02 : 0), key: `i${column}|${sep}|${trailing}|${mode}` })
            break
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

/** A path in the search: how far each example's output has been produced, and the atom that got it there. */
interface Label {
  cost: number
  positions: number[]
  dynamic: boolean
  previous: Label | null
  atom: Atom | null
  key: string
  /** Insertion order, so equal costs are settled first come, first served. */
  seq: number
}

/** A binary min-heap of labels by cost, then insertion order. */
class Frontier {
  private readonly items: Label[] = []

  get size(): number {
    return this.items.length
  }

  private less(a: Label, b: Label): boolean {
    return a.cost < b.cost || (a.cost === b.cost && a.seq < b.seq)
  }

  push(label: Label): void {
    const items = this.items
    items.push(label)
    let i = items.length - 1
    while (i > 0) {
      const parent = (i - 1) >> 1
      if (!this.less(items[i], items[parent])) break
      ;[items[i], items[parent]] = [items[parent], items[i]]
      i = parent
    }
  }

  pop(): Label | undefined {
    const items = this.items
    const top = items[0]
    const last = items.pop()
    if (items.length && last) {
      items[0] = last
      let i = 0
      for (;;) {
        const l = i * 2 + 1
        const r = l + 1
        let m = i
        if (l < items.length && this.less(items[l], items[m])) m = l
        if (r < items.length && this.less(items[r], items[m])) m = r
        if (m === i) break
        ;[items[i], items[m]] = [items[m], items[i]]
        i = m
      }
    }
    return top
  }
}

/** 53-bit FNV-style hash of a list of strings, as text; used to tell programs with identical results apart cheaply. */
function hashTexts(texts: Iterable<string | null>): string {
  let h1 = 0x811c9dc5
  let h2 = 0x01000193
  for (const text of texts) {
    const s = text ?? '\u0000null'
    for (let i = 0; i < s.length; i++) {
      const c = s.charCodeAt(i)
      h1 = Math.imul(h1 ^ c, 0x01000193)
      h2 = Math.imul(h2 ^ c, 0x5bd1e995)
    }
    h1 = Math.imul(h1 ^ 0x1f, 0x01000193)
    h2 = Math.imul(h2 ^ 0x1f, 0x5bd1e995)
  }
  return `${(h1 >>> 0).toString(36)}.${(h2 >>> 0).toString(36)}`
}

/**
 * The shape of a text: letters, digits and spaces collapsed into runs of their class
 * ("Doe, Jane" -> "Aa, Aa", "(555) 123-4567" -> "(9) 9-9"), punctuation kept as it is.
 * A program whose results have the shape of the examples on most rows is the likelier reading.
 */
export function shapeOf(text: string): string {
  let out = ''
  let last = ''
  for (const ch of text) {
    let cls: string
    if (/\p{Lu}/u.test(ch)) cls = 'A'
    else if (/\p{L}/u.test(ch)) cls = 'a'
    else if (/\p{N}/u.test(ch)) cls = '9'
    else if (/\s/.test(ch)) cls = ' '
    else cls = ch
    // "Aa" (a capitalised word) and "A" (initials) are different shapes; "aaa" and "a" are not.
    if ((cls === 'a' || cls === '9' || cls === ' ') && last === cls) continue
    if (cls === 'a' && last === 'Aa') continue
    if (cls === 'A' && (last === 'A' || last === 'Aa')) {
      if (last === 'Aa') out += 'A'
      last = 'A'
      continue
    }
    if (cls === 'a' && last === 'A') {
      out += 'a'
      last = 'Aa'
      continue
    }
    out += cls
    last = cls
  }
  return out
}

export interface FlashFillOptions {
  /** How many different programs to return at most (the best first). Default 1. */
  alternatives?: number
}

/** Extra cost an alternative may have over the best program and still be offered. */
const ALTERNATIVE_WINDOW = 4
/** How much simpler a program may be and still lose to one whose results have the examples' shape. */
const SHAPE_WINDOW = 0.6
/** Below this many rows to fill, a share of rows is too noisy to overrule simplicity. */
const SHAPE_MIN_ROWS = 5
/** Labels settled per search state when alternatives are wanted. */
const LABELS_PER_STATE = 6
/** Rows to fill beyond which alternatives are searched for on a sample. */
const SAMPLE_ROWS = 1000
/** Rows an atom's fingerprint is taken over. */
const SIGNATURE_ROWS = 500
/** Hard limit on settled labels, so a pathological input cannot hang the grid. */
const MAX_SETTLED = 60_000

/**
 * Finds the simplest program that reproduces every example and fills every
 * other row that has input. Returns `null` when there is none: the examples
 * contradict each other, they need knowledge the language lacks (arithmetic,
 * lookups), nothing in the output comes from the input, or the pattern does
 * not apply to some remaining row.
 */
export function flashFill(input: FlashFillInput): FlashFillResult | null {
  return flashFillCandidates(input, { alternatives: 3 })[0] ?? null
}

/**
 * Every program consistent with the examples that gives a different result, best first, at most
 * `alternatives` of them. "Best" is the simplest program, unless a slightly more complex one gives
 * results shaped like the examples on clearly more rows (two examples "Smith" and "Doe" read as
 * "the last word" rather than "the third word, or the second" when a row has no third word).
 */
export function flashFillCandidates(input: FlashFillInput, options: FlashFillOptions = {}): FlashFillResult[] {
  const limit = Math.max(1, options.alternatives ?? 1)
  const { sources } = input
  const exampleRows: number[] = []
  const fillRows: number[] = []
  for (let r = 0; r < sources.length; r++) {
    const example = input.examples[r]
    if (example !== null && example !== undefined && example !== '') exampleRows.push(r)
    else if (sources[r].some((text) => text !== '' && text !== undefined)) fillRows.push(r)
  }
  if (!exampleRows.length || !fillRows.length) return []
  const outputs = exampleRows.map((r) => input.examples[r] as string)
  if (outputs.some((text) => text.length > MAX_OUTPUT)) return []
  // An example row whose inputs are all empty cannot have been derived from anything.
  if (exampleRows.some((r) => sources[r].every((text) => !text))) return []

  const context: Context = { sources, tokens: new Tokens(), columns: new Columns(sources, [...exampleRows, ...fillRows]) }
  const first = exampleRows[0]
  const firstOutput = outputs[0]
  const wantAlternatives = limit > 1
  // Alternatives are searched for on a sample of a long column, then checked on every row.
  const sampled = wantAlternatives && fillRows.length > SAMPLE_ROWS
  const searchRows = sampled ? Array.from({ length: SAMPLE_ROWS }, (_, i) => fillRows[Math.floor((i * fillRows.length) / SAMPLE_ROWS)]) : fillRows

  const candidateCache = new Map<string, Candidate[]>()
  const candidates = (target: string) => {
    let list = candidateCache.get(target)
    if (!list) candidateCache.set(target, list = candidatesFor(context, first, target))
    return list
  }
  /**
   * Whether an atom yields something on every row to fill, and (when alternatives are wanted) a
   * fingerprint of everything it yields, so atoms that agree on every row count as one.
   * Worked out once per atom, and only for atoms the search wants to use.
   */
  const infoCache = new Map<string, { fills: boolean; signature: string }>()
  const infoOf = (candidate: Candidate) => {
    let info = infoCache.get(candidate.key)
    if (info) return info
    if (candidate.atom.kind === 'const') info = { fills: true, signature: `c${candidate.atom.text}` }
    else if (!wantAlternatives) {
      let fills = true
      for (const row of searchRows) {
        if (runAtom(context, candidate.atom, row) === null) {
          fills = false
          break
        }
      }
      info = { fills, signature: candidate.key }
    } else {
      // The fingerprint covers the first rows only: atoms that agree that far are near enough the same reading.
      const pieces: (string | null)[] = []
      let fills = true
      for (let i = 0; i < searchRows.length; i++) {
        const piece = runAtom(context, candidate.atom, searchRows[i])
        if (piece === null) {
          fills = false
          break
        }
        if (i < SIGNATURE_ROWS) pieces.push(piece)
      }
      if (fills) for (const row of exampleRows) pieces.push(runAtom(context, candidate.atom, row))
      info = { fills, signature: fills ? hashTexts(pieces) : '' }
    }
    infoCache.set(candidate.key, info)
    return info
  }

  const perState = wantAlternatives ? LABELS_PER_STATE : 1
  const settled = new Map<string, number>()
  /** Costs of the labels queued per state, cheapest first, at most `perState` of them. */
  const queued = new Map<string, number[]>()
  const frontier = new Frontier()
  let seq = 0
  const startPositions = outputs.map(() => 0)
  frontier.push({ cost: 0, positions: startPositions, dynamic: false, previous: null, atom: null, key: `${startPositions.join(',')}|0`, seq: seq++ })

  const found: Array<{ result: FlashFillResult; cost: number; hash: string }> = []
  const seen = new Set<string>()
  let bestCost = Infinity
  let settledCount = 0
  let goalsSeen = 0

  while (frontier.size) {
    const current = frontier.pop()!
    const done = settled.get(current.key) ?? 0
    if (done >= perState) continue
    settled.set(current.key, done + 1)
    if (++settledCount > MAX_SETTLED) break
    if (current.cost > bestCost + ALTERNATIVE_WINDOW) break

    if (current.dynamic && current.positions.every((p, i) => p === outputs[i].length)) {
      goalsSeen++
      const program: Program = []
      for (let label: Label | null = current; label?.atom; label = label.previous) program.unshift(label.atom)
      const result: (string | null)[] = new Array(sources.length).fill(null)
      exampleRows.forEach((row, i) => (result[row] = outputs[i]))
      let complete = true
      for (const row of searchRows) {
        const text = runProgram(context, program, row)
        if (!text) {
          complete = false
          break
        }
        result[row] = text
      }
      if (complete) {
        const hash = hashTexts(searchRows.map((row) => result[row]))
        if (!seen.has(hash)) {
          seen.add(hash)
          bestCost = Math.min(bestCost, current.cost)
          found.push({ result: { program, description: describeProgram(program), outputs: result, filled: fillRows }, cost: current.cost, hash })
          if (found.length >= limit + 2) break
        }
      }
      if (!wantAlternatives && found.length) break
      if (goalsSeen > 200) break
      continue
    }

    const at = current.positions[0]
    const used = wantAlternatives ? new Set<string>() : null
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
        if ((settled.get(key) ?? 0) >= perState) continue
        const costs = queued.get(key)
        if (costs && costs.length >= perState && costs[costs.length - 1] <= cost) continue
        const info = infoOf(candidate)
        if (!info.fills) continue
        if (used) {
          const signature = `${end}|${info.signature}`
          if (used.has(signature)) continue
          used.add(signature)
        }
        const list = costs ?? []
        let index = list.length
        while (index > 0 && list[index - 1] > cost) index--
        list.splice(index, 0, cost)
        if (list.length > perState) list.pop()
        if (!costs) queued.set(key, list)
        frontier.push({ cost, positions, dynamic, previous: current, atom: candidate.atom, key, seq: seq++ })
      }
    }
  }
  if (sampled) {
    // Fill the rows the sample skipped; a program that fails on one of them is dropped.
    const verified = new Set<string>()
    for (let i = found.length - 1; i >= 0; i--) {
      const { result } = found[i]
      let complete = true
      for (const row of fillRows) {
        if (result.outputs[row] !== null) continue
        const text = runProgram(context, result.program, row)
        if (!text) {
          complete = false
          break
        }
        result.outputs[row] = text
      }
      const hash = complete ? hashTexts(fillRows.map((row) => result.outputs[row])) : ''
      if (!complete || verified.has(hash)) found.splice(i, 1)
      else verified.add(hash)
    }
    // Nothing found on the sample holds for the whole column: search again over every row.
    if (!found.length) return flashFillCandidates(input, { alternatives: 1 })
  }
  if (!found.length) return []

  // Shape: the share of filled rows whose result is shaped like one of the examples.
  const exampleShapes = new Set(outputs.map(shapeOf))
  const shapeScore = (result: FlashFillResult) => {
    let matching = 0
    for (const row of fillRows) if (exampleShapes.has(shapeOf(result.outputs[row] ?? ''))) matching++
    return matching / fillRows.length
  }
  const scored = found.map((entry) => ({ ...entry, shape: shapeScore(entry.result) }))
  const simplest = scored[0]
  // A clearly better fit for the column's shape wins over a program that is only a little simpler.
  // One example says little about shape (its punctuation may be incidental: "john" from "john@…" is
  // still the part before the "@" when another row has "jane.doe"), so shape counts only once two or
  // more examples agree on one.
  const window = outputs.length >= 2 && exampleShapes.size === 1 ? SHAPE_WINDOW : -1
  // And only when the simplest program misses the shape on most rows: "/etc" among "/home/ada" and
  // "/var/log" is a different shape but still the right answer.
  let best = simplest
  if (simplest.shape < 0.5 && fillRows.length >= SHAPE_MIN_ROWS) {
    for (const entry of scored) {
      if (entry.shape >= best.shape + 0.3 && entry.cost <= simplest.cost + window) best = entry
    }
  }
  const ordered = [best, ...scored.filter((entry) => entry !== best)]
  return ordered.slice(0, limit).map((entry) => entry.result)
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
    if (atom.kind === 'initials') return `initials of ${column}${atom.sep ? ` separated by ${JSON.stringify(atom.sep)}` : ''}${atom.case === 'none' ? '' : `, ${atom.case} case`}`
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
