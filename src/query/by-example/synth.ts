/**
 * Cleaning by example: from a few rows' wanted outputs, find query steps that give
 * them, and what those steps give on every other row.
 *
 * The search is Flash Fill's (src/tools/flash-fill/logic.ts): a cheapest-path search
 * over how much of every example's output has been produced, where each edge is a
 * part that yields exactly the next piece of every example. Candidate parts are
 * enumerated from the first example only (every program must reproduce it) and the
 * constants are priced by Flash Fill's `constCost`. The difference is the language:
 * every part here is something the query steps can do (Extract, Transform, Replace,
 * Format Number/Date, Digit Pattern, Prefix/Suffix, Map Values; parts joined by Merge
 * Columns), so the result is a list of ordinary, editable steps (program.ts).
 *
 * Ranking: simplicity (the path's cost), then consistency over the rows that have no
 * example: programs that leave rows blank, or give results unlike the examples'
 * shape, lose. When the next-best program is nearly as good and gives a different
 * result on some row, the answer is "ambiguous" with that row, so the user can give
 * one more example there.
 *
 * The search looks at a sample (the examples, the first rows the user sees, and rows
 * spread over the rest); the chosen steps are then run on every row. Pure.
 */
import type { CellScalar } from '../../data/model'
import { constCost, shapeOf } from '../../tools/flash-fill/logic'
import { readDate, writeDate, type Ymd } from '../date-pattern'
import { describeStep } from '../describe'
import { DATE_PATTERN_TOKENS, type Step, type StepBody } from '../model'
import { type Case, type Clean, describeProgram, evalPart, type Part, type PartOp, type Program, type SourceColumn, simulate, toSteps } from './program'
import { type ExtractSpec, extractText, formatNumberText, isoYmdOf, mapKey, maskText, numberOf, properCase, replaceText, transformText, valueText } from './values'

export interface ByExampleInput {
  /** Every column of the table. */
  columns: SourceColumn[]
  /** Every row: one value per column (dates as epoch milliseconds or ISO text). */
  rows: CellScalar[][]
  /** Columns the result may be computed from (indexes into `columns`). Replace mode: exactly one. */
  sources: number[]
  /** Wanted outputs, by row index. */
  examples: Array<{ row: number; output: string }>
  mode: 'replace' | 'add'
  /** Replace: the source column's name. Add: the new column's name. */
  target: string
  /** Rows the user sees; an ambiguity is looked for there first. Default 50. */
  previewRows?: number
  /** Search time budget in milliseconds (default 250). The final run over every row is not counted. */
  budgetMs?: number
}

export interface Suggestion {
  program: Program
  steps: StepBody[]
  /** The program in words: "Name → Part 2 split by ', ' + ' ' + …". */
  description: string
  /** Each step in words, as the step list shows it. */
  stepWords: string[]
  /** The result per row (every row for the best suggestion; search rows only for alternatives). */
  outputs: Array<string | null>
  score: number
}

export interface ByExampleResult {
  best: Suggestion | null
  /** Other readings, best first (outputs on the searched rows only). */
  alternatives: Suggestion[]
  /** The best two readings differ here and are about as likely: one more example is needed. */
  ambiguous: { row: number; values: Array<string | null> } | null
  /** Why there is no suggestion. */
  reason: string | null
}

// ------------------------------------------------------------------ settings

const SAMPLE_ROWS = 300
const LABELS_PER_STATE = 3
const MAX_FOUND = 14
const MAX_SETTLED = 25_000
const COST_WINDOW = 4
/** Extra score per share of searched rows a program leaves blank. */
const BLANK_COST = 3
/** Extra score per share of rows whose result is not shaped like the examples (two or more examples of one shape). */
const SHAPE_COST = 1.2
/** Alternatives within this score of the best one that differ somewhere make the answer ambiguous. */
const AMBIGUITY_WINDOW = 0.6
const MAX_OUTPUT = 300
const MAP_MAX_VALUES = 40

const DATE_FROM_PATTERNS = [
  'yyyy-mm-dd', 'yyyy/mm/dd', 'yyyy.mm.dd', 'yyyymmdd', 'dd/mm/yyyy', 'mm/dd/yyyy', 'dd-mm-yyyy', 'mm-dd-yyyy', 'dd.mm.yyyy',
  'dd/mm/yy', 'mm/dd/yy', 'd mmm yyyy', 'd mmmm yyyy', 'mmm d, yyyy', 'mmmm d, yyyy', 'd-mmm-yyyy', 'd-mmm-yy', 'mmm d yyyy', 'mmmm d yyyy',
]
const REPLACEMENTS = ['', ' ', '-', '.', '/', '_', ',', ':']
const INITIAL_SEPARATORS = ['', '.', ' ', '. ']

// ------------------------------------------------------------------ costs

const CLEAN_COST: Record<Clean, number> = { none: 0, trim: 0.08, collapse: 0.12 }
const CASE_COST: Record<Case, number> = { none: 0, upper: 0.1, lower: 0.1, proper: 0.12 }

function delimiterCost(d: string): number {
  if (d === '@') return -0.1
  if (/^[,;|/\-_.:]$/.test(d)) return 0
  if (d === ' ') return 0.04
  // ", " is likelier meant than "," followed by trimming.
  if (/^[,;|-] $/.test(d) || d === ' - ') return -0.01
  return 0.1 + 0.02 * d.length
}

function opCost(op: PartOp | null): number {
  if (!op) return 0
  if (op.op === 'replace') return 0.55
  const s = op.spec
  switch (s.mode) {
    case 'token': return 0.3 + delimiterCost(s.delimiter!) + 0.02 * (Math.abs(s.index!) - 1) + (s.index! < 0 ? 0.03 : 0)
    case 'before':
    case 'after': return 0.36 + delimiterCost(s.delimiter!) + (s.fromEnd ? 0.06 : 0)
    case 'between': return 0.5 + delimiterCost(s.delimiter!) + delimiterCost(s.endDelimiter!)
    case 'first':
    case 'last': return 0.75 + 0.01 * (s.count ?? 1) + (s.mode === 'last' ? 0.03 : 0)
    case 'range': return 1.05 + 0.01 * (s.start ?? 1)
    case 'digits': return 0.45
    case 'initials': return 0.6 + (s.delimiter ? 0.02 : 0)
  }
}

function partCost(part: Part, inputs: string[]): number {
  switch (part.kind) {
    case 'const': return constCost(part.text, inputs)
    case 'text': return 1 + CLEAN_COST[part.clean] + opCost(part.op) + (part.trimAfter ? 0.1 : 0) + CASE_COST[part.case] + (part.pad ? 0.3 : 0)
    case 'number': return 1.2 + 0.02 * part.decimals + (part.thousands ? 0.05 : 0)
    case 'date': return 1.2 + (part.from ? 0.02 * DATE_FROM_PATTERNS.indexOf(part.from) : 0)
    case 'mask': return 1.4
  }
}

function partKey(part: Part): string {
  return JSON.stringify(part)
}

// ------------------------------------------------------------------ candidates from the first example

interface Candidate {
  part: Part
  cost: number
  key: string
}

interface Extracted {
  op: PartOp | null
  clean: Clean
  out: string
}

/** Delimiters worth trying in a text: its punctuation and spaces, and short runs of them (", "). */
function delimitersOf(text: string): string[] {
  const found = new Set<string>()
  for (const ch of text) if (!/[\p{L}\p{N}]/u.test(ch)) found.add(ch)
  for (const m of text.matchAll(/[^\p{L}\p{N}]{2,3}/gu)) found.add(m[0])
  return [...found].slice(0, 14)
}

function extractsOf(text: string, clean: Clean, sink: Extracted[]): void {
  const push = (op: PartOp | null, out: string | null) => {
    if (out) sink.push({ op, clean, out })
  }
  const ex = (spec: ExtractSpec) => push({ op: 'extract', spec }, extractText(text, spec))
  push(null, text)
  const length = Math.min(text.length, 40)
  for (let n = 1; n < length; n++) {
    ex({ mode: 'first', count: n })
    ex({ mode: 'last', count: n })
  }
  const delimiters = delimitersOf(text)
  for (const d of delimiters) {
    for (const fromEnd of [false, true]) {
      if (fromEnd && text.indexOf(d) === text.lastIndexOf(d)) continue
      ex({ mode: 'before', delimiter: d, ...(fromEnd ? { fromEnd } : {}) })
      ex({ mode: 'after', delimiter: d, ...(fromEnd ? { fromEnd } : {}) })
    }
    const parts = text.split(d)
    if (parts.length >= 2) {
      for (let k = 1; k <= Math.min(parts.length, 12); k++) {
        ex({ mode: 'token', delimiter: d, index: k })
        ex({ mode: 'token', delimiter: d, index: -k })
      }
    }
    for (const e of delimiters) ex({ mode: 'between', delimiter: d, endDelimiter: e })
    for (const r of REPLACEMENTS) if (r !== d && d.length === 1) push({ op: 'replace', find: d, replace: r }, replaceText(text, d, r))
  }
  if (/\d/.test(text) && /\D/.test(text)) ex({ mode: 'digits' })
  if (/[\t\n\f\r -]/.test(text.trim())) for (const sep of INITIAL_SEPARATORS) ex({ mode: 'initials', delimiter: sep })
}

const CASES: Case[] = ['none', 'upper', 'lower', 'proper']
const recase = (text: string, c: Case) => (c === 'none' ? text : transformText(text, c)!)

/** Ways of writing a date so that it reads `target` (patterns of d/m/y tokens and literal punctuation). */
function datePatterns(date: Ymd, target: string, limit = 24): string[] {
  const out: string[] = []
  const tokens = [...DATE_PATTERN_TOKENS]
  const walk = (at: number, pattern: string) => {
    if (out.length >= limit) return
    if (at === target.length) {
      if (/[dmy]/.test(pattern)) out.push(pattern)
      return
    }
    for (const token of tokens) {
      const piece = writeDate(date, token)
      if (target.startsWith(piece, at)) walk(at + piece.length, pattern + token)
    }
    const ch = target[at]
    if (!/[\p{L}\p{N}]/u.test(ch)) walk(at + 1, pattern + ch)
  }
  walk(0, '')
  return out
}

class Candidates {
  private readonly cache = new Map<string, Candidate[]>()
  private readonly index = new Map<string, Extracted[]>()
  private readonly inputs: string[]
  private readonly dates: Array<{ source: number; from: string | null; date: Ymd }> = []

  constructor(private readonly input: ByExampleInput, private readonly values: readonly CellScalar[], cleans: Map<number, Clean[]>) {
    this.inputs = input.sources.map((s) => valueText(values[s], input.columns[s].kind) ?? '')
    for (const source of input.sources) {
      const text = valueText(values[source], input.columns[source].kind)
      if (text === null) continue
      const extracted: Extracted[] = []
      for (const clean of cleans.get(source) ?? ['none']) {
        const cleaned = clean === 'none' ? text : transformText(text, clean)!
        if (cleaned) extractsOf(cleaned, clean, extracted)
      }
      for (const e of extracted) {
        const add = (key: string) => {
          let list = this.index.get(key)
          if (!list) this.index.set(key, list = [])
          list.push({ ...e, source } as Extracted & { source: number })
        }
        add(e.out.toLowerCase())
        const trimmed = transformText(e.out, 'trim')!
        if (trimmed !== e.out && trimmed) add(`\u0000${trimmed.toLowerCase()}`)
      }
      const kind = input.columns[source].kind
      if (kind === 'date' || kind === 'datetime') {
        const date = isoYmdOf(values[source], kind)
        if (date) this.dates.push({ source, from: null, date })
      } else {
        for (const from of DATE_FROM_PATTERNS) {
          const date = readDate(text, from)
          if (date) this.dates.push({ source, from, date })
        }
      }
    }
  }

  for(target: string): Candidate[] {
    let list = this.cache.get(target)
    if (list) return list
    list = []
    const seen = new Set<string>()
    const add = (part: Part) => {
      const key = partKey(part)
      if (seen.has(key)) return
      seen.add(key)
      list!.push({ part, cost: partCost(part, this.inputs), key })
    }
    add({ kind: 'const', text: target })
    const lower = target.toLowerCase()
    const fromIndex = (key: string, trimAfter: boolean, pad: number, want: string) => {
      for (const e of (this.index.get(key) ?? []) as Array<Extracted & { source: number }>) {
        const value = trimAfter ? transformText(e.out, 'trim')! : e.out
        for (const c of CASES) {
          let out = recase(value, c)
          if (pad) out = out.length < pad ? out.padStart(pad, '0') : out
          if (out === want) add({ kind: 'text', source: e.source, clean: e.clean, op: e.op, trimAfter, case: c, pad })
        }
      }
    }
    fromIndex(lower, false, 0, target)
    fromIndex(`\u0000${lower}`, true, 0, target)
    const zeros = /^0+(?=\d)/.exec(target)?.[0].length ?? 0
    for (let k = 1; k <= zeros; k++) fromIndex(lower.slice(k), false, target.length, target)
    // A range of characters: wherever the piece occurs.
    for (const source of this.input.sources) {
      const text = valueText(this.values[source], this.input.columns[source].kind)
      if (!text) continue
      const haystack = text.toLowerCase()
      if (haystack.length !== text.length) continue
      for (let at = haystack.indexOf(lower); at > 0 && at < 60; at = haystack.indexOf(lower, at + 1)) {
        const spec: ExtractSpec = { mode: 'range', start: at + 1, count: target.length }
        const piece = extractText(text, spec)!
        for (const c of CASES) if (recase(piece, c) === target) add({ kind: 'text', source, clean: 'none', op: { op: 'extract', spec }, trimAfter: false, case: c, pad: 0 })
      }
      // Numbers with fixed decimals.
      const value = numberOf(this.values[source], this.input.columns[source].kind)
      if (value !== null && /\d/.test(target)) {
        for (let decimals = 0; decimals <= 4; decimals++) {
          for (const thousands of [false, true]) {
            if (thousands && Math.abs(value) < 1000) continue
            if (formatNumberText(value, decimals, thousands) === target) add({ kind: 'number', source, decimals, thousands })
          }
        }
      }
      // Digits poured into a pattern.
      const digits = (target.match(/\d/g) ?? []).length
      if (digits >= 4 && /[^\d]/.test(target)) {
        const pattern = target.replace(/\d/g, '#')
        if (maskText(text, pattern) === target) add({ kind: 'mask', source, pattern })
      }
    }
    for (const d of this.dates) for (const to of datePatterns(d.date, target)) add({ kind: 'date', source: d.source, from: d.from, to })
    list.sort((a, b) => a.cost - b.cost)
    this.cache.set(target, list)
    return list
  }
}

// ------------------------------------------------------------------ search

interface Label {
  cost: number
  positions: number[]
  dynamic: boolean
  previous: Label | null
  part: Part | null
  key: string
  seq: number
}

class Heap {
  private readonly items: Label[] = []
  get size() {
    return this.items.length
  }

  private less(a: Label, b: Label) {
    return a.cost < b.cost || (a.cost === b.cost && a.seq < b.seq)
  }

  push(label: Label) {
    const items = this.items
    items.push(label)
    for (let i = items.length - 1; i > 0;) {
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
      for (let i = 0; ;) {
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

const now = () => (typeof performance !== 'undefined' ? performance.now() : Date.now())

function hash(texts: Iterable<string | null>): string {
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

/** Rows searched: the examples, the first rows shown, then rows spread over the rest. */
function searchRowsOf(input: ByExampleInput, examples: number[]): number[] {
  const total = input.rows.length
  const rows = new Set(examples)
  const shown = Math.min(total, input.previewRows ?? 50)
  for (let r = 0; r < shown; r++) rows.add(r)
  const rest = total - shown
  const want = Math.max(0, SAMPLE_ROWS - rows.size)
  if (rest > 0 && want > 0) {
    if (rest <= want) for (let r = shown; r < total; r++) rows.add(r)
    else for (let i = 0; i < want; i++) rows.add(shown + Math.floor((i * rest) / want))
  }
  return [...rows].sort((a, b) => a - b)
}

/** The steps for a program: case transforms applied once after merging when that gives the same results. */
function stepsFor(program: Program, input: ByExampleInput, rows: readonly number[]): StepBody[] | null {
  const ctx = { columns: input.columns, mode: input.mode, target: input.target }
  const plain = toSteps(program, ctx, { hoistCase: false })
  const hoisted = toSteps(program, ctx)
  if (JSON.stringify(plain) === JSON.stringify(hoisted)) return plain
  for (const r of rows) {
    if (simulate(plain, input.columns, input.rows[r], input.target) !== simulate(hoisted, input.columns, input.rows[r], input.target)) return plain
  }
  return hoisted
}

function words(steps: readonly StepBody[]): string[] {
  return steps.map((step) => describeStep({ ...step, id: '' } as Step))
}

/**
 * Programs that reproduce the examples, best first, with what the best one gives on every row.
 * See the module comment for the search and the ranking.
 */
export function synthesize(input: ByExampleInput): ByExampleResult {
  const started = now()
  const budget = input.budgetMs ?? 250
  const none = (reason: string): ByExampleResult => ({ best: null, alternatives: [], ambiguous: null, reason })
  const examples = input.examples.filter((e) => e.row >= 0 && e.row < input.rows.length && e.output !== '')
  if (!examples.length) return none('Type the result you want for a row.')
  if (!input.sources.length) return none('Choose at least one column to use.')
  if (input.mode === 'replace' && input.sources.length !== 1) return none('Cleaning in place uses one column.')
  if (examples.some((e) => e.output.length > MAX_OUTPUT)) return none('An example is too long.')
  const byRow = new Map<number, string>()
  for (const e of examples) {
    if (byRow.has(e.row) && byRow.get(e.row) !== e.output) return none('Two examples for one row disagree.')
    byRow.set(e.row, e.output)
  }
  const exampleRows = [...byRow.keys()]
  const outputs = exampleRows.map((r) => byRow.get(r)!)
  const texts = (r: number) => input.sources.map((s) => valueText(input.rows[r][s], input.columns[s].kind))
  if (exampleRows.some((r) => texts(r).every((t) => t === null || t === ''))) return none('An example row has nothing to work from: its columns are blank.')

  const searchRows = searchRowsOf(input, exampleRows)
  const exampleSet = new Set(exampleRows)
  const unlabeled = searchRows.filter((r) => !exampleSet.has(r) && texts(r).some((t) => t !== null && t !== ''))

  // Cleaning before extracting is tried only when some row would change.
  const cleans = new Map<number, Clean[]>()
  for (const s of input.sources) {
    const list: Clean[] = ['none']
    const sample = searchRows.map((r) => valueText(input.rows[r][s], input.columns[s].kind) ?? '')
    if (sample.some((t) => /^[\t\n\f\r ]|[\t\n\f\r ]$/.test(t))) list.push('trim')
    if (sample.some((t) => /[\t\n\f\r ]{2}|[\t\n\f\r]/.test(t.trim()))) list.push('collapse')
    cleans.set(s, list)
  }

  const candidates = new Candidates(input, input.rows[exampleRows[0]], cleans)
  const evalCache = new Map<string, Array<string | null>>()
  const blankShare = new Map<string, number>()
  const partOn = (c: Candidate, exampleIndex: number) => {
    let list = evalCache.get(c.key)
    if (!list) evalCache.set(c.key, list = exampleRows.map((r) => evalPart(c.part, input.rows[r], input.columns)))
    return list[exampleIndex]
  }
  const blanks = (c: Candidate) => {
    let share = blankShare.get(c.key)
    if (share === undefined) {
      let empty = 0
      if (c.part.kind !== 'const') for (const r of unlabeled) if (!evalPart(c.part, input.rows[r], input.columns)) empty++
      share = unlabeled.length ? empty / unlabeled.length : 0
      blankShare.set(c.key, share)
    }
    return share
  }

  const first = outputs[0]
  const settled = new Map<string, number>()
  const heap = new Heap()
  let seq = 0
  heap.push({ cost: 0, positions: outputs.map(() => 0), dynamic: false, previous: null, part: null, key: `${outputs.map(() => 0).join(',')}|0`, seq: seq++ })
  const found: Array<{ program: Program; cost: number }> = []
  let bestCost = Infinity
  let settledCount = 0
  while (heap.size) {
    if (now() - started > budget && found.length) break
    const current = heap.pop()!
    const done = settled.get(current.key) ?? 0
    if (done >= LABELS_PER_STATE) continue
    settled.set(current.key, done + 1)
    if (++settledCount > MAX_SETTLED || current.cost > bestCost + COST_WINDOW) break
    if (current.positions.every((p, i) => p === outputs[i].length)) {
      if (!current.dynamic) continue
      const parts: Part[] = []
      for (let label: Label | null = current; label?.part; label = label.previous) parts.unshift(label.part)
      found.push({ program: { kind: 'concat', parts }, cost: current.cost })
      bestCost = Math.min(bestCost, current.cost)
      if (found.length >= MAX_FOUND) break
      continue
    }
    const at = current.positions[0]
    for (let end = at + 1; end <= first.length; end++) {
      for (const candidate of candidates.for(first.slice(at, end))) {
        const positions = [end]
        let consistent = true
        for (let i = 1; i < exampleRows.length; i++) {
          const piece = partOn(candidate, i)
          if (piece === null || !outputs[i].startsWith(piece, current.positions[i])) {
            consistent = false
            break
          }
          positions.push(current.positions[i] + piece.length)
        }
        if (!consistent) continue
        const dynamic = current.dynamic || candidate.part.kind !== 'const'
        const key = `${positions.join(',')}|${dynamic ? 1 : 0}`
        if ((settled.get(key) ?? 0) >= LABELS_PER_STATE) continue
        const cost = current.cost + candidate.cost + BLANK_COST * blanks(candidate)
        heap.push({ cost, positions, dynamic, previous: current, part: candidate.part, key, seq: seq++ })
      }
    }
  }

  // A lookup table, when the examples cover every distinct value of one column.
  // Only when some row has no example (else there is nothing to learn from the table).
  if (exampleRows.length >= 2 && input.sources.length === 1 && unlabeled.length) {
    const source = input.sources[0]
    const keys = new Map<string, string>()
    let covered = true
    for (let r = 0; r < input.rows.length && covered; r++) {
      const text = valueText(input.rows[r][source], input.columns[source].kind)
      if (text === null) continue
      const key = mapKey(text)
      if (!keys.has(key)) {
        if (keys.size >= MAP_MAX_VALUES) covered = false
        keys.set(key, text)
      }
    }
    const pairs = new Map<string, { from: string; to: string }>()
    for (const [r, out] of byRow) {
      const text = valueText(input.rows[r][source], input.columns[source].kind)
      if (text === null) {
        covered = false
        break
      }
      const known = pairs.get(mapKey(text))
      if (known && known.to !== out) covered = false
      if (!known) pairs.set(mapKey(text), { from: text.replace(/^ +| +$/g, ''), to: out })
    }
    if (covered && [...keys.keys()].every((k) => pairs.has(k)) && [...pairs.values()].some((p) => p.from !== p.to)) {
      found.push({ program: { kind: 'map', source, pairs: [...pairs.values()] }, cost: 2.5 + 0.35 * pairs.size })
    }
  }
  if (!found.length) return none('No combination of steps gives these examples. Check them, or try different examples.')

  // Score every program on the searched rows; drop those that do not reproduce the examples.
  const exampleShapes = new Set(outputs.map(shapeOf))
  const useShape = outputs.length >= 2 && exampleShapes.size === 1
  const scored: Suggestion[] = []
  const seen = new Set<string>()
  for (const { program, cost } of found.sort((a, b) => a.cost - b.cost)) {
    const steps = stepsFor(program, input, searchRows)
    if (!steps) continue
    const outs: Array<string | null> = new Array(input.rows.length).fill(null)
    let ok = true
    for (const r of searchRows) {
      outs[r] = simulate(steps, input.columns, input.rows[r], input.target)
      if (exampleSet.has(r) && outs[r] !== byRow.get(r)) {
        ok = false
        break
      }
    }
    if (!ok) continue
    const fingerprint = hash(searchRows.map((r) => outs[r]))
    if (seen.has(fingerprint)) continue
    seen.add(fingerprint)
    let empty = 0
    let shaped = 0
    for (const r of unlabeled) {
      if (!outs[r]) empty++
      else if (exampleShapes.has(shapeOf(outs[r]!))) shaped++
    }
    const n = unlabeled.length || 1
    const score = cost + (program.kind === 'concat' ? 0 : BLANK_COST * empty / n) + (useShape ? SHAPE_COST * (1 - shaped / n) : 0)
    scored.push({ program, steps, description: describeProgram(program, input.columns), stepWords: words(steps), outputs: outs, score })
  }
  if (!scored.length) return none('No combination of steps gives these examples.')
  scored.sort((a, b) => a.score - b.score)
  const [best, ...alternatives] = scored

  // Ambiguous: a close second reading that disagrees on a row (the rows shown first).
  let ambiguous: ByExampleResult['ambiguous'] = null
  for (const other of alternatives) {
    if (other.score > best.score + AMBIGUITY_WINDOW) break
    const row = searchRows.find((r) => !exampleSet.has(r) && other.outputs[r] !== best.outputs[r])
    if (row !== undefined) {
      ambiguous = { row, values: [best.outputs[row], other.outputs[row]] }
      break
    }
  }

  // The chosen steps on every row.
  const done = new Set(searchRows)
  for (let r = 0; r < input.rows.length; r++) if (!done.has(r)) best.outputs[r] = simulate(best.steps, input.columns, input.rows[r], input.target)
  return { best, alternatives, ambiguous, reason: null }
}
