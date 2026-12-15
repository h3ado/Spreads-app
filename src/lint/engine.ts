/**
 * Formula linting as you type: checks the text in the cell editor or the formula bar
 * against its neighbours and the workbook and returns problems with a position in the
 * text, a one-line message and, where there is an obvious one, a quick fix (the whole
 * new formula text).
 *
 * Pure: no engine, no DOM. The caller gives a read-only view of the sheet around the
 * edited cell (./context.ts builds one from Univer). Runs on the main thread, debounced
 * by the caller; a typical formula takes well under a millisecond.
 *
 * The text is read with the audit's tokenizer and parser (src/audit/formula/parse.ts),
 * which already knows structured references (`Table1[Col]`, `[@Qty]` are `table`
 * tokens) and treats `A2.Price` dot syntax as a name; this file recognises those dot
 * forms as "field references" so they are compared like references and never taken
 * for unknown names. Rules about the formula's shape compare it with the formulas
 * beside it (same column ±3 rows, else same row ±3 columns) in relative (R1C1) form,
 * and only fire when the two agree everywhere except in the one thing the rule is about.
 */
import { MAX_COLUMN, MAX_ROW, type Node, parseFormula, type ParsedRef, parseRef, quoteSheet, tokenize, type Token, walk, columnLabel } from '../audit/formula/parse'
import { LINT_RULE_INFO, type LintRuleId, type LintSeverity } from './rules'
import { rowLabel, scaleAt } from '../finance/integrity/light'
import { isExpenseLabel, isProfitLabel, scaleName } from '../finance/integrity/text'

export type LintScalar = string | number | boolean | null

export interface LintCell {
  /** Formula text with its `=`, or null. */
  formula: string | null
  /** Value (calculated or typed); null when empty. */
  value: LintScalar
}

export interface LintContext {
  /** The edited cell (zero-based). */
  row: number
  column: number
  /** Name of the edited cell's sheet, so `Sheet1!B2` on the same sheet counts as local. */
  sheet?: string
  /** A cell on the edited cell's sheet; null when empty. */
  cell(row: number, column: number): LintCell | null
  /** A cell on another sheet by name; undefined when there is no such sheet. */
  cellOn?(sheet: string, row: number, column: number): LintCell | null | undefined
  /** Upper-case names of the functions the engine knows (built-in, custom, plugin). Empty: the unknown-function rule is off. */
  functions?: ReadonlySet<string>
  /** Upper-case defined names (a named LAMBDA may be called like a function). */
  names?: ReadonlySet<string>
  /**
   * Where the caret is in the text, when known. At the very end the user is still typing,
   * so a missing closing parenthesis or quote is not reported yet (Enter adds parentheses).
   */
  caret?: number
  /**
   * The forecast columns of the timeline over the edited cell's column (src/finance/timeline),
   * when there is one and the cell is below its header: the `forecast-break` rule compares the
   * formula with the same row in those columns.
   */
  forecast?: { timeline: string; columns: readonly number[]; source?: string }
  /** Sheet size, to clip whole-column references; defaults to Excel's. */
  rowCount?: number
  columnCount?: number
}

export interface LintFix {
  /** Button text: "Extend to B2:B10". */
  label: string
  /** The whole new formula text, with its `=`. */
  text: string
}

export interface LintProblem {
  rule: LintRuleId
  severity: LintSeverity
  /** One line. Plain text: always shown with textContent. */
  message: string
  /** Offsets into the formula text (with its `=`); `end` exclusive, `end > start`. */
  start: number
  end: number
  fix?: LintFix
}

export type LintRuleSwitches = Partial<Record<LintRuleId, boolean>>

/** How far up/down (or left/right) neighbours are read. */
const REACH = 3
/** Rows scanned at most to decide whether a lookup column is sorted, or a sum range holds a subtotal. */
const SCAN_LIMIT = 1000
/** Range ends this many rows/columns apart from the neighbours' still count as "shorter/longer". */
const RANGE_SLACK = 2

const SHEET_PREFIX = /^((?:\[[^\]]+\])?(?:'(?:[^']|'')+'|[A-Za-z0-9_.¡-￿]+)!)/
/** `A2.Price`, `'My Sheet'!$A$2.Capital`, `A2.[52 week high]` (dot syntax for linked data types). */
const FIELD_REF = /^((?:(?:\[[^\]]+\])?(?:'(?:[^']|'')+'|[A-Za-z0-9_¡-￿]+)!)?\$?[A-Za-z]{1,3}\$?[0-9]{1,7})\.(.+)$/

/** Functions whose single-cell arguments are expected to be empty sometimes. */
const EMPTY_OK = /^(IS[A-Z.]*|ROW|ROWS|COLUMN|COLUMNS|CELL|OFFSET|ADDRESS|COUNTBLANK|COUNTA|INDIRECT|AREAS|FORMULATEXT|N|T|TYPE|HYPERLINK|IFERROR|IFNA|SHEET|SHEETS)$/
const ALWAYS_KNOWN = new Set(['LET', 'LAMBDA'])

const fnName = (name: string) => name.toUpperCase().replace(/^(?:_XLFN\.|_XLWS\.)+/, '')

// ------------------------------------------------------------------- units

/** A token reduced to what the shape rules compare. Spaces are dropped. */
interface Unit {
  kind: 'ref' | 'field' | 'number' | 'other'
  text: string
  start: number
  end: number
  ref?: ParsedRef
  /** For `field`: the field name, upper case. */
  field?: string
}

function unitsOf(tokens: Token[]): Unit[] {
  const out: Unit[] = []
  for (const token of tokens) {
    if (token.kind === 'space') continue
    if (token.kind === 'ref') {
      const ref = parseRef(token.text)
      out.push(ref ? { kind: 'ref', text: token.text, start: token.start, end: token.end, ref } : { kind: 'other', text: token.text, start: token.start, end: token.end })
      continue
    }
    if (token.kind === 'name' || token.kind === 'table') {
      const m = FIELD_REF.exec(token.text)
      const ref = m ? parseRef(m[1]) : null
      if (m && ref) {
        out.push({ kind: 'field', text: token.text, start: token.start, end: token.end, ref, field: m[2].toUpperCase() })
        continue
      }
    }
    out.push({ kind: token.kind === 'number' ? 'number' : 'other', text: token.text, start: token.start, end: token.end })
  }
  return out
}

function relativeRef(ref: ParsedRef, row: number, column: number, single: boolean): string {
  const part = (letter: string, index: number, absolute: boolean, origin: number) =>
    absolute ? `${letter}${index + 1}` : index === origin ? letter : `${letter}[${index - origin}]`
  const a = ref.absolute
  const first = (ref.wholeColumns ? '' : part('R', ref.startRow, a.startRow, row)) + (ref.wholeRows ? '' : part('C', ref.startColumn, a.startColumn, column))
  const last = (ref.wholeColumns ? '' : part('R', ref.endRow, a.endRow, row)) + (ref.wholeRows ? '' : part('C', ref.endColumn, a.endColumn, column))
  return `${ref.sheet !== undefined ? `${ref.sheet.toUpperCase()}!` : ''}${single ? first : `${first}:${last}`}`
}

const isSingle = (unit: Unit) => !unit.text.replace(SHEET_PREFIX, '').includes(':') && !!unit.ref && !unit.ref.wholeRows && !unit.ref.wholeColumns

/** The formula's shape relative to its cell: equal for two formulas that "do the same thing". */
function shapeKey(units: Unit[], row: number, column: number): string {
  return units.map((unit) => {
    if (unit.kind === 'ref') return relativeRef(unit.ref!, row, column, isSingle(unit))
    if (unit.kind === 'field') return `${relativeRef(unit.ref!, row, column, true)}.${unit.field}`
    if (unit.kind === 'number') return String(Number(unit.text))
    return unit.text.startsWith('"') || unit.text.startsWith('{') ? unit.text : unit.text.toUpperCase()
  }).join('\u0001')
}

// --------------------------------------------------------------- references

interface Coords { startRow: number; endRow: number; startColumn: number; endColumn: number }

/** Where a neighbour's reference points when its formula is moved to the edited cell. */
function moved(ref: ParsedRef, rowShift: number, columnShift: number): Coords {
  const a = ref.absolute
  return {
    startRow: a.startRow ? ref.startRow : ref.startRow + rowShift,
    endRow: a.endRow ? ref.endRow : ref.endRow + rowShift,
    startColumn: a.startColumn ? ref.startColumn : ref.startColumn + columnShift,
    endColumn: a.endColumn ? ref.endColumn : ref.endColumn + columnShift,
  }
}

const valid = (c: Coords) => c.startRow >= 0 && c.startColumn >= 0 && c.endRow <= MAX_ROW && c.endColumn <= MAX_COLUMN && c.startRow <= c.endRow && c.startColumn <= c.endColumn

/** A1 text for coordinates, with the given anchors and sheet prefix (as typed). */
function writeRef(prefix: string, c: Coords, anchors: ParsedRef['absolute'], single: boolean): string {
  const cell = (row: number, column: number, rowAbs: boolean, columnAbs: boolean) => `${columnAbs ? '$' : ''}${columnLabel(column)}${rowAbs ? '$' : ''}${row + 1}`
  const first = cell(c.startRow, c.startColumn, anchors.startRow, anchors.startColumn)
  return prefix + (single ? first : `${first}:${cell(c.endRow, c.endColumn, anchors.endRow, anchors.endColumn)}`)
}

const prefixOf = (text: string) => SHEET_PREFIX.exec(text)?.[1] ?? ''
const sameSheet = (a: ParsedRef, b: ParsedRef) => (a.sheet ?? '').toUpperCase() === (b.sheet ?? '').toUpperCase()
const sameAnchors = (a: ParsedRef['absolute'], b: ParsedRef['absolute']) =>
  a.startRow === b.startRow && a.endRow === b.endRow && a.startColumn === b.startColumn && a.endColumn === b.endColumn
const plain = (text: string) => text.replace(SHEET_PREFIX, '')

// ------------------------------------------------------------------- engine

const isEmpty = (cell: LintCell | null | undefined) => !cell || (!cell.formula && (cell.value === null || cell.value === ''))

/** Problems with the formula text, most important first. Never throws. */
export function lintFormula(text: string, context: LintContext, switches: LintRuleSwitches = {}): LintProblem[] {
  try {
    return run(text, context, switches)
  } catch {
    return []
  }
}

function run(text: string, ctx: LintContext, switches: LintRuleSwitches): LintProblem[] {
  if (!text.startsWith('=') || text.trim().length < 2) return []
  const on = (rule: LintRuleId) => switches[rule] !== false
  const problems: LintProblem[] = []
  const add = (rule: LintRuleId, start: number, end: number, message: string, fix?: LintFix) => {
    if (!on(rule)) return
    const s = Math.max(0, Math.min(start, text.length - 1))
    problems.push({ rule, severity: LINT_RULE_INFO[rule].severity, message, start: s, end: Math.max(s + 1, Math.min(end, text.length)), fix })
  }

  const tokens = tokenize(text)
  let minor = false
  const typing = ctx.caret !== undefined && ctx.caret >= text.length

  // ---- unclosed quotes, brackets, parentheses
  let openString = false
  for (const token of tokens) {
    if (token.kind === 'string' && !closedString(token.text)) {
      openString = true
      if (!typing) add('unclosed', token.start, token.end, 'This text has no closing quote (").', { label: 'Add "', text: `${text}"` })
    }
    if (token.kind === 'array' && !token.text.endsWith('}')) add('unclosed', token.start, token.start + 1, 'This array constant has no closing brace (}).')
  }
  const opens: Token[] = []
  let extra: Token | null = null
  for (const token of tokens) {
    if (token.kind === 'open') opens.push(token)
    else if (token.kind === 'close' && !opens.pop() && !extra) extra = token
  }
  if (extra) add('unclosed', extra.start, extra.end, 'This closing parenthesis has no opening one.', { label: 'Remove it', text: text.slice(0, extra.start) + text.slice(extra.end) })
  const missing = openString ? 0 : opens.length
  if (missing && !typing) {
    const first = opens[opens.length - 1]
    // Enter adds these, so other problems go first.
    minor = true
    add('unclosed', first.start, first.end, `${missing === 1 ? 'A closing parenthesis is' : `${missing} closing parentheses are`} missing (Enter adds ${missing === 1 ? 'it' : 'them'}).`, { label: `Add ${')'.repeat(missing)}`, text: text + ')'.repeat(missing) })
  }

  // ---- #REF!
  for (const token of tokens) {
    if (token.kind === 'error' && /#REF!$/i.test(token.text)) {
      add('ref-error', token.start, token.end, 'This reference no longer exists (#REF!): its cells were deleted.')
      break
    }
  }

  // What Univer commits: the same text with the missing parentheses added.
  const full = openString ? text : text + ')'.repeat(missing)
  let tree: Node | null = null
  try {
    tree = parseFormula(full)
  } catch {
    tree = null
  }

  if (tree) {
    unknownFunctions(tree, full, ctx, add)
    sumIncludesTotal(tree, full, ctx, add)
    approximateLookups(tree, full, ctx, add)
    emptyReferences(tree, full, ctx, add)
    unitMix(tree, full, ctx, add)
    doubleNegative(tree, full, ctx, add)
  }
  if (!openString) {
    const before = problems.length
    shapeRules(full, ctx, add)
    // The neighbour rules say it more precisely when they see the same thing.
    if (problems.length === before) forecastBreak(full, ctx, add)
  }

  const weight = (p: LintProblem) => (p.severity === 'warning' ? 0 : 2) + (minor && p.rule === 'unclosed' && p.message.includes('missing') ? 1 : 0)
  return problems.sort((a, b) => weight(a) - weight(b) || a.start - b.start)
}

type Add = (rule: LintRuleId, start: number, end: number, message: string, fix?: LintFix) => void

function closedString(text: string): boolean {
  if (text.length < 2) return false
  for (let i = 1; i < text.length; i++) {
    if (text[i] !== '"') continue
    if (text[i + 1] === '"') {
      i++
      continue
    }
    return i === text.length - 1
  }
  return false
}

// ------------------------------------------------------- unknown functions

/** Names a formula binds itself: LET variables and LAMBDA parameters. */
function localNames(tree: Node): Set<string> {
  const names = new Set<string>()
  walk(tree, (node) => {
    if (node.kind !== 'call') return
    const fn = fnName(node.name)
    if (fn === 'LET') {
      node.args.forEach((arg, i) => {
        if (i % 2 === 0 && i < node.args.length - 1 && arg?.kind === 'name') names.add(arg.text.toUpperCase())
      })
    } else if (fn === 'LAMBDA') {
      node.args.slice(0, -1).forEach((arg) => {
        if (arg?.kind === 'name') names.add(arg.text.toUpperCase())
      })
    }
  })
  return names
}

function unknownFunctions(tree: Node, full: string, ctx: LintContext, add: Add): void {
  const known = ctx.functions
  if (!known || !known.size) return
  const local = localNames(tree)
  walk(tree, (node) => {
    if (node.kind !== 'call') return
    const name = fnName(node.name)
    if (known.has(name) || ALWAYS_KNOWN.has(name) || local.has(name) || ctx.names?.has(name) || ctx.names?.has(node.name.toUpperCase())) return
    const suggestion = closest(name, known)
    add('unknown-function', node.start, node.nameEnd, `There is no function called ${node.name} in this app.${suggestion ? ` Did you mean ${suggestion}?` : ''}`,
      suggestion ? { label: `Use ${suggestion}`, text: full.slice(0, node.start) + suggestion + full.slice(node.nameEnd) } : undefined)
  })
}

/** The known name nearest to `name` (edit distance ≤ 2), when one is clearly nearest. */
function closest(name: string, known: ReadonlySet<string>): string | null {
  let best: string | null = null
  let bestDistance = 3
  let tie = false
  for (const candidate of known) {
    if (Math.abs(candidate.length - name.length) > bestDistance) continue
    const d = distance(name, candidate, bestDistance + 1)
    if (d < bestDistance) [best, bestDistance, tie] = [candidate, d, false]
    else if (d === bestDistance && best) tie = true
  }
  return best && !tie ? best : null
}

function distance(a: string, b: string, cap: number): number {
  let previous = Array.from({ length: b.length + 1 }, (_, i) => i)
  for (let i = 1; i <= a.length; i++) {
    const current = [i]
    let lowest = i
    for (let j = 1; j <= b.length; j++) {
      const value = Math.min(previous[j] + 1, current[j - 1] + 1, previous[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1))
      current.push(value)
      lowest = Math.min(lowest, value)
    }
    if (lowest >= cap) return cap
    previous = current
  }
  return previous[b.length]
}

// ------------------------------------------------------------ shape rules

interface Pattern {
  units: Unit[]
  row: number
  column: number
  /** Where the neighbours are: "above and below" or "to the left and right". */
  where: string
}

/** The formula most neighbours in one direction share (at least two of them, and a majority). */
function neighbourPattern(ctx: LintContext, direction: 'column' | 'row'): Pattern | null {
  const groups = new Map<string, Array<{ units: Unit[]; row: number; column: number; distance: number }>>()
  let formulas = 0
  for (let d = -REACH; d <= REACH; d++) {
    if (d === 0) continue
    const row = direction === 'column' ? ctx.row + d : ctx.row
    const column = direction === 'row' ? ctx.column + d : ctx.column
    if (row < 0 || column < 0) continue
    const formula = ctx.cell(row, column)?.formula
    if (!formula || !formula.startsWith('=')) continue
    formulas++
    const units = unitsOf(tokenize(formula))
    const key = shapeKey(units, row, column)
    const list = groups.get(key) ?? []
    list.push({ units, row, column, distance: Math.abs(d) })
    groups.set(key, list)
  }
  let best: Array<{ units: Unit[]; row: number; column: number; distance: number }> | null = null
  for (const list of groups.values()) if (!best || list.length > best.length) best = list
  if (!best || best.length < 2 || best.length * 2 <= formulas) return null
  const nearest = [...best].sort((a, b) => a.distance - b.distance)[0]
  return { units: nearest.units, row: nearest.row, column: nearest.column, where: direction === 'column' ? 'above and below' : 'to the left and right' }
}

type Diff =
  | { kind: 'anchor' | 'range'; unit: Unit; expected: string; shorter?: boolean; axis?: 'row' | 'column'; by?: number }
  | { kind: 'hardcoded'; unit: Unit; expected: string; neighbour: string }

/** How the edited formula differs from the pattern, or null when it differs in some other way too. */
function compare(own: Unit[], pattern: Pattern, ctx: LintContext): Diff[] | null {
  if (own.length !== pattern.units.length) return null
  const rowShift = ctx.row - pattern.row
  const columnShift = ctx.column - pattern.column
  const diffs: Diff[] = []
  for (let i = 0; i < own.length; i++) {
    const mine = own[i]
    const theirs = pattern.units[i]
    if (theirs.kind === 'ref' && mine.kind === 'number' && isSingle(theirs)) {
      const target = moved(theirs.ref!, rowShift, columnShift)
      if (!valid(target)) return null
      diffs.push({ kind: 'hardcoded', unit: mine, expected: writeRef(prefixOf(theirs.text), target, theirs.ref!.absolute, true), neighbour: theirs.text })
      continue
    }
    if (mine.kind !== theirs.kind) return null
    if (mine.kind === 'number') {
      if (Number(mine.text) !== Number(theirs.text)) return null
      continue
    }
    if (mine.kind === 'other') {
      const same = mine.text.startsWith('"') || mine.text.startsWith('{') ? mine.text === theirs.text : mine.text.toUpperCase() === theirs.text.toUpperCase()
      if (!same) return null
      continue
    }
    // References (and the cell part of field references).
    const a = mine.ref!
    const b = theirs.ref!
    if (!sameSheet(a, b) || a.wholeRows !== b.wholeRows || a.wholeColumns !== b.wholeColumns || isSingle(mine) !== isSingle(theirs)) return null
    if (mine.kind === 'field' && mine.field !== theirs.field) return null
    if (a.wholeRows || a.wholeColumns) {
      if (relativeRef(a, ctx.row, ctx.column, false) !== relativeRef(b, pattern.row, pattern.column, false)) return null
      continue
    }
    const want = moved(b, rowShift, columnShift)
    if (!valid(want)) return null
    const keys = ['startRow', 'endRow', 'startColumn', 'endColumn'] as const
    const off = keys.filter((key) => a[key] !== want[key])
    if (!off.length) {
      if (sameAnchors(a.absolute, b.absolute)) continue
      if (mine.kind === 'field') return null
      diffs.push({ kind: 'anchor', unit: mine, expected: writeRef(prefixOf(mine.text), want, b.absolute, isSingle(mine)) })
      continue
    }
    // One end of a range a row or two (a column or two) away from where the neighbours' ends are.
    if (mine.kind === 'field' || isSingle(mine) || off.length !== 1) return null
    const key = off[0]
    const axis = key.endsWith('Row') ? 'row' : 'column'
    const tall = a.endRow > a.startRow || want.endRow > want.startRow
    const wide = a.endColumn > a.startColumn || want.endColumn > want.startColumn
    if ((axis === 'row' && (!tall || wide)) || (axis === 'column' && (!wide || tall))) return null
    const delta = a[key] - want[key]
    if (Math.abs(delta) > RANGE_SLACK) return null
    const shorter = key.startsWith('end') ? delta < 0 : delta > 0
    diffs.push({ kind: 'range', unit: mine, expected: writeRef(prefixOf(mine.text), want, a.absolute, false), shorter, axis, by: Math.abs(delta) })
  }
  return diffs
}

function replaceUnits(full: string, edits: Array<{ unit: Unit; text: string }>): string {
  let out = full
  for (const { unit, text } of [...edits].sort((x, y) => y.unit.start - x.unit.start)) out = out.slice(0, unit.start) + text + out.slice(unit.end)
  return out
}

function shapeRules(full: string, ctx: LintContext, add: Add): void {
  const own = unitsOf(tokenize(full))
  if (!own.length) return
  const ownKey = shapeKey(own, ctx.row, ctx.column)
  for (const direction of ['column', 'row'] as const) {
    const pattern = neighbourPattern(ctx, direction)
    if (!pattern) continue
    if (shapeKey(pattern.units, pattern.row, pattern.column) === ownKey) return
    const diffs = compare(own, pattern, ctx)
    if (!diffs || !diffs.length) continue
    for (const kind of ['range', 'anchor', 'hardcoded'] as const) {
      const list = diffs.filter((diff) => diff.kind === kind)
      if (!list.length) continue
      const first = list[0]
      const fix = replaceUnits(full, list.map((diff) => ({ unit: diff.unit, text: diff.expected })))
      if (first.kind === 'range') {
        const amount = `${first.by === 1 ? 'one' : first.by} ${first.axis}${first.by === 1 ? '' : 's'}`
        add('range-short', first.unit.start, first.unit.end,
          `${plain(first.unit.text)} is ${amount} ${first.shorter ? 'shorter' : 'longer'} than the ranges in the formulas ${pattern.where}.`,
          { label: `${first.shorter ? 'Extend' : 'Shrink'} to ${plain(first.expected)}`, text: fix })
      } else if (first.kind === 'anchor') {
        add('mixed-anchor', first.unit.start, first.unit.end,
          `${plain(first.unit.text)} is anchored differently from the formulas ${pattern.where} (${plain(first.expected)}), so filling this formula would shift it.`,
          { label: `Anchor as ${plain(first.expected)}`, text: fix })
      } else {
        add('hardcoded-number', first.unit.start, first.unit.end,
          `${first.unit.text} is typed in where the formulas ${pattern.where} use a cell (${first.kind === 'hardcoded' ? plain(first.neighbour) : ''}).`,
          { label: `Use ${plain(first.expected)}`, text: fix })
      }
    }
    return
  }
}

// ------------------------------------------------------ forecast pattern

/** Least forecast formulas in the row (besides the edited cell) that must agree before the rule speaks. */
const FORECAST_MIN = 2

/** Only numbers, signs, operators and parentheses: `=1200`, `=-(5*12)`. */
const isConstant = (units: Unit[]) => units.some((u) => u.kind === 'number') && units.every((u) => u.kind === 'number' || (u.kind === 'other' && /^[-+*/^%&=()]$/.test(u.text)))

/**
 * `forecast-break`: in a timeline's forecast columns, most of the row's formulas do the same
 * thing (the same relative R1C1 shape, as filled right); the edited formula does not. A plain
 * number among them is called out as typed in. Fix: the row's formula moved to this column.
 */
function forecastBreak(full: string, ctx: LintContext, add: Add): void {
  const forecast = ctx.forecast
  if (!forecast || !forecast.columns.includes(ctx.column)) return
  const own = unitsOf(tokenize(full))
  if (!own.length) return
  const groups = new Map<string, Array<{ formula: string; units: Unit[]; column: number }>>()
  let considered = 0
  for (const column of forecast.columns) {
    if (column === ctx.column) continue
    const cell = ctx.cell(ctx.row, column)
    if (!cell) continue
    if (cell.formula && cell.formula.startsWith('=')) {
      const units = unitsOf(tokenize(cell.formula))
      const key = shapeKey(units, ctx.row, column)
      const list = groups.get(key) ?? []
      list.push({ formula: cell.formula, units, column })
      groups.set(key, list)
      considered++
    } else if (typeof cell.value === 'number') considered++
  }
  let bestKey = ''
  let best: Array<{ formula: string; units: Unit[]; column: number }> = []
  for (const [key, list] of groups) if (list.length > best.length) [bestKey, best] = [key, list]
  if (best.length < FORECAST_MIN || best.length * 2 <= considered) return
  if (shapeKey(own, ctx.row, ctx.column) === bestKey) return
  const nearest = [...best].sort((a, b) => Math.abs(a.column - ctx.column) - Math.abs(b.column - ctx.column))[0]
  const fix = translateColumns(nearest.formula, nearest.units, ctx.column - nearest.column)
  const share = `${best.length} of the ${considered} other forecast periods`
  const of = forecast.source ?? `timeline ${forecast.timeline}`
  const message = isConstant(own)
    ? `A typed number among the forecast formulas of ${of}: ${share} in this row calculate it (${plain(nearest.formula)}).`
    : `This formula breaks the forecast pattern of ${of}: ${share} in this row use the same formula filled right (${plain(nearest.formula)}).`
  add('forecast-break', 1, full.length, message, fix ? { label: `Use ${fix}`, text: fix } : undefined)
}

/** A formula as if filled `shift` columns to the right (left when negative); null when a reference falls off the sheet. */
function translateColumns(formula: string, units: Unit[], shift: number): string | null {
  const edits: Array<{ unit: Unit; text: string }> = []
  for (const unit of units) {
    if (unit.kind !== 'ref' && unit.kind !== 'field') continue
    const target = moved(unit.ref!, 0, shift)
    if (!valid(target)) return null
    const single = unit.kind === 'field' || isSingle(unit)
    const refText = unit.kind === 'field' ? FIELD_REF.exec(unit.text)![1] : unit.text
    const written = writeRef(prefixOf(refText), target, unit.ref!.absolute, single)
    edits.push({ unit, text: unit.kind === 'field' ? `${written}${unit.text.slice(refText.length)}` : written })
  }
  return replaceUnits(formula, edits)
}

// ------------------------------------------------- sums that count twice

const isSum = (name: string) => name === 'SUM' || name === 'SUBTOTAL'

function readerFor(ref: ParsedRef, ctx: LintContext): ((row: number, column: number) => LintCell | null | undefined) | null {
  if (ref.sheet === undefined || (ctx.sheet !== undefined && ref.sheet.toUpperCase() === ctx.sheet.toUpperCase())) return (r, c) => ctx.cell(r, c)
  return ctx.cellOn ? (r, c) => ctx.cellOn!(ref.sheet!, r, c) : null
}

const localRef = (ref: ParsedRef, ctx: LintContext) => ref.sheet === undefined || (ctx.sheet !== undefined && ref.sheet.toUpperCase() === ctx.sheet.toUpperCase())

/** Does this formula sum a range in `column` (vertical) or `row` (horizontal) with SUM/SUBTOTAL? */
function sumsAlong(formula: string, vertical: boolean, line: number): 'SUM' | 'SUBTOTAL' | null {
  if (!/(?:SUM|SUBTOTAL)\s*\(/i.test(formula)) return null
  let tree: Node
  try {
    tree = parseFormula(formula)
  } catch {
    return null
  }
  let found: 'SUM' | 'SUBTOTAL' | null = null
  walk(tree, (node) => {
    if (found || node.kind !== 'call') return
    const name = fnName(node.name)
    if (!isSum(name)) return
    for (const arg of node.args) {
      if (arg?.kind !== 'ref') continue
      const ref = parseRef(arg.text)
      if (!ref || ref.sheet !== undefined) continue
      if (vertical ? ref.startColumn === line && ref.endColumn === line && ref.endRow > ref.startRow : ref.startRow === line && ref.endRow === line && ref.endColumn > ref.startColumn) {
        found = name as 'SUM' | 'SUBTOTAL'
        return
      }
    }
  })
  return found
}

function sumIncludesTotal(tree: Node, full: string, ctx: LintContext, add: Add): void {
  let reported = false
  walk(tree, (node) => {
    if (reported || node.kind !== 'call') return
    const outer = fnName(node.name)
    if (!isSum(outer)) return
    node.args.forEach((arg, index) => {
      if (reported || !arg || arg.kind !== 'ref' || (outer === 'SUBTOTAL' && index === 0)) return
      const ref = parseRef(arg.text)
      if (!ref || ref.wholeRows || ref.wholeColumns || !localRef(ref, ctx)) return
      const prefix = prefixOf(arg.text)
      const vertical = ref.startColumn === ref.endColumn
      const horizontal = ref.startRow === ref.endRow
      const write = (c: Coords) => writeRef(prefix, c, ref.absolute, c.startRow === c.endRow && c.startColumn === c.endColumn)
      // The cell itself: a circular reference.
      if (ctx.row >= ref.startRow && ctx.row <= ref.endRow && ctx.column >= ref.startColumn && ctx.column <= ref.endColumn) {
        let fix: LintFix | undefined
        const shrunk = vertical && ctx.row === ref.endRow && ref.endRow > ref.startRow ? { ...ref, endRow: ref.endRow - 1 }
          : vertical && ctx.row === ref.startRow && ref.endRow > ref.startRow ? { ...ref, startRow: ref.startRow + 1 }
            : horizontal && ctx.column === ref.endColumn && ref.endColumn > ref.startColumn ? { ...ref, endColumn: ref.endColumn - 1 }
              : horizontal && ctx.column === ref.startColumn && ref.endColumn > ref.startColumn ? { ...ref, startColumn: ref.startColumn + 1 } : null
        if (shrunk) fix = { label: `Shrink to ${plain(write(shrunk))}`, text: full.slice(0, arg.start) + write(shrunk) + full.slice(arg.end) }
        add('sum-includes-total', arg.start, arg.end, `${plain(arg.text)} includes this cell, so the formula refers to itself (a circular reference).`, fix)
        reported = true
        return
      }
      // A subtotal inside the range: counted twice.
      if (!vertical && !horizontal) return
      const length = vertical ? ref.endRow - ref.startRow + 1 : ref.endColumn - ref.startColumn + 1
      if (length < 2 || length > SCAN_LIMIT) return
      const totals: number[] = []
      for (let i = 0; i < length; i++) {
        const r = vertical ? ref.startRow + i : ref.startRow
        const c = vertical ? ref.startColumn : ref.startColumn + i
        const formula = ctx.cell(r, c)?.formula
        if (!formula) continue
        const inner = sumsAlong(formula, vertical, vertical ? ref.startColumn : ref.startRow)
        // SUBTOTAL leaves out other SUBTOTALs on its own, as Excel does.
        if (inner && !(outer === 'SUBTOTAL' && inner === 'SUBTOTAL')) totals.push(vertical ? r : c)
      }
      if (!totals.length) return
      const first = vertical ? ref.startRow : ref.startColumn
      const last = vertical ? ref.endRow : ref.endColumn
      const pieces: Coords[] = []
      let from = first
      for (const at of [...totals, last + 1]) {
        if (at > from) pieces.push(vertical ? { startRow: from, endRow: at - 1, startColumn: ref.startColumn, endColumn: ref.endColumn } : { startRow: ref.startRow, endRow: ref.endRow, startColumn: from, endColumn: at - 1 })
        from = at + 1
      }
      const where = totals.map((at) => (vertical ? `${columnLabel(ref.startColumn)}${at + 1}` : `${columnLabel(at)}${ref.startRow + 1}`))
      const replacement = pieces.map(write).join(',')
      const fix = pieces.length ? { label: pieces.length === 1 ? `Shrink to ${plain(replacement)}` : `Leave out ${where.join(', ')}`, text: full.slice(0, arg.start) + replacement + full.slice(arg.end) } : undefined
      add('sum-includes-total', arg.start, arg.end,
        `${plain(arg.text)} includes ${where.length === 1 ? `${where[0]}, which is itself a sum` : `${where.join(', ')}, which are themselves sums`}, so ${where.length === 1 ? 'it is' : 'they are'} counted twice.`, fix)
      reported = true
    })
  })
}

// ------------------------------------------------------- approximate lookups

type Ranked = { type: number; value: number | string }
const rank = (value: LintScalar): Ranked | null => {
  if (value === null || value === '') return null
  if (typeof value === 'number') return { type: 0, value }
  if (typeof value === 'boolean') return { type: 2, value: value ? 1 : 0 }
  return { type: 1, value: value.toLowerCase() }
}
const before = (a: Ranked, b: Ranked) => a.type < b.type || (a.type === b.type && a.value < b.value)

/** Whether a row or column of cells is sorted ascending (blanks skipped), up to SCAN_LIMIT cells. Null: nothing to judge. */
function sortedAscending(read: (i: number) => LintCell | null | undefined, count: number): boolean | null {
  let previous: Ranked | null = null
  let seen = 0
  for (let i = 0; i < Math.min(count, SCAN_LIMIT); i++) {
    const cell = read(i)
    if (cell === undefined) return null
    const current = rank(cell?.value ?? null)
    if (!current) continue
    seen++
    if (previous && before(current, previous)) return false
    previous = current
  }
  return seen >= 2 ? true : null
}

function approximateLookups(tree: Node, full: string, ctx: LintContext, add: Add): void {
  const rows = ctx.rowCount ?? MAX_ROW + 1
  const columns = ctx.columnCount ?? MAX_COLUMN + 1
  walk(tree, (node) => {
    if (node.kind !== 'call') return
    const name = fnName(node.name)
    const isMatch = name === 'MATCH'
    if (name !== 'VLOOKUP' && name !== 'HLOOKUP' && !isMatch) return
    const modeIndex = isMatch ? 2 : 3
    const minimum = isMatch ? 2 : 3
    if (node.args.length < minimum || node.args.some((arg, i) => i < minimum && !arg)) return
    const mode = node.args[modeIndex]
    let approximate = node.args.length === minimum
    if (!approximate && mode) {
      if (mode.kind === 'boolean') approximate = mode.text.toUpperCase() === 'TRUE'
      else if (mode.kind === 'number') approximate = isMatch ? Number(mode.text) === 1 : Number(mode.text) !== 0
      else return
    }
    if (!approximate) return
    const table = node.args[1]!
    if (table.kind !== 'ref') return
    const ref = parseRef(table.text)
    if (!ref) return
    const read = readerFor(ref, ctx)
    if (!read) return
    let sorted: boolean | null
    let where: string
    const lastRow = Math.min(ref.endRow, rows - 1)
    const lastColumn = Math.min(ref.endColumn, columns - 1)
    if (name === 'VLOOKUP' || (isMatch && ref.startColumn === ref.endColumn)) {
      sorted = sortedAscending((i) => read(ref.startRow + i, ref.startColumn), lastRow - ref.startRow + 1)
      where = name === 'VLOOKUP' ? `the first column of ${plain(table.text)}` : plain(table.text)
    } else if (name === 'HLOOKUP' || (isMatch && ref.startRow === ref.endRow)) {
      sorted = sortedAscending((i) => read(ref.startRow, ref.startColumn + i), lastColumn - ref.startColumn + 1)
      where = name === 'HLOOKUP' ? `the first row of ${plain(table.text)}` : plain(table.text)
    } else return
    if (sorted !== false) return
    const exact = isMatch ? '0' : 'FALSE'
    const text = mode
      ? full.slice(0, mode.start) + exact + full.slice(mode.end)
      : full.slice(0, node.end - 1) + `,${exact}` + full.slice(node.end - 1)
    add('approx-lookup', node.start, node.nameEnd,
      `${node.name.toUpperCase()} without ${exact} finds the nearest match, but ${where} is not sorted ascending, so the result may be wrong.`,
      { label: `Exact match (${exact})`, text })
  })
}

// ---------------------------------------------------------- empty cells

function emptyReferences(tree: Node, full: string, ctx: LintContext, add: Add): void {
  // Formulas that test for blanks expect them.
  if (/""|ISBLANK|COUNTBLANK/i.test(full)) return
  const found: Array<{ node: Node; label: string }> = []
  walk(tree, (node, parents) => {
    if (node.kind !== 'ref') return
    const parent = parents[parents.length - 1]
    if (parent?.kind === 'binary' && parent.op === ':') return
    if (parent?.kind === 'call' && EMPTY_OK.test(fnName(parent.name))) return
    if (plain(node.text).includes(':')) return
    const ref = parseRef(node.text)
    if (!ref || ref.wholeRows || ref.wholeColumns) return
    if (localRef(ref, ctx) && ref.startRow === ctx.row && ref.startColumn === ctx.column) return
    const read = readerFor(ref, ctx)
    if (!read) return
    const cell = read(ref.startRow, ref.startColumn)
    if (cell === undefined || !isEmpty(cell)) return
    found.push({ node, label: plain(node.text).replace(/\$/g, '') })
  })
  if (!found.length) return
  const first = found[0]
  const others = found.length - 1
  add('empty-ref', first.node.start, first.node.end, `${first.label} is empty${others ? ` (and ${others} more cell${others > 1 ? 's' : ''} this formula reads)` : ''}.`)
}

// ----------------------------------------------- units and signs (finance)

/** Reader of the sheet a reference points at, as `light.ts` wants it. */
const lightReader = (ref: ParsedRef, ctx: LintContext) => {
  const read = readerFor(ref, ctx)
  return read ? (r: number, c: number) => read(r, c) ?? null : null
}

/** The operands of a formula that only adds and subtracts (SUM included); null when it does more. */
type RefNode = { kind: string; text: string; start: number; end: number }

function additiveRefs(node: Node): RefNode[] | null {
  const out: RefNode[] = []
  const visit = (n: Node): boolean => {
    switch (n.kind) {
      case 'ref': out.push(n); return true
      case 'number': return true
      case 'paren': return visit(n.inner)
      case 'unary': return (n.op === '-' || n.op === '+') && visit(n.operand)
      case 'binary': return (n.op === '+' || n.op === '-') && visit(n.left) && visit(n.right)
      case 'call': return fnName(n.name) === 'SUM' && n.args.every((a) => !a || visit(a))
      default: return false
    }
  }
  return visit(node) && out.length ? out : null
}

/**
 * `unit-mix`: a formula that only adds/subtracts cells whose rows state different units
 * (their label, their block's heading or the sheet's title: "($000)", "$m"). Any * or /
 * counts as a conversion.
 */
function unitMix(tree: Node, full: string, ctx: LintContext, add: Add): void {
  const refs = additiveRefs(tree)
  if (!refs || refs.length < 2) return
  const seen: Array<{ node: RefNode; scale: number; text: string }> = []
  for (const node of refs.slice(0, 20)) {
    const ref = parseRef(node.text)
    const read = ref ? lightReader(ref, ctx) : null
    if (!ref || !read || ref.wholeRows || ref.wholeColumns) continue
    const stated = scaleAt(read, ref.startRow)
    if (!stated) continue
    const other = seen.find((s) => s.scale !== stated.scale)
    if (other) {
      add('unit-mix', node.start, node.end,
        `${plain(node.text)} is in ${scaleName(stated.scale as 1)} ("${stated.text}") but ${plain(other.node.text)} is in ${scaleName(other.scale as 1)} ("${other.text}"): convert one before adding.`)
      return
    }
    seen.push({ node, scale: stated.scale, text: stated.text })
  }
}

/** `double-negative`: a profit line subtracting a cost line (label) whose cells are negative. Fix: + instead. */
function doubleNegative(tree: Node, full: string, ctx: LintContext, add: Add): void {
  const own = rowLabel((r, c) => ctx.cell(r, c), ctx.row)
  if (!own || !isProfitLabel(own)) return
  let done = false
  walk(tree, (node) => {
    if (done || node.kind !== 'binary' || node.op !== '-') return
    let right: Node = node.right
    while (right.kind === 'paren') right = right.inner
    if (right.kind === 'call' && fnName(right.name) === 'SUM' && right.args.length === 1 && right.args[0]?.kind === 'ref') right = right.args[0]
    if (right.kind !== 'ref') return
    const ref = parseRef(right.text)
    const read = ref ? lightReader(ref, ctx) : null
    if (!ref || !read || ref.wholeRows || ref.wholeColumns || ref.endRow - ref.startRow > 50 || ref.endColumn - ref.startColumn > 50) return
    const label = rowLabel(read, ref.startRow)
    if (!label || !isExpenseLabel(label)) return
    const values: number[] = []
    for (let r = ref.startRow; r <= ref.endRow; r++) {
      for (let c = ref.startColumn; c <= ref.endColumn; c++) {
        const v = read(r, c)?.value
        if (typeof v === 'number' && v !== 0) values.push(v)
      }
    }
    if (!values.length || values.some((v) => v > 0)) return
    const minus = full.lastIndexOf('-', node.right.start)
    if (minus < 0) return
    done = true
    add('double-negative', minus, minus + 1,
      `${plain(right.text)} ("${label}") is already negative, so subtracting it adds the cost back.`,
      { label: 'Use + instead', text: `${full.slice(0, minus)}+${full.slice(minus + 1)}` })
  })
}

// ------------------------------------------------------------------ helpers

/** "Sheet1!B2"-style text for the position of the edited cell (messages, tests). */
export function cellLabel(row: number, column: number, sheet?: string): string {
  return `${sheet ? `${quoteSheet(sheet)}!` : ''}${columnLabel(column)}${row + 1}`
}
