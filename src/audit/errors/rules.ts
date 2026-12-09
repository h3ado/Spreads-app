/**
 * The error-checking rules, as pure functions over a read-only view of a sheet.
 *
 * Eight are Excel's background checks (File > Options > Formulas > Error
 * checking rules); the ninth, hard-coded numbers in formulas, is a check for
 * financial models that Excel does not have. Each is switched on or off on its
 * own, and a cell reports the first rule it breaks, in the order below.
 *
 * These rules look at the formula text of the cell in view (through
 * formula/parse.ts) because they are about how a formula is written; they do
 * not need, and do not use, the reference graph.
 */
import { childrenOf, type Node, type ParsedRef, parseFormula, parseRef, tokenize, toRelativeForm } from '../formula/parse'
import type { RuleId } from '../store'

export type Scalar = string | number | boolean | null

export interface CellInfo {
  /** Calculated or typed value; null when empty. */
  value: Scalar
  /** Formula text with its `=`, or null for a constant. */
  formula: string | null
  /** The value is text: a text cell, or a number typed after an apostrophe. */
  text: boolean
}

export interface TableArea {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
  /** The first row holds the column titles. */
  header: boolean
}

export interface RuleSheet {
  rowCount: number
  columnCount: number
  cell(row: number, column: number): CellInfo | null
  /** A cell on another sheet, by sheet name; undefined when there is no such sheet. */
  cellOn?(sheet: string, row: number, column: number): CellInfo | null | undefined
  /**
   * Protection on this sheet, if any: with `ranges`, the cells in them are the locked ones;
   * with `whole`, every cell is. Null when nothing is protected (the rule then never fires).
   */
  protection: { whole: boolean; ranges: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> } | null
  tables: TableArea[]
}

export interface Issue {
  rule: RuleId
  row: number
  column: number
  /** One line, as the dialog shows it. */
  title: string
  /** What is wrong and what to do about it. */
  detail: string
}

export const RULE_LABELS: Record<RuleId, string> = {
  errorValue: 'Cells containing formulas that result in an error',
  inconsistentColumn: 'Inconsistent calculated column formula in tables',
  twoDigitYear: 'Cells containing years represented as 2 digits',
  numberAsText: 'Numbers formatted as text or preceded by an apostrophe',
  inconsistentFormula: 'Formulas inconsistent with other formulas in the region',
  omittedCells: 'Formulas which omit cells in a region',
  unlockedFormula: 'Unlocked cells containing formulas',
  emptyReference: 'Formulas referring to empty cells',
  hardCoded: 'Model check: hard-coded numbers inside formulas',
}

/** Order in which a cell is tested; it reports the first rule it breaks. */
export const RULE_ORDER: RuleId[] = ['errorValue', 'inconsistentColumn', 'twoDigitYear', 'numberAsText', 'inconsistentFormula', 'omittedCells', 'unlockedFormula', 'emptyReference', 'hardCoded']

const ERROR_TEXT: Record<string, string> = {
  '#DIV/0!': 'The formula or function used is dividing by zero or by empty cells.',
  '#N/A': 'A value is not available to the formula or function.',
  '#NAME?': 'The formula contains text that is not recognised: a misspelt function or a name that does not exist.',
  '#NULL!': 'The formula uses an intersection of two ranges that do not intersect.',
  '#NUM!': 'A number used in the formula is not valid for it.',
  '#REF!': 'A cell the formula refers to no longer exists.',
  '#VALUE!': 'A value used in the formula is of the wrong data type.',
  '#SPILL!': 'The formula cannot spill its results because cells in the way are not empty.',
  '#CALC!': 'The formula ran into a calculation the engine cannot carry out, such as an empty array.',
}

const ERRORS = new Set([...Object.keys(ERROR_TEXT), '#GETTING_DATA', '#CYCLE!', '#CONNECT!', '#BLOCKED!', '#FIELD!', '#UNKNOWN!', '#ERROR!'])
const isError = (value: Scalar): value is string => typeof value === 'string' && value.startsWith('#') && ERRORS.has(value.toUpperCase())
const isNumeric = (info: CellInfo | null | undefined): boolean => !!info && typeof info.value === 'number' && !info.text
const isBlank = (info: CellInfo | null | undefined): boolean => !info || ((info.value === null || info.value === '') && !info.formula)

const NUMBER_TEXT = /^\s*[-+]?[$€£¥]?\s*(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d+)?(?:[eE][-+]?\d+)?\s*%?\s*$/
/** Text that Excel would have read as a number had it not been stored as text. */
export function looksNumeric(text: string): boolean {
  return /\d/.test(text) && NUMBER_TEXT.test(text)
}

const MONTH = '(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)'
const TWO_DIGIT_YEAR = [
  // 3/14/98, 14-03-98, 14.03.98
  /^\s*\d{1,2}([/\-.])\d{1,2}\1\d{2}\s*$/,
  // 14-Mar-98, 14 March 98, Mar-98
  new RegExp(String.raw`^\s*(?:\d{1,2}[\s\-/])?${MONTH}[\s\-/,]+'?\d{2}\s*$`, 'i'),
  // March 14, 98 and Mar 14 '98
  new RegExp(String.raw`^\s*${MONTH}\.?\s+\d{1,2},?\s+'?\d{2}\s*$`, 'i'),
]
/** A date written as text with only two digits for the year. */
export function hasTwoDigitYear(text: string): boolean {
  return TWO_DIGIT_YEAR.some((pattern) => pattern.test(text))
}

/** Numbers that are conventions rather than assumptions: nothing, one, a percentage base, months and days in a year. */
export const PLAIN_NUMBERS: ReadonlySet<number> = new Set([0, 1, -1, 100, 12, 365])

/**
 * Arguments that are by convention written as a literal: digits to round to, a position in a
 * range, a mode switch. Positions are zero-based; `true` means every argument, a negative number
 * `-n` means "argument n and all after it".
 */
const LITERAL_ARGUMENTS: Record<string, number[] | true> = {
  ROUND: [1], ROUNDUP: [1], ROUNDDOWN: [1], TRUNC: [1], FIXED: [1], MROUND: [1], CEILING: [1], FLOOR: [1], 'CEILING.MATH': [1, 2], 'FLOOR.MATH': [1, 2],
  'CEILING.PRECISE': [1], 'FLOOR.PRECISE': [1], 'ISO.CEILING': [1], DOLLAR: [1], TEXT: [1],
  INDEX: [1, 2, 3], VLOOKUP: [2, 3], HLOOKUP: [2, 3], MATCH: [2], XLOOKUP: [4, 5], XMATCH: [2, 3], OFFSET: [1, 2, 3, 4], CHOOSE: [0],
  CHOOSECOLS: [-1], CHOOSEROWS: [-1], TAKE: [1, 2], DROP: [1, 2], SEQUENCE: true, ADDRESS: true, INDIRECT: [1],
  LEFT: [1], RIGHT: [1], MID: [1, 2], REPT: [1], REPLACE: [1, 2], FIND: [2], SEARCH: [2], SUBSTITUTE: [3], TEXTJOIN: [1],
  DATE: true, TIME: true, EDATE: [1], EOMONTH: [1], WEEKDAY: [1], WEEKNUM: [1], YEARFRAC: [2], DAYS360: [2], WORKDAY: [1], DATEDIF: [2],
  LARGE: [1], SMALL: [1], RANK: [2], 'RANK.EQ': [2], 'RANK.AVG': [2], PERCENTILE: [1], 'PERCENTILE.INC': [1], 'PERCENTILE.EXC': [1],
  QUARTILE: [1], 'QUARTILE.INC': [1], 'QUARTILE.EXC': [1], MOD: [1], POWER: [1], LOG: [1], SUBTOTAL: [0], AGGREGATE: [0, 1],
  PMT: [3, 4], PV: [3, 4], FV: [3, 4], NPER: [3, 4], RATE: [3, 4, 5], IPMT: [4, 5], PPMT: [4, 5], SORT: [1, 2, 3], SORTBY: [-2], UNIQUE: [1, 2],
  FILTER: [], RANDBETWEEN: true, RANDARRAY: true, ROW: true, COLUMN: true, IFERROR: [], N: [], MAKEARRAY: [0, 1], EXPAND: [1, 2], WRAPROWS: [1], WRAPCOLS: [1],
  TOCOL: [1, 2], TOROW: [1, 2], NETWORKDAYS: [], CONVERT: [], BASE: [1, 2], DECIMAL: [1], CHAR: true, UNICHAR: true,
}

function literalArgument(name: string, index: number): boolean {
  const rule = LITERAL_ARGUMENTS[name.toUpperCase()]
  if (rule === true) return true
  if (!rule) return false
  return rule.some((position) => (position < 0 ? index >= -position : position === index))
}

/**
 * Numeric literals in a formula that look like assumptions typed into it. Empty for text that does not parse.
 * `plain` is the allow-list of numbers that never count (the finance model check lets the user set it).
 */
export function hardCodedNumbers(formula: string, plain: ReadonlySet<number> = PLAIN_NUMBERS): number[] {
  let root: Node
  try {
    root = parseFormula(formula)
  } catch {
    return []
  }
  const found: number[] = []
  const visit = (node: Node, exempt: boolean, sign: number) => {
    if (node.kind === 'number') {
      const value = sign * Number(node.text)
      if (!exempt && !plain.has(value)) found.push(value)
      return
    }
    if (node.kind === 'array') {
      if (exempt) return
      // Every number in an array constant; text inside it is skipped by the tokenizer.
      for (const token of tokenize(node.text.slice(1, -1))) {
        if (token.kind === 'number' && !plain.has(Number(token.text))) found.push(Number(token.text))
      }
      return
    }
    if (node.kind === 'unary') {
      visit(node.operand, exempt, node.op === '-' ? -sign : sign)
      return
    }
    if (node.kind === 'call') {
      node.args.forEach((arg, index) => {
        if (arg) visit(arg, literalArgument(node.name, index), 1)
      })
      return
    }
    // An operator or parentheses pass the exemption on: ROUND(x, 2+1) is still digits.
    for (const child of childrenOf(node)) visit(child, exempt, 1)
  }
  visit(root, false, 1)
  return found
}

interface FoundRef {
  ref: ParsedRef
  /** The function the reference is a direct argument of, if any. */
  inFunction: string | null
}

function referencesOf(formula: string): FoundRef[] {
  let root: Node
  try {
    root = parseFormula(formula)
  } catch {
    return []
  }
  const out: FoundRef[] = []
  const visit = (node: Node, inFunction: string | null) => {
    if (node.kind === 'ref') {
      const ref = parseRef(node.text)
      if (ref) out.push({ ref, inFunction })
      return
    }
    for (const child of childrenOf(node)) visit(child, node.kind === 'call' ? node.name.toUpperCase() : node.kind === 'paren' ? inFunction : null)
  }
  visit(root, null)
  return out
}

/** Cells scanned at most when deciding whether a referenced range is empty. */
const EMPTY_SCAN_LIMIT = 2000

export interface Checker {
  /** The first rule a cell breaks, or null. */
  check(row: number, column: number): Issue | null
  /** Every rule a cell breaks. */
  checkAll(row: number, column: number): Issue[]
}

export interface CheckerOptions {
  /** Numbers the hard-coded rule lets through; default PLAIN_NUMBERS. */
  plainNumbers?: ReadonlySet<number>
  /**
   * Inconsistent formulas judged by runs (the finance model check): a formula that follows the
   * pattern of its row is not flagged for differing from the rows above and below, and the other
   * way round. In a model laid out as line items by period, neighbouring line items differ by design.
   */
  runAware?: boolean
}

/** A checker for one sheet. It remembers intermediate results, so make a new one after the sheet changes. */
export function createChecker(sheet: RuleSheet, enabled: Record<RuleId, boolean>, options: CheckerOptions = {}): Checker {
  const relative = new Map<string, string | null>()
  const relativeOf = (row: number, column: number): string | null => {
    if (row < 0 || column < 0 || row >= sheet.rowCount || column >= sheet.columnCount) return null
    const key = `${row},${column}`
    let form = relative.get(key)
    if (form === undefined) {
      const formula = sheet.cell(row, column)?.formula
      form = formula ? toRelativeForm(formula, row, column) : null
      relative.set(key, form)
    }
    return form
  }

  /** Per table column: the relative form most data cells share, when there is one. */
  const columnFormulas = new Map<string, string | null>()
  const columnFormula = (table: TableArea, column: number): string | null => {
    const key = `${table.startRow},${table.startColumn},${column}`
    if (columnFormulas.has(key)) return columnFormulas.get(key)!
    const counts = new Map<string, number>()
    const first = table.startRow + (table.header ? 1 : 0)
    let filled = 0
    for (let row = first; row <= table.endRow; row++) {
      if (isBlank(sheet.cell(row, column))) continue
      filled++
      const form = relativeOf(row, column)
      if (form) counts.set(form, (counts.get(form) ?? 0) + 1)
    }
    let best: string | null = null
    let bestCount = 0
    for (const [form, count] of counts) {
      if (count > bestCount) [best, bestCount] = [form, count]
    }
    // A calculated column: at least two cells carry the same formula and they are the majority.
    const result = bestCount >= 2 && bestCount * 2 > filled ? best : null
    columnFormulas.set(key, result)
    return result
  }

  const rules: Record<RuleId, (row: number, column: number, info: CellInfo) => Omit<Issue, 'rule' | 'row' | 'column'> | null> = {
    errorValue(_row, _column, info) {
      if (!isError(info.value)) return null
      const code = info.value.toUpperCase()
      const name = code === '#DIV/0!' ? 'Divide by Zero Error' : code === '#N/A' ? 'Value Not Available Error' : code === '#NAME?' ? 'Invalid Name Error'
        : code === '#REF!' ? 'Invalid Cell Reference Error' : code === '#VALUE!' ? 'Error in Value' : code === '#NUM!' ? 'Number Error' : code === '#NULL!' ? 'Null Error'
          : code === '#SPILL!' ? 'Spill Error' : `${code} Error`
      return { title: name, detail: ERROR_TEXT[code] ?? 'The formula results in an error.' }
    },

    inconsistentColumn(row, column, info) {
      const table = sheet.tables.find((t) => row >= t.startRow + (t.header ? 1 : 0) && row <= t.endRow && column >= t.startColumn && column <= t.endColumn)
      if (!table || isBlank(info)) return null
      const expected = columnFormula(table, column)
      if (!expected || relativeOf(row, column) === expected) return null
      return {
        title: 'Inconsistent Calculated Column Formula',
        detail: info.formula
          ? 'The formula in this cell differs from the formula the rest of this table column uses.'
          : 'This cell holds a value, but the rest of this table column is calculated by a formula.',
      }
    },

    twoDigitYear(_row, _column, info) {
      if (info.formula || !info.text || typeof info.value !== 'string' || !hasTwoDigitYear(info.value)) return null
      return { title: 'Text Date with 2-Digit Year', detail: 'This cell contains a date written as text with only two digits for the year, which can be read as the wrong century.' }
    },

    numberAsText(_row, _column, info) {
      if (info.formula || !info.text || typeof info.value !== 'string' || !looksNumeric(info.value)) return null
      return { title: 'Number Stored as Text', detail: 'The number in this cell is stored as text or preceded by an apostrophe, so formulas may not count it.' }
    },

    inconsistentFormula(row, column, info) {
      if (!info.formula) return null
      const own = relativeOf(row, column)
      // Excel's rule: the two neighbours on either side agree with each other and this cell differs from them.
      const differs = (a: string | null, b: string | null) => a !== null && a === b && a !== own
      const left = relativeOf(row, column - 1)
      const right = relativeOf(row, column + 1)
      const above = relativeOf(row - 1, column)
      const below = relativeOf(row + 1, column)
      const inRow = left === own || right === own
      const inColumn = above === own || below === own
      const horizontal = differs(left, right) && !(options.runAware && inColumn)
      const vertical = differs(above, below) && !(options.runAware && inRow)
      if (!horizontal && !vertical) return null
      return {
        title: 'Inconsistent Formula',
        detail: `The formula in this cell differs from the formulas ${horizontal ? 'to its left and right' : 'above and below it'}, which follow one pattern.`,
      }
    },

    omittedCells(row, column, info) {
      if (!info.formula) return null
      const refs = referencesOf(info.formula)
      const mentioned = (r: number, c: number) => refs.some(({ ref }) => ref.sheet === undefined && r >= ref.startRow && r <= ref.endRow && c >= ref.startColumn && c <= ref.endColumn)
      const numberAt = (r: number, c: number) =>
        r >= 0 && c >= 0 && r < sheet.rowCount && c < sheet.columnCount && !(r === row && c === column) && !mentioned(r, c) && isNumeric(sheet.cell(r, c))
      for (const { ref, inFunction } of refs) {
        if (!inFunction || ref.sheet !== undefined || ref.wholeRows || ref.wholeColumns) continue
        const tall = ref.endRow > ref.startRow
        const wide = ref.endColumn > ref.startColumn
        // A range of numbers with more numbers right next to it, along the direction it runs.
        const omitted = (tall && !wide && (numberAt(ref.startRow - 1, ref.startColumn) || numberAt(ref.endRow + 1, ref.startColumn)))
          || (wide && !tall && (numberAt(ref.startRow, ref.startColumn - 1) || numberAt(ref.startRow, ref.endColumn + 1)))
        if (!omitted) continue
        // Only when the range itself is numbers: a label next to a column of text is not an omission.
        if (!isNumeric(sheet.cell(ref.startRow, ref.startColumn)) && !isNumeric(sheet.cell(ref.endRow, ref.endColumn))) continue
        return { title: 'Formula Omits Adjacent Cells', detail: 'The formula in this cell refers to a range that has additional numbers adjacent to it.' }
      }
      return null
    },

    unlockedFormula(row, column, info) {
      const protection = sheet.protection
      if (!info.formula || !protection || protection.whole) return null
      const locked = protection.ranges.some((range) => row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn)
      if (locked) return null
      return { title: 'Unprotected Formula', detail: 'This cell contains a formula and is not locked, although other cells on this sheet are protected against accidental changes.' }
    },

    emptyReference(_row, _column, info) {
      if (!info.formula) return null
      for (const { ref } of referencesOf(info.formula)) {
        if (ref.wholeRows || ref.wholeColumns) continue
        const read = ref.sheet === undefined ? (r: number, c: number) => sheet.cell(r, c) : sheet.cellOn && ((r: number, c: number) => sheet.cellOn!(ref.sheet!, r, c))
        if (!read) continue
        const cells = (ref.endRow - ref.startRow + 1) * (ref.endColumn - ref.startColumn + 1)
        if (cells > EMPTY_SCAN_LIMIT) continue
        let empty = true
        scan: for (let r = ref.startRow; r <= ref.endRow; r++) {
          for (let c = ref.startColumn; c <= ref.endColumn; c++) {
            const cell = read(r, c)
            // `undefined`: the sheet does not exist; that is a different problem (#REF!).
            if (cell === undefined || !isBlank(cell)) {
              empty = false
              break scan
            }
          }
        }
        if (empty) return { title: 'Formula Refers to Empty Cells', detail: 'The formula in this cell refers to cells that are currently empty.' }
      }
      return null
    },

    hardCoded(_row, _column, info) {
      if (!info.formula) return null
      const numbers = hardCodedNumbers(info.formula, options.plainNumbers)
      if (!numbers.length) return null
      const list = [...new Set(numbers)].slice(0, 5).join(', ')
      return { title: 'Hard-Coded Number in Formula', detail: `The formula contains the number${numbers.length > 1 ? 's' : ''} ${list} typed into it. In a model, inputs belong in their own cells so they can be seen and changed.` }
    },
  }

  const run = (row: number, column: number, all: boolean): Issue[] => {
    const info = sheet.cell(row, column)
    if (!info || (info.value === null && !info.formula)) return []
    const out: Issue[] = []
    for (const rule of RULE_ORDER) {
      if (!enabled[rule]) continue
      const issue = rules[rule](row, column, info)
      if (!issue) continue
      out.push({ rule, row, column, ...issue })
      if (!all) break
    }
    return out
  }

  return {
    check: (row, column) => run(row, column, false)[0] ?? null,
    checkAll: (row, column) => run(row, column, true),
  }
}
