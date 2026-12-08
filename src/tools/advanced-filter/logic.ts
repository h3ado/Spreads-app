/** Advanced Filter: Excel's criteria-range language, evaluated over plain data. */
import { fold, type Grid, isBlank, isErrorValue, parseDate, parseNumber, type Raw, textOf } from '../shared/cells'

type Test = (value: Raw | undefined) => boolean

/** One condition of a criteria row: a test on a list column, or a formula evaluated per data row by the caller. */
export type Condition =
  | { kind: 'column'; column: number; test: Test }
  | { kind: 'formula'; row: number; column: number }

export interface Criteria {
  /** Each entry is one criteria row: its conditions are ANDed, the rows are ORed. */
  rows: Condition[][]
  /** Problems the user should fix, e.g. a criteria heading that names no list column. */
  errors: string[]
}

/** Turns `*`, `?` and `~` wildcards into a regular expression over folded text. */
export function wildcardPattern(pattern: string, mode: 'exact' | 'prefix'): RegExp {
  let source = ''
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]
    if (ch === '~' && i + 1 < pattern.length && '*?~'.includes(pattern[i + 1])) {
      source += pattern[++i].replace(/[*?]/g, '\\$&')
    } else if (ch === '*') source += '[\\s\\S]*'
    else if (ch === '?') source += '[\\s\\S]'
    // Only syntax characters are escaped: in a Unicode pattern, escaping anything else (such as "-") is an error.
    else source += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  }
  return new RegExp(`^${source}${mode === 'exact' ? '$' : ''}`, 'u')
}

function numberOf(text: string): number | null {
  return parseNumber(text) ?? parseDate(text)
}

/**
 * Compiles the text of one criteria cell.
 *
 * - `>5`, `<=3/1/2024`, `<>0` compare numbers (dates by serial) and never match text;
 * - `>M` compares text alphabetically, without regard to case;
 * - `=East` is an exact match, `East` a "begins with" match, both with wildcards;
 * - `=` alone matches empty cells and `<>` alone non-empty ones;
 * - a number typed without an operator matches that number.
 */
export function compileCriterion(criterion: Raw): Test | null {
  if (isBlank(criterion)) return null
  if (typeof criterion === 'number') return (value) => value === criterion
  if (typeof criterion === 'boolean') return (value) => value === criterion
  const match = /^(>=|<=|<>|>|<|=)?([\s\S]*)$/.exec(criterion)!
  const operator = match[1] ?? ''
  const operand = match[2]
  if (operand === '') {
    if (operator === '=') return (value) => isBlank(value)
    if (operator === '<>') return (value) => !isBlank(value)
    // A lone ">" or "<" is treated as text, as Excel does.
    return compileText('', operator)
  }
  const number = numberOf(operand)
  if (number !== null) {
    const numeric = (value: Raw | undefined) => (typeof value === 'number' ? value : null)
    switch (operator) {
      case '>': return (value) => { const n = numeric(value); return n !== null && n > number }
      case '<': return (value) => { const n = numeric(value); return n !== null && n < number }
      case '>=': return (value) => { const n = numeric(value); return n !== null && n >= number }
      case '<=': return (value) => { const n = numeric(value); return n !== null && n <= number }
      case '<>': return (value) => value !== number
      // Numbers stored as text match too when the user typed the same digits.
      default: return (value) => value === number || (typeof value === 'string' && value.trim() === operand.trim())
    }
  }
  return compileText(operand, operator)
}

function compileText(operand: string, operator: string): Test {
  const folded = fold(operand)
  if (operator === '' || operator === '=' || operator === '<>') {
    const pattern = wildcardPattern(folded, operator === '' ? 'prefix' : 'exact')
    const matches = (value: Raw | undefined) => !isBlank(value) && !isErrorValue(value) && pattern.test(fold(textOf(value)))
    return operator === '<>' ? (value) => !matches(value) : matches
  }
  const compare = (value: Raw | undefined): number | null => {
    if (typeof value !== 'string' || isErrorValue(value)) return null
    const text = fold(value)
    return text < folded ? -1 : text > folded ? 1 : 0
  }
  switch (operator) {
    case '>': return (value) => { const c = compare(value); return c !== null && c > 0 }
    case '<': return (value) => { const c = compare(value); return c !== null && c < 0 }
    case '>=': return (value) => { const c = compare(value); return c !== null && c >= 0 }
    default: return (value) => { const c = compare(value); return c !== null && c <= 0 }
  }
}

/**
 * Compiles a criteria range (its first row holds headings) against the list's headings.
 *
 * @param formulas formula text of each criteria cell, when known. A formula under a
 *   heading that is empty or names no list column is a computed criterion: the
 *   caller evaluates it for every data row and passes the results to `advancedFilter`.
 */
export function compileCriteria(criteria: Grid, listHeaders: Raw[], formulas?: (string | null)[][]): Criteria {
  const errors: string[] = []
  const rows: Condition[][] = []
  if (!criteria.length) return { rows, errors: ['The criteria range is empty.'] }
  const headerIndex = new Map<string, number>()
  listHeaders.forEach((label, i) => {
    const key = fold(textOf(label).trim())
    if (key && !headerIndex.has(key)) headerIndex.set(key, i)
  })
  const columns = criteria[0].map((label) => headerIndex.get(fold(textOf(label).trim())) ?? -1)
  for (let r = 1; r < criteria.length; r++) {
    const conditions: Condition[] = []
    for (let c = 0; c < criteria[r].length; c++) {
      const formula = formulas?.[r]?.[c] ?? null
      if (columns[c] < 0) {
        if (formula) conditions.push({ kind: 'formula', row: r, column: c })
        else if (!isBlank(criteria[r][c])) {
          const label = textOf(criteria[0][c]).trim()
          errors.push(label ? `The criteria heading "${label}" does not match a column of the list.` : 'A criterion has no heading; only formulas may sit under an empty heading.')
        }
        continue
      }
      // A formula under a matching heading contributes its calculated value as an ordinary criterion.
      const test = compileCriterion(criteria[r][c])
      if (test) conditions.push({ kind: 'column', column: columns[c], test })
    }
    rows.push(conditions)
  }
  if (!rows.length) errors.push('The criteria range needs at least one row below its headings.')
  return { rows, errors: [...new Set(errors)] }
}

export interface AdvancedFilterOptions {
  /** Keep only the first of identical rows (compared on `uniqueColumns`, or all columns). */
  unique?: boolean
  uniqueColumns?: number[]
  /** Result of a computed criterion for one data row (`dataRow` is 1 for the first row under the list's headings). */
  formulaResult?: (dataRow: number, criteriaRow: number, criteriaColumn: number) => boolean
}

/**
 * Rows of the list (indices into `list`, whose row 0 is the header) that pass the criteria.
 * With no criteria rows every row passes, which is how "unique records only" is used on its own.
 */
export function advancedFilter(list: Grid, criteria: Criteria | null, options: AdvancedFilterOptions = {}): number[] {
  const rows = criteria?.rows ?? []
  // An entirely empty criteria row matches every record, so the whole filter does.
  const all = !rows.length || rows.some((conditions) => !conditions.length)
  const seen = options.unique ? new Set<string>() : null
  const matches: number[] = []
  for (let r = 1; r < list.length; r++) {
    const line = list[r]
    let pass = all
    for (let i = 0; !pass && i < rows.length; i++) {
      const conditions = rows[i]
      pass = true
      for (const condition of conditions) {
        const ok = condition.kind === 'column'
          ? condition.test(line[condition.column])
          : options.formulaResult?.(r, condition.row, condition.column) ?? false
        if (!ok) {
          pass = false
          break
        }
      }
    }
    if (!pass) continue
    if (seen) {
      let key = ''
      const columns = options.uniqueColumns
      const count = columns ? columns.length : line.length
      for (let i = 0; i < count; i++) {
        const value = line[columns ? columns[i] : i]
        key += `${isBlank(value) ? '' : typeof value === 'string' ? `s${fold(value)}` : `v${String(value)}`}\u0000`
      }
      if (seen.has(key)) continue
      seen.add(key)
    }
    matches.push(r)
  }
  return matches
}

/** Computed criteria found in a compiled criteria range. */
export function formulaConditions(criteria: Criteria): Array<{ row: number; column: number }> {
  const found: Array<{ row: number; column: number }> = []
  for (const conditions of criteria.rows) for (const c of conditions) if (c.kind === 'formula') found.push({ row: c.row, column: c.column })
  return found
}

/**
 * Columns to copy for "Copy to another location". As in Excel, when the first
 * row of the destination already holds some of the list's headings, only those
 * columns are copied, in that order; otherwise every column is.
 */
export function outputColumns(listHeaders: Raw[], destinationHeaders: Raw[]): number[] | { error: string } {
  const typed = destinationHeaders.map((label) => textOf(label).trim()).filter((label) => label !== '')
  if (!typed.length) return listHeaders.map((_, i) => i)
  const columns: number[] = []
  for (const label of typed) {
    const index = listHeaders.findIndex((header) => fold(textOf(header).trim()) === fold(label))
    if (index < 0) return { error: `The destination heading "${label}" does not match a column of the list.` }
    columns.push(index)
  }
  return columns
}
