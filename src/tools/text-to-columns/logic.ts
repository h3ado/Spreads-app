/** Text to Columns: splitting one column of text into several typed columns. */
import { type DateOrder, isBlank, parseDate, parseNumber, type Raw, textOf } from '../shared/cells'

export type ColumnType =
  | { kind: 'general' }
  | { kind: 'text' }
  | { kind: 'date'; order: DateOrder }
  | { kind: 'skip' }

export interface DelimitedOptions {
  mode: 'delimited'
  /** Every string here separates fields; a custom delimiter may be longer than one character. */
  delimiters: string[]
  /** Treat a run of delimiters as one. */
  consecutiveAsOne?: boolean
  /** Delimiters between a pair of these are part of the field. */
  qualifier?: '"' | "'" | null
}

export interface FixedOptions {
  mode: 'fixed'
  /** Character positions where a new column starts, ascending. */
  breaks: number[]
}

export type SplitOptions = (DelimitedOptions | FixedOptions) & {
  /** Result type per output column; columns beyond the list are General. */
  types?: ColumnType[]
}

/** One result cell: its value, and for dates the number format that shows the serial as a date. */
export interface SplitCell {
  value: Raw
  /** True when the value must stay text even though it looks like a number. */
  text?: boolean
  format?: string
}

export const DATE_FORMATS: Record<DateOrder, string> = { MDY: 'm/d/yyyy', DMY: 'd/m/yyyy', YMD: 'yyyy-mm-dd' }

export function splitDelimited(text: string, options: Omit<DelimitedOptions, 'mode'>): string[] {
  const delimiters = options.delimiters.filter((d) => d.length > 0).sort((a, b) => b.length - a.length)
  const qualifier = options.qualifier ?? null
  const fields: string[] = []
  let field = ''
  let quoted = false
  /** Whether the previous token was a delimiter, for collapsing runs. */
  let afterDelimiter = false
  let i = 0
  while (i < text.length) {
    const ch = text[i]
    if (qualifier && ch === qualifier) {
      if (quoted && text[i + 1] === qualifier) {
        // A doubled qualifier inside a quoted field is one literal qualifier.
        field += qualifier
        i += 2
        continue
      }
      if (quoted || field === '') {
        quoted = !quoted
        afterDelimiter = false
        i += 1
        continue
      }
    }
    if (!quoted) {
      const delimiter = delimiters.find((d) => text.startsWith(d, i))
      if (delimiter !== undefined) {
        if (!(options.consecutiveAsOne && afterDelimiter)) {
          fields.push(field)
          field = ''
        }
        afterDelimiter = true
        i += delimiter.length
        continue
      }
    }
    field += ch
    afterDelimiter = false
    i += 1
  }
  fields.push(field)
  return fields
}

export function splitFixed(text: string, breaks: number[]): string[] {
  const positions = [...new Set(breaks.filter((b) => b > 0))].sort((a, b) => a - b)
  const fields: string[] = []
  let start = 0
  for (const position of positions) {
    fields.push(text.slice(start, position).trim())
    start = position
  }
  fields.push(text.slice(start).trim())
  return fields
}

/** Converts one field to its cell according to the chosen column type. */
export function convertField(field: string, type: ColumnType = { kind: 'general' }): SplitCell {
  if (type.kind === 'text') return field === '' ? { value: null } : { value: field, text: true }
  const trimmed = field.trim()
  if (trimmed === '') return { value: field === '' ? null : field }
  if (type.kind === 'date') {
    const serial = parseDate(trimmed, type.order)
    // Like Excel, a field that is not a date in the chosen order stays as text.
    return serial === null ? { value: field } : { value: serial, format: DATE_FORMATS[type.order] }
  }
  const number = parseNumber(trimmed)
  if (number !== null) return trimmed.endsWith('%') ? { value: number, format: '0%' } : { value: number }
  if (/^(true|false)$/i.test(trimmed)) return { value: trimmed.toLowerCase() === 'true' }
  const serial = parseDate(trimmed, 'MDY')
  if (serial !== null) return { value: serial, format: Number.isInteger(serial) ? DATE_FORMATS.MDY : 'm/d/yyyy h:mm' }
  return { value: field }
}

export function splitLine(text: string, options: SplitOptions): string[] {
  return options.mode === 'fixed' ? splitFixed(text, options.breaks) : splitDelimited(text, options)
}

export interface SplitResult {
  /** One row per input value; rows are as long as their own field count (minus skipped columns). */
  rows: SplitCell[][]
  /** Widest row, i.e. how many columns the result occupies. */
  width: number
}

/**
 * Splits a column of values. Numbers and other non-text cells are not text to
 * split, so they pass through unchanged in the first column, as in Excel.
 */
export function textToColumns(values: Raw[], options: SplitOptions): SplitResult {
  const types = options.types ?? []
  let width = 0
  const rows = values.map((value) => {
    if (isBlank(value)) return []
    if (typeof value !== 'string') return (width = Math.max(width, 1), [{ value }])
    const cells: SplitCell[] = []
    const fields = splitLine(value, options)
    for (let i = 0; i < fields.length; i++) {
      const type = types[i]
      if (type?.kind === 'skip') continue
      cells.push(convertField(fields[i], type))
    }
    width = Math.max(width, cells.length)
    return cells
  })
  return { rows, width }
}

/** How many columns the split produces before any are skipped (for the preview and the type row). */
export function fieldCount(values: Raw[], options: SplitOptions): number {
  let count = 0
  for (const value of values) if (typeof value === 'string') count = Math.max(count, splitLine(value, options).length)
  return count
}

/** The delimiter that splits the sample most consistently, for the dialog's default. */
export function guessDelimiter(values: Raw[]): string {
  const sample = values.filter((v): v is string => typeof v === 'string' && v !== '').slice(0, 50)
  let best = ','
  let bestScore = 0
  for (const delimiter of ['\t', ',', ';', ' ']) {
    const counts = sample.map((line) => line.split(delimiter).length - 1)
    const withIt = counts.filter((n) => n > 0).length
    if (!withIt) continue
    // Prefer a delimiter present on every line the same number of times; a tab or comma beats a space on a tie.
    const same = counts.every((n) => n === counts[0]) ? 1 : 0
    const score = withIt / sample.length + same + (delimiter === ' ' ? 0 : 0.5)
    if (score > bestScore) (best = delimiter, bestScore = score)
  }
  return best
}

/** Break positions for fixed-width text: where every line starts a new run after blank space. */
export function guessBreaks(values: Raw[]): number[] {
  const sample = values.map(textOf).filter((line) => line !== '').slice(0, 50)
  if (!sample.length) return []
  const length = Math.max(...sample.map((line) => line.length))
  const breaks: number[] = []
  for (let i = 1; i < length; i++) {
    const starts = sample.every((line) => i >= line.length || (line[i - 1] === ' ' && line[i] !== ' ') || (line[i - 1] === ' ' && line[i] === ' '))
    const anyStart = sample.some((line) => i < line.length && line[i - 1] === ' ' && line[i] !== ' ')
    const allBlankBefore = sample.every((line) => i > line.length || line[i - 1] === ' ' || line[i - 1] === undefined)
    if (starts && anyStart && allBlankBefore) breaks.push(i)
  }
  return breaks
}
