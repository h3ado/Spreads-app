/** Remove Duplicates: which rows of a block survive. */
import { fold, type Grid, type Raw } from '../shared/cells'

export interface DedupeOptions {
  /** Columns (zero-based, relative to the block) that together define a duplicate. */
  columns: number[]
  hasHeaders: boolean
  /** Excel compares text without regard to case; this makes "a" and "A" different. */
  caseSensitive?: boolean
  /** Ignore leading and trailing spaces when comparing text. */
  trim?: boolean
}

export interface DedupeResult {
  /** Rows of the block to keep, in order, including the header row. */
  keep: number[]
  /** Rows of the block that repeat an earlier row. */
  removed: number[]
  /** Data rows that remain (the header is not counted). */
  unique: number
}

/**
 * The comparison key of one cell. Numbers compare by value (so 1 and 1.0 match and
 * a date matches the same serial), text by its characters, and a number never
 * equals the same digits stored as text.
 */
function keyOf(value: Raw | undefined, caseSensitive: boolean, trim: boolean): string {
  if (value === null || value === undefined || value === '') return ''
  if (typeof value === 'number') return `n${Object.is(value, -0) ? 0 : value}`
  if (typeof value === 'boolean') return value ? 'b1' : 'b0'
  const text = trim ? value.trim() : value
  return `s${caseSensitive ? text.normalize('NFC') : fold(text)}`
}

export function removeDuplicates(grid: Grid, options: DedupeOptions): DedupeResult {
  const first = options.hasHeaders ? 1 : 0
  const caseSensitive = options.caseSensitive ?? false
  const trim = options.trim ?? false
  const columns = options.columns
  const keep: number[] = []
  const removed: number[] = []
  if (options.hasHeaders && grid.length) keep.push(0)
  const seen = new Set<string>()
  for (let r = first; r < grid.length; r++) {
    const row = grid[r]
    let key = ''
    // A separator that cannot occur inside a key part keeps ("a", "bc") apart from ("ab", "c").
    for (let i = 0; i < columns.length; i++) key += `${keyOf(row[columns[i]], caseSensitive, trim)}\u0000`
    if (seen.has(key)) removed.push(r)
    else {
      seen.add(key)
      keep.push(r)
    }
  }
  return { keep, removed, unique: keep.length - (options.hasHeaders && grid.length ? 1 : 0) }
}

/** The sentence Excel shows after removing duplicates. */
export function dedupeMessage(result: DedupeResult): string {
  const n = result.removed.length
  if (!n) return `No duplicate values found; ${result.unique} unique value${result.unique === 1 ? '' : 's'} remain.`
  return `${n} duplicate value${n === 1 ? '' : 's'} removed; ${result.unique} unique value${result.unique === 1 ? '' : 's'} remain${result.unique === 1 ? 's' : ''}.`
}
