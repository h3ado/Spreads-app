/**
 * Sorting beyond what Univer's own sort offers: by fill or font colour, by a
 * custom list, with case sensitivity, and left to right. The result is always
 * a permutation, so the caller can move whole rows (or columns) with their formats.
 */
import { fold, isBlank, isErrorValue, type Raw } from '../shared/cells'

export const BUILT_IN_LISTS: string[][] = [
  ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
  ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
]

export type SortLevel =
  | { on: 'value'; index: number; order: 'asc' | 'desc' }
  /** Items follow the list's order (reversed for `desc`); values not in the list come after, A to Z. */
  | { on: 'list'; index: number; list: string[]; order: 'asc' | 'desc' }
  /** Cells with this fill or font colour go to the top or bottom; the others keep their order. */
  | { on: 'fill'; index: number; color: string | null; position: 'top' | 'bottom' }
  | { on: 'font'; index: number; color: string | null; position: 'top' | 'bottom' }

export interface SortKeys {
  /** `values[record][index]`: the raw value of each key cell. */
  values: Raw[][]
  /** Fill and font colours of the same cells, needed only for colour levels. */
  fills?: (string | null)[][]
  fonts?: (string | null)[][]
}

export interface SortOptions {
  caseSensitive?: boolean
}

const insensitive = new Intl.Collator('en', { sensitivity: 'accent', numeric: false })
/** Excel's case-sensitive order puts lowercase before uppercase when the letters are otherwise equal. */
const sensitive = new Intl.Collator('en', { sensitivity: 'variant', caseFirst: 'lower' })

/** Excel's type order: numbers, then text, then FALSE and TRUE, then errors. Blanks are handled separately. */
function rank(value: Raw): number {
  if (typeof value === 'number') return 0
  if (typeof value === 'boolean') return 2
  return isErrorValue(value) ? 3 : 1
}

export function compareValues(a: Raw, b: Raw, caseSensitive = false): number {
  const ra = rank(a)
  const rb = rank(b)
  if (ra !== rb) return ra - rb
  if (ra === 0) return (a as number) - (b as number)
  if (ra === 2) return Number(a) - Number(b)
  // Errors are all equal, so they keep their original order.
  if (ra === 3) return 0
  return (caseSensitive ? sensitive : insensitive).compare(a as string, b as string)
}

/** Normalises colours so `#FFF`, `#ffffff` and `rgb(255, 255, 255)` compare equal. */
export function normalizeColor(color: string | null | undefined): string | null {
  if (!color) return null
  const text = color.trim().toLowerCase()
  let m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(text)
  if (m) return `#${m[1]}${m[1]}${m[2]}${m[2]}${m[3]}${m[3]}`
  if (/^#[0-9a-f]{6}$/.test(text)) return text
  m = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/.exec(text)
  if (m) return `#${[m[1], m[2], m[3]].map((n) => Math.min(255, Number(n)).toString(16).padStart(2, '0')).join('')}`
  return text
}

/**
 * The order in which to read the records so they are sorted: `order[i]` is the
 * original index of the record that belongs at position `i`. The sort is stable
 * and, as in Excel, empty cells go last whether ascending or descending.
 */
export function sortOrder(keys: SortKeys, levels: SortLevel[], options: SortOptions = {}): number[] {
  const count = keys.values.length
  const caseSensitive = options.caseSensitive ?? false
  const comparers = levels.map((level): ((a: number, b: number) => number) => {
    const column = level.index
    if (level.on === 'fill' || level.on === 'font') {
      const colors = (level.on === 'fill' ? keys.fills : keys.fonts) ?? []
      const wanted = normalizeColor(level.color)
      const first = level.position === 'top' ? 0 : 1
      const group = Array.from({ length: count }, (_, i) => (normalizeColor(colors[i]?.[column]) === wanted ? first : 1 - first))
      return (a, b) => group[a] - group[b]
    }
    const direction = level.order === 'desc' ? -1 : 1
    if (level.on === 'list') {
      const position = new Map(level.list.map((item, i): [string, number] => [fold(item.trim()), i]))
      const place = Array.from({ length: count }, (_, i) => {
        const value = keys.values[i][column]
        return typeof value === 'string' ? position.get(fold(value.trim())) ?? -1 : -1
      })
      return (a, b) => {
        const va = keys.values[a][column]
        const vb = keys.values[b][column]
        if (isBlank(va) || isBlank(vb)) return Number(isBlank(va)) - Number(isBlank(vb))
        if (place[a] >= 0 && place[b] >= 0) return direction * (place[a] - place[b])
        if (place[a] >= 0 || place[b] >= 0) return place[a] >= 0 ? -1 : 1
        return compareValues(va, vb, caseSensitive)
      }
    }
    return (a, b) => {
      const va = keys.values[a][column]
      const vb = keys.values[b][column]
      if (isBlank(va) || isBlank(vb)) return Number(isBlank(va)) - Number(isBlank(vb))
      return direction * compareValues(va, vb, caseSensitive)
    }
  })
  const order = Array.from({ length: count }, (_, i) => i)
  order.sort((a, b) => {
    for (const compare of comparers) {
      const result = compare(a, b)
      if (result) return result
    }
    return a - b
  })
  return order
}

export function isIdentity(order: number[]): boolean {
  return order.every((value, i) => value === i)
}

/** Parses the text of a user-defined list: one item per line or separated by commas. */
export function parseList(text: string): string[] {
  const items = text.split(/[\n,]/).map((item) => item.trim()).filter((item) => item !== '')
  const seen = new Set<string>()
  return items.filter((item) => (seen.has(fold(item)) ? false : (seen.add(fold(item)), true)))
}
