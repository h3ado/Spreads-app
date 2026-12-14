/**
 * What the text steps do to one value, in JavaScript: the same rules as the SQL that
 * compile.ts writes for them (tests/query/by-example.test.ts runs both and compares),
 * so a by-example preview shows exactly what the steps will load.
 *
 * Differences that remain, for characters outside the Basic Multilingual Plane and a
 * few case mappings (DuckDB's upper("ß") is "ẞ"), are accepted. Pure.
 */
import { type CellScalar, type ColumnKind, isoDate } from '../../data/model'
import { isoYmd, readDate, writeDate } from '../date-pattern'
import type { ExtractMode, TextTransform } from '../model'

/** Whitespace as DuckDB's regular expressions (RE2) read `\s`. */
const WS = '[\\t\\n\\f\\r ]'
const TRIM = new RegExp(`^${WS}+|${WS}+$`, 'g')
const RUNS = new RegExp(`${WS}+`, 'g')

const pad2 = (n: number) => String(n).padStart(2, '0')

/** A value as text, as `TEXT([x])` / Change Type → Text gives it: whole numbers without ".0". Dates may be epoch milliseconds or ISO text. */
export function valueText(value: CellScalar | undefined, kind: ColumnKind): string | null {
  if (value === null || value === undefined) return null
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (kind === 'date') return typeof value === 'number' ? isoDate(value) : String(value).slice(0, 10)
  if (kind === 'datetime') {
    if (typeof value !== 'number') return String(value).replace('T', ' ')
    const d = new Date(value)
    return `${isoDate(value)} ${pad2(d.getUTCHours())}:${pad2(d.getUTCMinutes())}:${pad2(d.getUTCSeconds())}`
  }
  if (typeof value === 'number') return Number.isInteger(value) && Math.abs(value) < 1e15 ? String(value === 0 ? 0 : value) : String(value)
  return String(value)
}

export function properCase(text: string): string {
  return text.toLowerCase().split(' ').map((w) => w.charAt(0).toUpperCase() + w.slice(1)).join(' ')
}

export function transformText(text: string | null, op: TextTransform): string | null {
  if (text === null) return null
  switch (op) {
    case 'trim': return text.replace(TRIM, '')
    // eslint-disable-next-line no-control-regex
    case 'clean': return text.replace(/[\x00-\x1F\x7F]/g, '')
    case 'collapse': return text.replace(RUNS, ' ').replace(/^ | $/g, '')
    case 'upper': return text.toUpperCase()
    case 'lower': return text.toLowerCase()
    case 'proper': return properCase(text)
  }
}

export interface ExtractSpec {
  mode: ExtractMode
  count?: number
  start?: number
  delimiter?: string
  endDelimiter?: string
  index?: number
  fromEnd?: boolean
}

const regexLiteral = (text: string) => text.replace(/[\\^$.*+?()[\]{}|/-]/g, '\\$&')
const nonEmpty = (text: string | null | undefined) => (text === '' || text === undefined ? null : text)

export function extractText(text: string | null, spec: ExtractSpec): string | null {
  if (text === null) return null
  const d = spec.delimiter ?? ''
  switch (spec.mode) {
    case 'first': return nonEmpty(text.slice(0, Math.max(0, spec.count ?? 1)))
    case 'last': return nonEmpty((spec.count ?? 1) <= 0 ? '' : text.slice(-(spec.count ?? 1)))
    case 'range': return nonEmpty(text.slice((spec.start ?? 1) - 1, (spec.start ?? 1) - 1 + Math.max(0, spec.count ?? 1)))
    case 'before': {
      const at = spec.fromEnd ? text.lastIndexOf(d) : text.indexOf(d)
      return d && at >= 0 ? nonEmpty(text.slice(0, at)) : null
    }
    case 'after': {
      const at = spec.fromEnd ? text.lastIndexOf(d) : text.indexOf(d)
      return d && at >= 0 ? nonEmpty(text.slice(at + d.length)) : null
    }
    case 'between': {
      const e = spec.endDelimiter ?? ''
      if (!d || !e) return null
      const m = new RegExp(`^[\\s\\S]*?${regexLiteral(d)}([\\s\\S]*?)${regexLiteral(e)}`).exec(text)
      return m ? nonEmpty(m[1]) : null
    }
    case 'token': {
      if (!d) return null
      const parts = text.split(d)
      const index = spec.index ?? 1
      return nonEmpty(parts[index > 0 ? index - 1 : parts.length + index])
    }
    case 'digits': return nonEmpty(text.replace(/[^0-9]/g, ''))
    case 'initials': return nonEmpty(text.split(new RegExp(`[\\t\\n\\f\\r -]+`)).filter((w) => w !== '').map((w) => w.charAt(0)).join(spec.delimiter ?? ''))
  }
}

/** The Replace Values step, "contains" and matching case. */
export function replaceText(text: string | null, find: string, replacement: string): string | null {
  return text === null || !find ? text : text.split(find).join(replacement)
}

export function affixText(text: string | null, prefix = '', suffix = '', padLength = 0, padChar = '0'): string | null {
  if (text === null) return null
  const padded = padLength && text.length < padLength ? padChar.repeat(padLength - text.length) + text : text
  return prefix + padded + suffix
}

const NUMBER_TEXT = /^[+-]?([0-9]+[.]?[0-9]*|[.][0-9]+)([eE][+-]?[0-9]+)?$/
const NUMBER_STRIP = /[\t\n\f\r   $€£¥,]/g

/** A number from a value: numbers as they are, text read as the Format Number step reads it. */
export function numberOf(value: CellScalar | undefined, kind: ColumnKind): number | null {
  if (value === null || value === undefined) return null
  if (kind === 'number' && typeof value === 'number') return value
  const text = valueText(value, kind)
  if (text === null) return null
  const bare = text.replace(NUMBER_STRIP, '')
  if (NUMBER_TEXT.test(bare)) return Number(bare)
  if (bare.endsWith('%') && NUMBER_TEXT.test(bare.slice(0, -1))) return Number(bare.slice(0, -1)) / 100
  return null
}

/** `value` with `decimals` decimals, rounding exact ties to even (as DuckDB's format() does). */
export function fixed(value: number, decimals: number): string {
  const negative = value < 0
  const exact = Math.abs(value).toFixed(Math.min(100, decimals + 40))
  const dot = exact.indexOf('.')
  let whole = exact.slice(0, dot)
  let fraction = exact.slice(dot + 1, dot + 1 + decimals)
  const rest = exact.slice(dot + 1 + decimals)
  const first = rest.charCodeAt(0) - 48
  const tail = /[1-9]/.test(rest.slice(1))
  const lastDigit = (fraction || whole).charCodeAt((fraction || whole).length - 1) - 48
  const up = first > 5 || (first === 5 && (tail || lastDigit % 2 === 1))
  if (up) {
    const digits = (whole + fraction).split('').map(Number)
    let i = digits.length - 1
    while (i >= 0 && digits[i] === 9) digits[i--] = 0
    if (i < 0) digits.unshift(1)
    else digits[i]++
    const all = digits.join('')
    whole = all.slice(0, all.length - decimals)
    fraction = all.slice(all.length - decimals)
  }
  const text = decimals ? `${whole}.${fraction}` : whole
  return negative && /[1-9]/.test(text) ? `-${text}` : text
}

export function formatNumberText(value: number | null, decimals: number, thousands: boolean): string | null {
  if (value === null || !(Math.abs(value) < 1e15)) return null
  const text = fixed(value, decimals)
  if (!thousands) return text
  const [whole, fraction] = text.split('.')
  const sign = whole.startsWith('-') ? '-' : ''
  const grouped = whole.slice(sign.length).replace(/\B(?=(\d{3})+$)/g, ',')
  return sign + grouped + (fraction !== undefined ? `.${fraction}` : '')
}

export function formatDateText(value: CellScalar | undefined, kind: ColumnKind, from: string | undefined, to: string): string | null {
  if (value === null || value === undefined) return null
  let date
  if (kind === 'date' || kind === 'datetime') date = isoYmd(valueText(value, kind) ?? '')
  else {
    const text = valueText(value, kind)
    date = text === null || !from ? null : readDate(text, from)
  }
  return date ? writeDate(date, to) : null
}

export function isoYmdOf(value: CellScalar | undefined, kind: ColumnKind) {
  return isoYmd(valueText(value, kind) ?? '')
}

export function maskText(text: string | null, pattern: string): string | null {
  if (text === null) return null
  const slots = [...pattern].filter((ch) => ch === '#').length
  const digits = text.replace(/[^0-9]/g, '')
  if (!slots || digits.length < slots) return null
  const used = digits.slice(digits.length - slots)
  let k = 0
  return [...pattern].map((ch) => (ch === '#' ? used[k++] : ch)).join('')
}

/** The key a value is looked up by in Map Values: trimmed of spaces, lower case. */
export const mapKey = (text: string) => text.replace(/^ +| +$/g, '').toLowerCase()

export function mapText(text: string | null, pairs: ReadonlyArray<{ from: string; to: string }>, otherwise: 'keep' | 'blank'): string | null {
  if (text === null) return null
  const key = mapKey(text)
  for (const pair of pairs) if (mapKey(pair.from) === key) return pair.to
  return otherwise === 'keep' ? text : null
}
