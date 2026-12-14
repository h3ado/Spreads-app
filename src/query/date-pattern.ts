/**
 * Date patterns of the Format Date step ("dd/mm/yyyy", "d mmmm yyyy", "mmm d, yyyy"):
 * `d dd m mm mmm mmmm yy yyyy ddd dddd`, every other character literal.
 *
 * The same pattern is turned into DuckDB `strptime`/`strftime` codes (compile.ts) and
 * read/written in JavaScript here (by-example previews), with the same rules:
 * reading takes 1–2 digits for days and months, 1–4 for `yyyy`, 2-digit years as
 * 1969–2068, English month names without case (`mmm` the 3-letter abbreviation,
 * `mmmm` the full name), and a space matches one or more spaces. Pure.
 */
import { DATE_PATTERN_TOKENS } from './model'

export type DateToken = (typeof DATE_PATTERN_TOKENS)[number]
export type PatternPart = { token: DateToken } | { literal: string }

export const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
export const WEEKDAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

export function parsePattern(pattern: string): PatternPart[] {
  const parts: PatternPart[] = []
  let i = 0
  while (i < pattern.length) {
    const token = DATE_PATTERN_TOKENS.find((t) => pattern.startsWith(t, i))
    if (token) {
      parts.push({ token })
      i += token.length
    } else {
      const last = parts[parts.length - 1]
      if (last && 'literal' in last) last.literal += pattern[i]
      else parts.push({ literal: pattern[i] })
      i++
    }
  }
  return parts
}

/** Why a pattern cannot be used, or null. `reading`: as the pattern of the text read (no weekdays, needs a day, month and year). */
export function patternProblem(pattern: string, reading: boolean): string | null {
  if (!pattern.trim()) return 'Enter a date pattern, e.g. dd/mm/yyyy.'
  if (pattern.length > 100) return 'The date pattern is too long.'
  const parts = parsePattern(pattern)
  const tokens = parts.flatMap((p) => ('token' in p ? [p.token] : []))
  if (!tokens.length) return 'The date pattern has no day, month or year (d, m, y).'
  if (reading) {
    if (tokens.some((t) => t === 'ddd' || t === 'dddd')) return 'A pattern to read dates cannot contain weekday names (ddd, dddd).'
    const has = (list: DateToken[]) => tokens.filter((t) => list.includes(t)).length
    if (has(['d', 'dd']) !== 1 || has(['m', 'mm', 'mmm', 'mmmm']) !== 1 || has(['yy', 'yyyy']) !== 1) return 'A pattern to read dates needs one day (d), one month (m) and one year (y).'
    // Two numbers with nothing between them cannot be told apart, except yyyymmdd-like runs of fixed widths.
    for (let i = 1; i < parts.length; i++) {
      const a = parts[i - 1]
      const b = parts[i]
      if ('token' in a && 'token' in b && !(/^(yyyy|mm|dd)$/.test(a.token) && /^(mm|dd)$/.test(b.token))) return 'Put a separator between the parts of the date.'
    }
  }
  return null
}

const STRPTIME: Record<DateToken, string> = { yyyy: '%Y', yy: '%y', mmmm: '%B', mmm: '%b', mm: '%m', m: '%m', dddd: '%A', ddd: '%a', dd: '%d', d: '%d' }
const STRFTIME: Record<DateToken, string> = { yyyy: '%Y', yy: '%y', mmmm: '%B', mmm: '%b', mm: '%m', m: '%-m', dddd: '%A', ddd: '%a', dd: '%d', d: '%-d' }

/** The DuckDB format string for a pattern. */
export function duckFormat(pattern: string, reading: boolean): string {
  return parsePattern(pattern).map((p) => ('token' in p ? (reading ? STRPTIME : STRFTIME)[p.token] : p.literal.replace(/%/g, '%%'))).join('')
}

export interface Ymd {
  year: number
  month: number
  day: number
}

const escape = (text: string) => text.replace(/[\\^$.*+?()[\]{}|/-]/g, '\\$&')
const MONTH_ALT = MONTH_NAMES.join('|')
const MONTH_SHORT_ALT = MONTH_NAMES.map((m) => m.slice(0, 3)).join('|')
const readers = new Map<string, { re: RegExp; tokens: DateToken[] } | null>()

function reader(pattern: string): { re: RegExp; tokens: DateToken[] } | null {
  let found = readers.get(pattern)
  if (found !== undefined) return found
  if (patternProblem(pattern, true)) found = null
  else {
    const tokens: DateToken[] = []
    const source = parsePattern(pattern).map((p) => {
      if ('literal' in p) return p.literal.split('').map((ch) => (/[\t\n\f\r ]/.test(ch) ? '[\\t\\n\\f\\r ]+' : escape(ch))).join('')
      tokens.push(p.token)
      switch (p.token) {
        case 'yyyy': return '(\\d{1,4})'
        case 'mmmm': return `(${MONTH_ALT})`
        case 'mmm': return `(${MONTH_SHORT_ALT})`
        default: return '(\\d{1,2})'
      }
    }).join('')
    found = { re: new RegExp(`^${source}$`, 'i'), tokens }
  }
  if (readers.size > 200) readers.clear()
  readers.set(pattern, found)
  return found
}

export function validYmd(year: number, month: number, day: number): boolean {
  if (year < 1 || year > 9999 || month < 1 || month > 12 || day < 1) return false
  const days = [31, (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0 ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1]
  return day <= days
}

/** Text read with a pattern (trimmed first), or null when it does not match or is not a real date. */
export function readDate(text: string, pattern: string): Ymd | null {
  const r = reader(pattern)
  if (!r) return null
  const m = r.re.exec(text.replace(/^[\t\n\f\r ]+|[\t\n\f\r ]+$/g, ''))
  if (!m) return null
  let year = 0
  let month = 0
  let day = 0
  r.tokens.forEach((token, i) => {
    const v = m[i + 1]
    switch (token) {
      case 'yyyy': year = Number(v); break
      case 'yy': year = Number(v) + (Number(v) < 69 ? 2000 : 1900); break
      case 'mmmm': month = MONTH_NAMES.findIndex((n) => n.toLowerCase() === v.toLowerCase()) + 1; break
      case 'mmm': month = MONTH_NAMES.findIndex((n) => n.slice(0, 3).toLowerCase() === v.toLowerCase()) + 1; break
      case 'mm': case 'm': month = Number(v); break
      default: day = Number(v)
    }
  })
  return validYmd(year, month, day) ? { year, month, day } : null
}

/** 0 = Sunday. */
function weekday({ year, month, day }: Ymd): number {
  const d = new Date(Date.UTC(2000, month - 1, day))
  d.setUTCFullYear(year)
  return d.getUTCDay()
}

export function writeDate(date: Ymd, pattern: string): string {
  const pad = (n: number, w = 2) => String(n).padStart(w, '0')
  return parsePattern(pattern).map((p) => {
    if ('literal' in p) return p.literal
    switch (p.token) {
      case 'yyyy': return pad(date.year, 4)
      case 'yy': return pad(date.year % 100)
      case 'mmmm': return MONTH_NAMES[date.month - 1]
      case 'mmm': return MONTH_NAMES[date.month - 1].slice(0, 3)
      case 'mm': return pad(date.month)
      case 'm': return String(date.month)
      case 'dddd': return WEEKDAY_NAMES[weekday(date)]
      case 'ddd': return WEEKDAY_NAMES[weekday(date)].slice(0, 3)
      case 'dd': return pad(date.day)
      default: return String(date.day)
    }
  }).join('')
}

/** "2024-03-05" (or a datetime starting with one) as a date. */
export function isoYmd(text: string): Ymd | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(text)
  if (!m) return null
  const date = { year: Number(m[1]), month: Number(m[2]), day: Number(m[3]) }
  return validYmd(date.year, date.month, date.day) ? date : null
}
