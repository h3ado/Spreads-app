/**
 * Which way round the dates of a file are written: day/month/year, month/day/year or
 * year/month/day. Decided from the values: a first number above 12 means day first, a
 * second above 12 means month first, four digits first means year first, a month name before
 * or after the day says which. When every value fits both (all days ≤ 12), the order of the
 * rows decides if one reading is in date order and the other is not (statements are sorted);
 * otherwise the preset's usual order is offered and the user is asked. Pure.
 */

export type DateOrder = 'dmy' | 'mdy' | 'ymd'

export const DATE_ORDER_LABELS: Record<DateOrder, string> = { dmy: 'Day/Month/Year (15/01/2024)', mdy: 'Month/Day/Year (01/15/2024)', ymd: 'Year-Month-Day (2024-01-15)' }

export interface DateOrderGuess {
  /** The order, or null when the values cannot tell and there is no hint. */
  order: DateOrder | null
  /** True when the values fit more than one order: ask the user (the order given is only a suggestion). */
  ambiguous: boolean
  /** Why, in a sentence. */
  reason: string
  /** Values that fit no order. */
  unreadable: number
}

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']

interface Parts { a: number; b: number; c: number; monthName: 'first' | 'second' | null; yearFirst: boolean }

/** The three numbers of a date written with / . - or spaces (time of day ignored). */
function partsOf(text: string): Parts | null {
  const t = text.trim().toLowerCase().replace(/[t ]\d{1,2}:\d{2}(:\d{2}(\.\d+)?)?\s*(am|pm)?.*$/, '')
  if (/^\d{8}$/.test(t)) return { a: Number(t.slice(0, 4)), b: Number(t.slice(4, 6)), c: Number(t.slice(6, 8)), monthName: null, yearFirst: true }
  const tokens = t.split(/[\s/.,-]+/).filter(Boolean)
  if (tokens.length !== 3) return null
  const named = tokens.map((x) => MONTHS.indexOf(x.slice(0, 3)))
  if (named[0] >= 0 && /^\d{1,2}$/.test(tokens[1]) && /^\d{2,4}$/.test(tokens[2])) return { a: named[0] + 1, b: Number(tokens[1]), c: Number(tokens[2]), monthName: 'first', yearFirst: false }
  if (named[1] >= 0 && /^\d{1,2}$/.test(tokens[0]) && /^\d{2,4}$/.test(tokens[2])) return { a: Number(tokens[0]), b: named[1] + 1, c: Number(tokens[2]), monthName: 'second', yearFirst: false }
  if (!tokens.every((x) => /^\d+$/.test(x))) return null
  const [a, b, c] = tokens.map(Number)
  if (tokens[0].length === 4) return { a, b, c, monthName: null, yearFirst: true }
  if (tokens[2].length !== 4 && tokens[2].length !== 2) return null
  return { a, b, c, monthName: null, yearFirst: false }
}

const valid = (day: number, month: number) => month >= 1 && month <= 12 && day >= 1 && day <= 31

/** A comparable number for a date read in one order (null when it cannot be). */
function sortKey(p: Parts, order: DateOrder): number | null {
  if (order === 'ymd') return p.yearFirst && valid(p.c, p.b) ? p.a * 10000 + p.b * 100 + p.c : null
  if (p.yearFirst) return null
  const year = p.c < 100 ? 2000 + p.c : p.c
  const [day, month] = order === 'dmy' ? [p.a, p.b] : [p.b, p.a]
  return valid(day, month) ? year * 10000 + month * 100 + day : null
}

/** Fraction of neighbouring rows in order (either direction, whichever is larger). */
function sortedness(keys: number[]): number {
  if (keys.length < 3) return 0
  let up = 0
  let down = 0
  for (let i = 1; i < keys.length; i++) {
    if (keys[i] >= keys[i - 1]) up++
    if (keys[i] <= keys[i - 1]) down++
  }
  return Math.max(up, down) / (keys.length - 1)
}

export function inferDateOrder(values: ReadonlyArray<string | null | undefined>, hint: DateOrder | null = null): DateOrderGuess {
  const parts: Parts[] = []
  let unreadable = 0
  for (const v of values) {
    if (v === null || v === undefined || !String(v).trim()) continue
    const p = partsOf(String(v))
    if (p) parts.push(p)
    else unreadable++
  }
  if (!parts.length) return { order: hint, ambiguous: hint === null, reason: 'No dates were found to decide from.', unreadable }
  if (parts.every((p) => p.yearFirst)) return { order: 'ymd', ambiguous: false, reason: 'The dates start with the year.', unreadable }
  const loose = parts.filter((p) => !p.yearFirst)
  const named = loose.find((p) => p.monthName)
  if (named) return { order: named.monthName === 'first' ? 'mdy' : 'dmy', ambiguous: false, reason: `The month is written as a name ${named.monthName === 'first' ? 'before' : 'after'} the day.`, unreadable }
  const dayFirst = loose.filter((p) => p.a > 12 && p.a <= 31 && p.b <= 12).length
  const monthFirst = loose.filter((p) => p.b > 12 && p.b <= 31 && p.a <= 12).length
  if (dayFirst && monthFirst) return { order: hint, ambiguous: true, reason: `The dates disagree: ${dayFirst} read only as day first and ${monthFirst} only as month first.`, unreadable }
  if (dayFirst) return { order: 'dmy', ambiguous: false, reason: `${dayFirst} date${dayFirst === 1 ? ' has' : 's have'} a first number above 12, so the day comes first.`, unreadable }
  if (monthFirst) return { order: 'mdy', ambiguous: false, reason: `${monthFirst} date${monthFirst === 1 ? ' has' : 's have'} a second number above 12, so the month comes first.`, unreadable }
  // Every value fits both: statements list transactions in date order, so a reading that is in order wins.
  const dmy = sortedness(loose.map((p) => sortKey(p, 'dmy')!).filter((k) => k !== null))
  const mdy = sortedness(loose.map((p) => sortKey(p, 'mdy')!).filter((k) => k !== null))
  if (loose.length >= 4 && dmy >= 0.95 && mdy < 0.8) return { order: 'dmy', ambiguous: false, reason: 'All days are 12 or less; read day first the rows are in date order, month first they are not.', unreadable }
  if (loose.length >= 4 && mdy >= 0.95 && dmy < 0.8) return { order: 'mdy', ambiguous: false, reason: 'All days are 12 or less; read month first the rows are in date order, day first they are not.', unreadable }
  return { order: hint, ambiguous: true, reason: 'Every date could be day first or month first (all numbers are 12 or less). Choose the format.', unreadable }
}
