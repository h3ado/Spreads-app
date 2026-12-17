import type { BaseValueObject, ErrorValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { cells, error, ErrorType, isError, omitted, scalar, toNumber } from '../helpers'

/** Argument readers shared by the app's finance functions (src/functions/finance). */

export type Read<T> = T | ErrorValueObject

/** A number argument (Excel's coercion of a typed value; a range gives its first cell). */
export function readNumber(arg: FunctionVariantType | undefined): Read<number> {
  return toNumber(scalar(arg))
}

/** An optional number argument; left out or empty gives the fallback. */
export function readOptional(arg: FunctionVariantType | undefined, fallback: number): Read<number> {
  return omitted(arg) || scalar(arg).isNull() ? fallback : readNumber(arg)
}

const MS_PER_DAY = 86_400_000
const EPOCH = Date.UTC(1899, 11, 30)

/** Date text Excel would read in an English locale: 2024-03-31, 3/31/2024, 31-Mar-2024 are tried in turn. */
function parseDateText(text: string): number | null {
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(text)
  const us = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/.exec(text)
  let y: number, m: number, d: number
  if (iso) [y, m, d] = [Number(iso[1]), Number(iso[2]), Number(iso[3])]
  else if (us) [m, d, y] = [Number(us[1]), Number(us[2]), Number(us[3])]
  else return null
  if (y < 100) y += y < 30 ? 2000 : 1900
  const time = Date.UTC(y, m - 1, d)
  const back = new Date(time)
  if (back.getUTCMonth() !== m - 1 || back.getUTCDate() !== d) return null
  return Math.round((time - EPOCH) / MS_PER_DAY)
}

/** A date argument as a whole serial number (time of day dropped, as Excel does); negative dates are #NUM!. */
export function readDate(arg: FunctionVariantType | undefined): Read<number> {
  const cell = scalar(arg)
  if (cell.isError()) return cell as ErrorValueObject
  if (cell.isString()) {
    const parsed = parseDateText(String(cell.getValue()).trim())
    if (parsed !== null) return parsed
  }
  const n = toNumber(cell)
  if (isError(n)) return n
  if (n < 0) return error(ErrorType.NUM)
  return Math.floor(n)
}

/** A text argument (numbers as written). */
export function readText(arg: FunctionVariantType | undefined): Read<string> {
  const cell = scalar(arg)
  if (cell.isError()) return cell as ErrorValueObject
  if (cell.isNull()) return ''
  return String(cell.getValue())
}

/** Every cell of a range or array, row by row. */
export function flatten(arg: FunctionVariantType): BaseValueObject[] {
  return cells(arg).flat()
}

/** Dates from a holidays range: blanks (and empty text) skipped, numbers truncated, anything else #VALUE!. */
export function readHolidays(arg: FunctionVariantType | undefined): Read<Set<number>> {
  const out = new Set<number>()
  if (omitted(arg)) return out
  for (const cell of flatten(arg!)) {
    if (cell.isNull() || (cell.isString() && String(cell.getValue()).trim() === '')) continue
    if (cell.isError()) return cell as ErrorValueObject
    const n = readDate(cell)
    if (isError(n)) return error(ErrorType.VALUE)
    out.add(n)
  }
  return out
}

/** The first error in a list of reads, if any. */
export function firstError(...values: unknown[]): ErrorValueObject | null {
  for (const v of values) if (isError(v)) return v
  return null
}

/**
 * A price or return series, cell by cell in order (a 2-D range row by row): numbers, or null
 * for a blank cell (empty text counts as blank). Text and booleans are #VALUE!; an error cell
 * is returned as is.
 */
export function readSeries(arg: FunctionVariantType): Read<Array<number | null>> {
  const out: Array<number | null> = []
  for (const cell of flatten(arg)) {
    if (cell.isError()) return cell as ErrorValueObject
    if (cell.isNull() || (cell.isString() && String(cell.getValue()) === '')) out.push(null)
    else if (cell.isNumber()) out.push(cell.getValue() as number)
    else return error(ErrorType.VALUE)
  }
  return out
}

/** A whole-number period count, truncated; below 1 is #NUM!. */
export function readPeriods(arg: FunctionVariantType | undefined, fallback?: number): Read<number> {
  const n = fallback === undefined ? readNumber(arg) : readOptional(arg, fallback)
  if (isError(n)) return n
  const whole = Math.trunc(n)
  return whole >= 1 ? whole : error(ErrorType.NUM)
}
