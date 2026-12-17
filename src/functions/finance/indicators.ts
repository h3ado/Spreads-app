import type { BaseValueObject } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { blank, error, ErrorType, grid, isError, number, omitted, scalar, toBoolean } from '../helpers'
import { flatten, readOptional, readPeriods, readSeries } from './args'

/**
 * Technical indicators (TA.*; not Excel functions). Prices are a range or array in date
 * order, OLDEST FIRST (STOCKHISTORY's default order).
 *
 *   TA.RETURNS(prices, [log=FALSE])      p_t / p_{t-1} - 1, or ln(p_t / p_{t-1}) with log TRUE
 *   TA.SMA(prices, n)                    mean of the last n prices
 *   TA.EMA(prices, n)                    alpha = 2 / (n + 1), SEEDED WITH THE SMA of the first n
 *                                        prices (the first value is at the n-th price), then
 *                                        e_t = alpha * p_t + (1 - alpha) * e_{t-1}
 *   TA.RSI(prices, [n=14])               Wilder: the first average gain/loss is the simple mean
 *                                        of the first n changes, then avg = (avg * (n-1) + x) / n;
 *                                        RSI = 100 - 100 / (1 + avg gain / avg loss), and 100
 *                                        when the average loss is 0 (flat prices included)
 *   TA.MACD(prices, [fast=12], [slow=26], [signal=9])
 *                                        3 columns: line = EMA(fast) - EMA(slow); signal = EMA
 *                                        (signal) of the line, seeded with the SMA of the first
 *                                        `signal` line values; histogram = line - signal
 *   TA.BOLLINGER(prices, [n=20], [k=2])  3 columns: middle = SMA(n), upper/lower = middle +/- k
 *                                        times the POPULATION standard deviation of the window
 *                                        (divide by n, the usual convention); k < 0 is #NUM!
 *   TA.ATR(high, low, close, [n=14])     true range max(H - L, |H - C_prev|, |L - C_prev|); the
 *                                        first row has no previous close, so its TR is H - L and
 *                                        it counts. The first ATR is the simple mean of the first
 *                                        n TRs, then Wilder: atr = (atr * (n-1) + tr) / n.
 *
 * Every result is ONE OUTPUT ROW PER INPUT CELL (a 2-D range is read row by row), so it lines
 * up next to the prices. Blank cells (and empty text) are skipped by the maths and give a
 * blank row; warm-up rows give #N/A, so a series too short for n gives #N/A on every row.
 * A range with no numbers at all is a single #N/A. Text or booleans in a series are #VALUE!;
 * an error cell is returned. n is truncated to a whole number; n < 1 is #NUM!. ATR's three
 * ranges must have the same number of cells (#VALUE!); a row where any of the three is blank
 * is skipped. A previous price of 0 makes that row's return #DIV/0!, and a log return of a
 * non-positive ratio #NUM!.
 */

/** One indicator value: a number, null for a warm-up row (#N/A), or an error. */
type Value = number | null | BaseValueObject
const NA = () => error(ErrorType.NA)

function cellOf(value: Value): BaseValueObject {
  if (value === null) return NA()
  return typeof value === 'number' ? number(value) : value
}

/**
 * Runs `compute` on the numbers of a series and lays its rows back on the input's cells:
 * blank cells give a row of blanks `width` wide.
 */
function aligned(series: Array<number | null>, width: number, compute: (values: number[]) => Value[][]): BaseValueObject {
  const values = series.filter((v): v is number => v !== null)
  if (values.length === 0) return NA()
  const rows = compute(values)
  let next = 0
  return grid(series.map((v) => (v === null ? Array.from({ length: width }, blank) : rows[next++].map(cellOf))))
}

const one = (values: Value[]): Value[][] => values.map((v) => [v])

// --------------------------------------------------------------------------- pure maths

export function returnSeries(p: number[], log: boolean): Value[] {
  return p.map((price, t) => {
    if (t === 0) return null
    const previous = p[t - 1]
    if (previous === 0) return error(ErrorType.DIV_BY_ZERO)
    const ratio = price / previous
    if (!log) return ratio - 1
    return ratio > 0 ? Math.log(ratio) : error(ErrorType.NUM)
  })
}

export function sma(p: number[], n: number): Array<number | null> {
  return p.map((_, t) => {
    if (t < n - 1) return null
    let sum = 0
    for (let i = t - n + 1; i <= t; i++) sum += p[i]
    return sum / n
  })
}

export function ema(p: number[], n: number): Array<number | null> {
  const alpha = 2 / (n + 1)
  const out: Array<number | null> = []
  let e = 0
  for (let t = 0; t < p.length; t++) {
    if (t < n - 1) {
      out.push(null)
      continue
    }
    if (t === n - 1) {
      let sum = 0
      for (let i = 0; i < n; i++) sum += p[i]
      e = sum / n
    } else {
      e = alpha * p[t] + (1 - alpha) * e
    }
    out.push(e)
  }
  return out
}

/** Wilder's smoothing of xs: the first value at index n - 1 is the simple mean of the first n. */
function wilder(xs: number[], n: number): Array<number | null> {
  const out: Array<number | null> = xs.map(() => null)
  if (xs.length < n) return out
  let avg = 0
  for (let i = 0; i < n; i++) avg += xs[i]
  avg /= n
  out[n - 1] = avg
  for (let i = n; i < xs.length; i++) {
    avg = (avg * (n - 1) + xs[i]) / n
    out[i] = avg
  }
  return out
}

export function rsi(p: number[], n: number): Array<number | null> {
  const gains: number[] = []
  const losses: number[] = []
  for (let t = 1; t < p.length; t++) {
    const change = p[t] - p[t - 1]
    gains.push(Math.max(change, 0))
    losses.push(Math.max(-change, 0))
  }
  const g = wilder(gains, n)
  const l = wilder(losses, n)
  return p.map((_, t) => {
    if (t === 0) return null
    const ag = g[t - 1]
    const al = l[t - 1]
    if (ag === null || al === null) return null
    return al === 0 ? 100 : 100 - 100 / (1 + ag / al)
  })
}

export function macd(p: number[], fast: number, slow: number, signal: number): Value[][] {
  const ef = ema(p, fast)
  const es = ema(p, slow)
  const line = p.map((_, t) => (ef[t] === null || es[t] === null ? null : (ef[t] as number) - (es[t] as number)))
  const known = line.filter((v): v is number => v !== null)
  const signalOfKnown = ema(known, signal)
  const offset = line.length - known.length // line values are null only at the start
  return line.map((value, t) => {
    const s = t >= offset ? signalOfKnown[t - offset] : null
    return [value, s, value === null || s === null ? null : value - s]
  })
}

export function bollinger(p: number[], n: number, k: number): Value[][] {
  const middle = sma(p, n)
  return p.map((_, t) => {
    const m = middle[t]
    if (m === null) return [null, null, null]
    let squares = 0
    for (let i = t - n + 1; i <= t; i++) squares += (p[i] - m) ** 2
    const sd = Math.sqrt(squares / n)
    return [m, m + k * sd, m - k * sd]
  })
}

export function atr(high: number[], low: number[], close: number[], n: number): Array<number | null> {
  const tr = high.map((h, t) => {
    const range = h - low[t]
    if (t === 0) return range
    const previous = close[t - 1]
    return Math.max(range, Math.abs(h - previous), Math.abs(low[t] - previous))
  })
  return wilder(tr, n)
}

// --------------------------------------------------------------------------- functions

export class TaReturns extends BaseFunction {
  override minParams = 1
  override maxParams = 2
  override calculate(prices: BaseValueObject, logArg?: BaseValueObject) {
    const series = readSeries(prices)
    if (isError(series)) return series
    const log = omitted(logArg) ? false : toBoolean(scalar(logArg))
    if (isError(log)) return log
    return aligned(series, 1, (p) => one(returnSeries(p, log)))
  }
}

export class TaSma extends BaseFunction {
  override minParams = 2
  override maxParams = 2
  override calculate(prices: BaseValueObject, periods: BaseValueObject) {
    const series = readSeries(prices)
    if (isError(series)) return series
    const n = readPeriods(periods)
    if (isError(n)) return n
    return aligned(series, 1, (p) => one(sma(p, n)))
  }
}

export class TaEma extends BaseFunction {
  override minParams = 2
  override maxParams = 2
  override calculate(prices: BaseValueObject, periods: BaseValueObject) {
    const series = readSeries(prices)
    if (isError(series)) return series
    const n = readPeriods(periods)
    if (isError(n)) return n
    return aligned(series, 1, (p) => one(ema(p, n)))
  }
}

export class TaRsi extends BaseFunction {
  override minParams = 1
  override maxParams = 2
  override calculate(prices: BaseValueObject, periods?: BaseValueObject) {
    const series = readSeries(prices)
    if (isError(series)) return series
    const n = readPeriods(periods, 14)
    if (isError(n)) return n
    return aligned(series, 1, (p) => one(rsi(p, n)))
  }
}

export class TaMacd extends BaseFunction {
  override minParams = 1
  override maxParams = 4
  override calculate(prices: BaseValueObject, fastArg?: BaseValueObject, slowArg?: BaseValueObject, signalArg?: BaseValueObject) {
    const series = readSeries(prices)
    if (isError(series)) return series
    const fast = readPeriods(fastArg, 12)
    if (isError(fast)) return fast
    const slow = readPeriods(slowArg, 26)
    if (isError(slow)) return slow
    const signal = readPeriods(signalArg, 9)
    if (isError(signal)) return signal
    return aligned(series, 3, (p) => macd(p, fast, slow, signal))
  }
}

export class TaBollinger extends BaseFunction {
  override minParams = 1
  override maxParams = 3
  override calculate(prices: BaseValueObject, periods?: BaseValueObject, width?: BaseValueObject) {
    const series = readSeries(prices)
    if (isError(series)) return series
    const n = readPeriods(periods, 20)
    if (isError(n)) return n
    const k = readOptional(width, 2)
    if (isError(k)) return k
    if (k < 0) return error(ErrorType.NUM)
    return aligned(series, 3, (p) => bollinger(p, n, k))
  }
}

export class TaAtr extends BaseFunction {
  override minParams = 3
  override maxParams = 4
  override calculate(highArg: BaseValueObject, lowArg: BaseValueObject, closeArg: BaseValueObject, periods?: BaseValueObject) {
    const size = flatten(highArg).length
    if (flatten(lowArg).length !== size || flatten(closeArg).length !== size) return error(ErrorType.VALUE)
    const high = readSeries(highArg)
    if (isError(high)) return high
    const low = readSeries(lowArg)
    if (isError(low)) return low
    const close = readSeries(closeArg)
    if (isError(close)) return close
    const n = readPeriods(periods, 14)
    if (isError(n)) return n
    // A row counts only when all three prices are there; its index then picks the low and close.
    const rows = high.map((h, i) => (h === null || low[i] === null || close[i] === null ? null : i))
    return aligned(rows, 1, (indices) => one(atr(
      indices.map((i) => high[i] as number),
      indices.map((i) => low[i] as number),
      indices.map((i) => close[i] as number),
      n,
    )))
  }
}
