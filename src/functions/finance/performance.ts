import type { BaseValueObject } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { normInv, normPdf } from '../../analysis/stats/distributions'
import { blank, error, ErrorType, grid, isError, number, omitted, scalar, toText } from '../helpers'
import { flatten, readOptional, readSeries, type Read } from './args'

/**
 * Performance and risk measures (PERF.*; not Excel functions). Returns are per period
 * (0.01 = 1%) and values are prices or portfolio values, in date order, oldest first.
 * Annualised results use per_year periods a year (default 252, trading days); per_year <= 0
 * is #NUM!.
 *
 *   PERF.VOL(returns, [per_year])                 STDEV.S(returns) * sqrt(per_year)
 *   PERF.SHARPE(returns, [risk_free=0], [per_year])
 *       risk_free is an ANNUAL rate, taken per period as risk_free / per_year; with
 *       x = r - risk_free / per_year: mean(x) / STDEV.S(x) * sqrt(per_year)
 *   PERF.SORTINO(returns, [target=0], [per_year])
 *       target is annual too (target / per_year per period); with x = r - target / per_year:
 *       mean(x) / DD * sqrt(per_year), where the downside deviation DD = sqrt(mean(min(0, x)^2))
 *       is taken over ALL periods (the ones above target count as 0), not just the losing ones
 *   PERF.MAXDRAWDOWN(values)     min over t of value_t / running max - 1, a negative fraction
 *                                (-0.25 = a 25% fall); 0 when values never fall
 *   PERF.DRAWDOWN(values)        spills value_t / running max - 1, one row per input cell
 *                                (blank cells give blank rows, as TA.* do)
 *   PERF.BETA(asset_returns, market_returns)
 *                                sample covariance / sample variance of the market
 *                                (= SLOPE(asset, market)); pairs with a blank on either side are
 *                                skipped; ranges of different sizes are #VALUE!
 *   PERF.VAR(returns, [confidence=0.95], [method="hist"])
 *       a loss, as a POSITIVE number. "hist": -PERCENTILE.INC(returns, 1 - confidence) (Excel's
 *       interpolation between order statistics). "normal": -(mean + NORM.S.INV(1 - confidence)
 *       * STDEV.S).
 *   PERF.CVAR(returns, [confidence=0.95], [method="hist"])
 *       expected shortfall beyond VaR, positive. "hist": minus the mean of the returns at or below
 *       the VaR threshold (-VaR). "normal": -(mean - STDEV.S * phi(z) / (1 - confidence)) with
 *       z = NORM.S.INV(confidence) and phi the standard normal density.
 *
 * Blank cells (and empty text) are skipped; text or booleans are #VALUE!; an error cell is
 * returned. No values at all is #N/A for MAXDRAWDOWN, DRAWDOWN and the "hist" methods; measures
 * built on a sample standard deviation need two values and give #DIV/0! with fewer (as STDEV.S
 * does), as do a zero standard deviation, downside deviation or market variance. confidence must
 * be strictly between 0 and 1 (#NUM!); a method other than "hist" or "normal" (any case) is
 * #VALUE!. A running maximum that is not positive makes the drawdown #NUM!.
 */

const mean = (xs: number[]) => xs.reduce((s, x) => s + x, 0) / xs.length

/** Sample standard deviation (two-pass), or null with fewer than two values. */
function stdevS(xs: number[]): number | null {
  if (xs.length < 2) return null
  const m = mean(xs)
  return Math.sqrt(xs.reduce((s, x) => s + (x - m) ** 2, 0) / (xs.length - 1))
}

/** PERCENTILE.INC: linear interpolation between order statistics at (n - 1) * p. */
export function percentileInc(xs: number[], p: number): number {
  const sorted = [...xs].sort((a, b) => a - b)
  const h = (sorted.length - 1) * p
  const lo = Math.floor(h)
  if (lo + 1 >= sorted.length) return sorted[sorted.length - 1]
  return sorted[lo] + (h - lo) * (sorted[lo + 1] - sorted[lo])
}

export function drawdowns(values: number[]): Array<number | null> {
  let peak = -Infinity
  return values.map((v) => {
    peak = Math.max(peak, v)
    return peak > 0 ? v / peak - 1 : null
  })
}

// --------------------------------------------------------------------------- argument readers

/** The numbers of a series, blanks dropped. */
function readNumbers(arg: BaseValueObject): Read<number[]> {
  const series = readSeries(arg)
  if (isError(series)) return series
  return series.filter((v): v is number => v !== null)
}

function readPerYear(arg: BaseValueObject | undefined): Read<number> {
  const perYear = readOptional(arg, 252)
  if (isError(perYear)) return perYear
  return perYear > 0 ? perYear : error(ErrorType.NUM)
}

type Method = 'hist' | 'normal'

function readTail(confidenceArg: BaseValueObject | undefined, methodArg: BaseValueObject | undefined): Read<{ confidence: number, method: Method }> {
  const confidence = readOptional(confidenceArg, 0.95)
  if (isError(confidence)) return confidence
  if (!(confidence > 0 && confidence < 1)) return error(ErrorType.NUM)
  const text = omitted(methodArg) ? 'hist' : toText(scalar(methodArg))
  if (isError(text)) return text
  const method = text.trim().toLowerCase()
  if (method !== 'hist' && method !== 'normal') return error(ErrorType.VALUE)
  return { confidence, method }
}

const div0 = () => error(ErrorType.DIV_BY_ZERO)

/** Mean over sample stdev of r minus an annual rate taken per period, annualised (Sharpe). */
function sharpe(r: number[], annualRate: number, perYear: number): BaseValueObject {
  const x = r.map((v) => v - annualRate / perYear)
  const sd = stdevS(x)
  if (sd === null || sd === 0) return div0()
  return number((mean(x) / sd) * Math.sqrt(perYear))
}

// --------------------------------------------------------------------------- functions

export class PerfVol extends BaseFunction {
  override minParams = 1
  override maxParams = 2
  override calculate(returns: BaseValueObject, perYearArg?: BaseValueObject) {
    const r = readNumbers(returns)
    if (isError(r)) return r
    const perYear = readPerYear(perYearArg)
    if (isError(perYear)) return perYear
    const sd = stdevS(r)
    return sd === null ? div0() : number(sd * Math.sqrt(perYear))
  }
}

export class PerfSharpe extends BaseFunction {
  override minParams = 1
  override maxParams = 3
  override calculate(returns: BaseValueObject, riskFreeArg?: BaseValueObject, perYearArg?: BaseValueObject) {
    const r = readNumbers(returns)
    if (isError(r)) return r
    const riskFree = readOptional(riskFreeArg, 0)
    if (isError(riskFree)) return riskFree
    const perYear = readPerYear(perYearArg)
    if (isError(perYear)) return perYear
    return sharpe(r, riskFree, perYear)
  }
}

export class PerfSortino extends BaseFunction {
  override minParams = 1
  override maxParams = 3
  override calculate(returns: BaseValueObject, targetArg?: BaseValueObject, perYearArg?: BaseValueObject) {
    const r = readNumbers(returns)
    if (isError(r)) return r
    const target = readOptional(targetArg, 0)
    if (isError(target)) return target
    const perYear = readPerYear(perYearArg)
    if (isError(perYear)) return perYear
    if (r.length === 0) return div0()
    const x = r.map((v) => v - target / perYear)
    const downside = Math.sqrt(x.reduce((s, v) => s + Math.min(0, v) ** 2, 0) / x.length)
    if (downside === 0) return div0()
    return number((mean(x) / downside) * Math.sqrt(perYear))
  }
}

export class PerfMaxDrawdown extends BaseFunction {
  override minParams = 1
  override maxParams = 1
  override calculate(valuesArg: BaseValueObject) {
    const values = readNumbers(valuesArg)
    if (isError(values)) return values
    if (values.length === 0) return error(ErrorType.NA)
    let worst = 0
    for (const d of drawdowns(values)) {
      if (d === null) return error(ErrorType.NUM)
      worst = Math.min(worst, d)
    }
    return number(worst)
  }
}

export class PerfDrawdown extends BaseFunction {
  override minParams = 1
  override maxParams = 1
  override calculate(valuesArg: BaseValueObject) {
    const series = readSeries(valuesArg)
    if (isError(series)) return series
    const values = series.filter((v): v is number => v !== null)
    if (values.length === 0) return error(ErrorType.NA)
    const d = drawdowns(values)
    let next = 0
    return grid(series.map((v) => {
      if (v === null) return [blank()]
      const value = d[next++]
      return [value === null ? error(ErrorType.NUM) : number(value)]
    }))
  }
}

export class PerfBeta extends BaseFunction {
  override minParams = 2
  override maxParams = 2
  override calculate(assetArg: BaseValueObject, marketArg: BaseValueObject) {
    if (flatten(assetArg).length !== flatten(marketArg).length) return error(ErrorType.VALUE)
    const asset = readSeries(assetArg)
    if (isError(asset)) return asset
    const market = readSeries(marketArg)
    if (isError(market)) return market
    const a: number[] = []
    const m: number[] = []
    for (let i = 0; i < asset.length; i++) {
      if (asset[i] === null || market[i] === null) continue
      a.push(asset[i] as number)
      m.push(market[i] as number)
    }
    if (a.length < 2) return div0()
    const ma = mean(a)
    const mm = mean(m)
    let cov = 0
    let variance = 0
    for (let i = 0; i < a.length; i++) {
      cov += (a[i] - ma) * (m[i] - mm)
      variance += (m[i] - mm) ** 2
    }
    // Both sums would be divided by n - 1; the ratio does not need it.
    return variance === 0 ? div0() : number(cov / variance)
  }
}

/** VaR and CVaR, positive losses, or an error. */
function tailLoss(returns: BaseValueObject, confidenceArg: BaseValueObject | undefined, methodArg: BaseValueObject | undefined, shortfall: boolean): BaseValueObject {
  const r = readNumbers(returns)
  if (isError(r)) return r
  const tail = readTail(confidenceArg, methodArg)
  if (isError(tail)) return tail
  const { confidence, method } = tail
  if (method === 'hist') {
    if (r.length === 0) return error(ErrorType.NA)
    const threshold = percentileInc(r, 1 - confidence)
    if (!shortfall) return number(-threshold)
    return number(-mean(r.filter((v) => v <= threshold)))
  }
  const sd = stdevS(r)
  if (sd === null) return div0()
  if (!shortfall) return number(-(mean(r) + normInv(1 - confidence) * sd))
  const z = normInv(confidence)
  return number(-(mean(r) - (sd * normPdf(z)) / (1 - confidence)))
}

export class PerfVar extends BaseFunction {
  override minParams = 1
  override maxParams = 3
  override calculate(returns: BaseValueObject, confidence?: BaseValueObject, method?: BaseValueObject) {
    return tailLoss(returns, confidence, method, false)
  }
}

export class PerfCvar extends BaseFunction {
  override minParams = 1
  override maxParams = 3
  override calculate(returns: BaseValueObject, confidence?: BaseValueObject, method?: BaseValueObject) {
    return tailLoss(returns, confidence, method, true)
  }
}
