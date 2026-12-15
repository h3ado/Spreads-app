import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { normCdf, normPdf } from '../../analysis/stats/distributions'
import { broadcast, error, ErrorType, isError, number, toNumber, toText } from '../helpers'
import { brent } from './solve'

/**
 * Black-Scholes-Merton for European options on an asset with a continuous dividend
 * yield q (0 when left out):
 *
 *   BS.PRICE(type, spot, strike, years, vol, rate, [dividend_yield])
 *   BS.DELTA / BS.GAMMA / BS.VEGA / BS.RHO (same arguments)
 *   BS.THETA(type, spot, strike, years, vol, rate, [dividend_yield], [days_per_year])
 *   BS.IMPLIEDVOL(type, price, spot, strike, years, rate, [dividend_yield])
 *
 * type is "call" or "put" ("c"/"p", any case). Rates, yields and vol are annual and
 * continuously compounded, as decimals (0.05 = 5%); years is the time to expiry.
 * Units: VEGA is per 1 vol point (dPrice/dVol / 100), RHO per 1% of rate (/ 100), THETA
 * per year (dPrice/dt as calendar time passes, usually negative); with days_per_year
 * (e.g. 365 or 252) THETA is per day instead. GAMMA is per unit of spot.
 * spot, strike, years and vol must be > 0 (#NUM!); an unknown type is #VALUE!.
 * IMPLIEDVOL solves BS.PRICE = price with Brent's method for vol in (0, 10]; a price outside
 * the no-arbitrage bounds, or one needing more than 1000% vol, is #NUM!. Not Excel functions.
 */

export type OptionType = 'call' | 'put'

export interface BsInputs {
  type: OptionType
  spot: number
  strike: number
  years: number
  vol: number
  rate: number
  dividend: number
}

function d1d2({ spot, strike, years, vol, rate, dividend }: BsInputs): [number, number] {
  const sd = vol * Math.sqrt(years)
  const d1 = (Math.log(spot / strike) + (rate - dividend + (vol * vol) / 2) * years) / sd
  return [d1, d1 - sd]
}

export function bsPrice(o: BsInputs): number {
  const [d1, d2] = d1d2(o)
  const spotPv = o.spot * Math.exp(-o.dividend * o.years)
  const strikePv = o.strike * Math.exp(-o.rate * o.years)
  return o.type === 'call' ? spotPv * normCdf(d1) - strikePv * normCdf(d2) : strikePv * normCdf(-d2) - spotPv * normCdf(-d1)
}

export function bsDelta(o: BsInputs): number {
  const [d1] = d1d2(o)
  const carry = Math.exp(-o.dividend * o.years)
  return o.type === 'call' ? carry * normCdf(d1) : carry * (normCdf(d1) - 1)
}

export function bsGamma(o: BsInputs): number {
  const [d1] = d1d2(o)
  return (Math.exp(-o.dividend * o.years) * normPdf(d1)) / (o.spot * o.vol * Math.sqrt(o.years))
}

/** Per 1 vol point. */
export function bsVega(o: BsInputs): number {
  const [d1] = d1d2(o)
  return (o.spot * Math.exp(-o.dividend * o.years) * normPdf(d1) * Math.sqrt(o.years)) / 100
}

/** Per year. */
export function bsTheta(o: BsInputs): number {
  const [d1, d2] = d1d2(o)
  const spotPv = o.spot * Math.exp(-o.dividend * o.years)
  const strikePv = o.strike * Math.exp(-o.rate * o.years)
  const decay = -(spotPv * normPdf(d1) * o.vol) / (2 * Math.sqrt(o.years))
  return o.type === 'call'
    ? decay - o.rate * strikePv * normCdf(d2) + o.dividend * spotPv * normCdf(d1)
    : decay + o.rate * strikePv * normCdf(-d2) - o.dividend * spotPv * normCdf(-d1)
}

/** Per 1% of rate. */
export function bsRho(o: BsInputs): number {
  const [, d2] = d1d2(o)
  const strikePv = o.strike * Math.exp(-o.rate * o.years)
  return (o.type === 'call' ? o.years * strikePv * normCdf(d2) : -o.years * strikePv * normCdf(-d2)) / 100
}

/** Implied volatility, or null when the price is outside the no-arbitrage bounds or needs vol > 10. */
export function bsImpliedVol(price: number, o: Omit<BsInputs, 'vol'>): number | null {
  const spotPv = o.spot * Math.exp(-o.dividend * o.years)
  const strikePv = o.strike * Math.exp(-o.rate * o.years)
  const lower = o.type === 'call' ? Math.max(spotPv - strikePv, 0) : Math.max(strikePv - spotPv, 0)
  const upper = o.type === 'call' ? spotPv : strikePv
  if (!(price > lower && price < upper)) return null
  const gap = (vol: number) => bsPrice({ ...o, vol }) - price
  return brent(gap, 1e-9, 10, 1e-15)
}

function readType(value: BaseValueObject): OptionType | BaseValueObject {
  const t = toText(value)
  if (isError(t)) return t
  const key = t.trim().toLowerCase()
  if (key === 'call' || key === 'c') return 'call'
  if (key === 'put' || key === 'p') return 'put'
  return error(ErrorType.VALUE)
}

/** Reads (type, spot, strike, years, vol, rate, [q]) from scalars; an error value when invalid. */
function readInputs(values: BaseValueObject[]): BsInputs | BaseValueObject {
  const type = readType(values[0])
  if (typeof type !== 'string') return type
  const nums: number[] = []
  for (let i = 1; i < 7; i++) {
    const v = values[i] === undefined || values[i].isNull() ? (i === 6 ? 0 : Number.NaN) : toNumber(values[i])
    if (isError(v)) return v
    if (Number.isNaN(v)) return error(ErrorType.VALUE)
    nums.push(v)
  }
  const [spot, strike, years, vol, rate, dividend] = nums
  if (!(spot > 0 && strike > 0 && years > 0 && vol > 0)) return error(ErrorType.NUM)
  return { type, spot, strike, years, vol, rate, dividend }
}

/** A BS.* function of the inputs; array arguments broadcast like Excel's scalar functions. */
function greek(fn: (o: BsInputs) => number) {
  return class extends BaseFunction {
    override minParams = 6
    override maxParams = 7
    override calculate(...args: BaseValueObject[]) {
      const list = args.slice(0, 7) as FunctionVariantType[]
      return broadcast(list, (...values) => {
        const inputs = readInputs(values)
        return 'type' in inputs ? number(fn(inputs as BsInputs)) : (inputs as BaseValueObject)
      })
    }
  }
}

export const BsPrice = greek(bsPrice)
export const BsDelta = greek(bsDelta)
export const BsGamma = greek(bsGamma)
export const BsVega = greek(bsVega)
export const BsRho = greek(bsRho)

export class BsTheta extends BaseFunction {
  override minParams = 6
  override maxParams = 8
  override calculate(...args: BaseValueObject[]) {
    return broadcast(args as FunctionVariantType[], (...values) => {
      const inputs = readInputs(values.slice(0, 7))
      if (!('type' in inputs)) return inputs as BaseValueObject
      const perYear = bsTheta(inputs as BsInputs)
      const daysArg = values[7]
      if (daysArg === undefined || daysArg.isNull()) return number(perYear)
      const days = toNumber(daysArg)
      if (isError(days)) return days
      if (!(days > 0)) return error(ErrorType.NUM)
      return number(perYear / days)
    })
  }
}

export class BsImpliedVol extends BaseFunction {
  override minParams = 6
  override maxParams = 7
  override calculate(...args: BaseValueObject[]) {
    return broadcast(args as FunctionVariantType[], (type, price, spot, strike, years, rate, dividend) => {
      const target = toNumber(price)
      if (isError(target)) return target
      // Reuse the reader with a placeholder vol of 1, which it accepts.
      const inputs = readInputs([type, spot, strike, years, number(1), rate, dividend ?? number(0)])
      if (!('type' in inputs)) return inputs as BaseValueObject
      const vol = bsImpliedVol(target, inputs as BsInputs)
      return vol === null ? error(ErrorType.NUM) : number(vol)
    })
  }
}
