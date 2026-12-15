import type { BaseValueObject, ErrorValueObject } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { couponTimes } from '../coupons'
import { broadcast, error, ErrorType, isError, number, toNumber } from '../helpers'
import { readDate } from './args'

/**
 * BOND.CONVEXITY(settlement, maturity, coupon, yld, frequency, [basis]): the convexity of a
 * bond paying 100 at maturity, on the same coupon times and periodic compounding as this
 * app's DURATION and MDURATION (src/functions/coupons.ts):
 *
 *   C = 1/(P f^2) * sum_k CF_k * t_k (t_k + 1) / (1 + y/f)^(t_k + 2)
 *
 * with t_k the periods from settlement to coupon k and P = sum_k CF_k / (1 + y/f)^t_k (the
 * dirty price). It is (1/P) d2P/dy2, so a yield change dy moves the price by about
 * P * (-MDURATION * dy + C/2 * dy^2). Arguments are checked as DURATION checks them
 * (#NUM! for coupon or yld < 0, frequency not 1/2/4, basis outside 0-4, settlement on or
 * after maturity). Not an Excel function.
 */
export function bondConvexity(settlement: number, maturity: number, coupon: number, yld: number, frequency: number, basis: number): number {
  const times = couponTimes(settlement, maturity, frequency, basis)
  const v = 1 + yld / frequency
  const c = (coupon * 100) / frequency
  let price = 0
  let curvature = 0
  times.forEach((t, i) => {
    const flow = c + (i === times.length - 1 ? 100 : 0)
    price += flow / v ** t
    curvature += (flow * t * (t + 1)) / v ** (t + 2)
  })
  return curvature / (price * frequency * frequency)
}

export class BondConvexity extends BaseFunction {
  override minParams = 5
  override maxParams = 6
  override calculate(...args: BaseValueObject[]) {
    return broadcast(args, (settlementArg, maturityArg, couponArg, yldArg, frequencyArg, basisArg) => {
      const settlement = readDate(settlementArg)
      const maturity = readDate(maturityArg)
      const nums = [couponArg, yldArg, frequencyArg].map(toNumber)
      const basis = basisArg === undefined || basisArg.isNull() ? 0 : toNumber(basisArg)
      const bad = [settlement, maturity, ...nums, basis].find(isError)
      if (bad) return bad as ErrorValueObject
      const [coupon, yld, f] = nums as number[]
      const frequency = Math.trunc(f)
      const b = Math.trunc(basis as number)
      if (coupon < 0 || yld < 0 || ![1, 2, 4].includes(frequency) || b < 0 || b > 4 || (settlement as number) >= (maturity as number)) return error(ErrorType.NUM)
      return number(bondConvexity(settlement as number, maturity as number, coupon, yld, frequency, b))
    })
  }
}
