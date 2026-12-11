/**
 * FXRATE and FXCONVERT: exchange rates through the app's market-data provider
 * (this app's own functions; Excel has the Currencies data type instead).
 *
 *   =FXRATE(from, to, [date])             units of `to` per unit of `from`
 *   =FXCONVERT(amount, from, to, [date])  amount * FXRATE(from, to, date)
 *
 * Same path as STOCKQUOTE (functions.ts): the worker asks the UI thread, which answers
 * from the workbook's saved market data (SHEET_FINANCE_PLUGIN) or the server's
 * `/api/market/fx`; a rate without a date is the latest one at the time it was first
 * fetched and only changes with Finance > Refresh Market Data. Arguments can be ranges:
 * the result spills, one rate per combination (Excel's broadcasting).
 *
 * Loaded on both threads: no DOM or UI imports.
 */
import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { broadcast, describe, error, ErrorType, FunctionType, isError, number, omitted, toNumber, toText } from '../../functions/helpers'
import { dateArg, failure, lookup, SOURCE } from './functions'
import { type FxRate, normaliseCurrency } from './protocol'

/** The rate for one combination of values, or the error a cell shows. */
function rateOf(fn: BaseFunction, fromValue: BaseValueObject, toValue: BaseValueObject, dateValue: BaseValueObject | null): number | BaseValueObject {
  if (fromValue.isError()) return fromValue
  if (toValue.isError()) return toValue
  const fromText = toText(fromValue)
  if (isError(fromText)) return fromText
  const toCode = toText(toValue)
  if (isError(toCode)) return toCode
  const from = normaliseCurrency(fromText)
  const to = normaliseCurrency(toCode)
  if (!from || !to) return error(ErrorType.VALUE)
  let date: string | null = null
  if (dateValue && !dateValue.isNull()) {
    const iso = dateArg(dateValue)
    if (typeof iso !== 'string') return iso
    date = iso
  }
  // One unit of a currency is one unit of itself, on any day, without asking anyone.
  if (from === to) return 1
  const entry = lookup(fn, { kind: 'fx', from, to, date })
  if (!entry) return error(ErrorType.CONNECT)
  if (entry.state === 'error') return failure(entry)
  return (entry.data as FxRate).rate
}

export class FxRateFunction extends BaseFunction {
  override minParams = 2
  override maxParams = 3

  override calculate(fromArg: FunctionVariantType, toArg: FunctionVariantType, dateArgument?: FunctionVariantType): BaseValueObject {
    const args = omitted(dateArgument) ? [fromArg, toArg] : [fromArg, toArg, dateArgument!]
    return broadcast(args, (from, to, date) => {
      const rate = rateOf(this, from, to, date ?? null)
      return typeof rate === 'number' ? number(rate) : rate
    })
  }
}

export class FxConvert extends BaseFunction {
  override minParams = 3
  override maxParams = 4

  override calculate(amountArg: FunctionVariantType, fromArg: FunctionVariantType, toArg: FunctionVariantType, dateArgument?: FunctionVariantType): BaseValueObject {
    const args = omitted(dateArgument) ? [amountArg, fromArg, toArg] : [amountArg, fromArg, toArg, dateArgument!]
    return broadcast(args, (amountValue, from, to, date) => {
      if (amountValue.isError()) return amountValue
      const amount = amountValue.isNull() ? 0 : toNumber(amountValue)
      if (isError(amount)) return amount
      const rate = rateOf(this, from, to, date ?? null)
      return typeof rate === 'number' ? number(amount * rate) : rate
    })
  }
}

const FX_SOURCE = `${SOURCE.replace('; with none', ', which must support exchange rates; with none')} A rate without a date is the latest one when first fetched. Not an Excel function: exported to .xlsx as its last value.`

export const fxDescriptions = [
  describe(
    'FXRATE',
    FunctionType.Financial,
    'Returns the exchange rate between two currencies: how many units of the second one unit of the first buys (this app\'s own function).',
    [
      ['from', 'A three-letter currency code, such as "USD".', '"USD"'],
      ['to', 'The currency to convert into, such as "EUR".', '"EUR"'],
      ['date', 'The day of the rate. Default: the latest rate. A day without a rate (a weekend) uses the last rate before it.', '"2024-06-28"', 'optional'],
    ],
    `#VALUE! for a code that is not three letters or a malformed date; #N/A for an unknown currency or a day without data. ${FX_SOURCE}`,
  ),
  describe(
    'FXCONVERT',
    FunctionType.Financial,
    'Converts an amount from one currency to another at the exchange rate of a day (this app\'s own function).',
    [
      ['amount', 'The amount in the first currency, or a range of amounts.', 'A2'],
      ['from', 'The currency of the amount, such as "USD".', '"USD"'],
      ['to', 'The currency to convert into, such as "EUR".', '"EUR"'],
      ['date', 'The day of the rate. Default: the latest rate.', 'B2', 'optional'],
    ],
    `amount × FXRATE(from, to, date). ${FX_SOURCE}`,
  ),
]
