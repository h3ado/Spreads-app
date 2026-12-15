/**
 * FUNDAMENTAL: one figure from a company's financial statements or market values, through the
 * app's market-data provider (this app's own function).
 *
 *   =FUNDAMENTAL(ticker, field, [period], [fiscal_year])
 *
 * Same path as STOCKQUOTE (functions.ts): the worker asks the UI thread, which answers from the
 * workbook's saved market data (SHEET_FINANCE_PLUGIN) or the server's `/api/market/fundamental`.
 * Answers are kept until Finance > Refresh Market Data. Any argument can be a range: the result
 * spills, one value per combination.
 *
 * Loaded on both threads: no DOM or UI imports.
 */
import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { broadcast, describe, error, ErrorType, FunctionType, isError, number, omitted, toNumber, toText } from '../../functions/helpers'
import { failure, lookup, SOURCE } from './functions'
import { FUNDAMENTAL_FIELDS, type Fundamental, fundamentalField, fundamentalPeriod, normaliseSymbol } from './protocol'

function valueOf(fn: BaseFunction, tickerValue: BaseValueObject, fieldValue: BaseValueObject, periodValue: BaseValueObject | undefined, yearValue: BaseValueObject | undefined): BaseValueObject {
  for (const value of [tickerValue, fieldValue, periodValue, yearValue]) if (value?.isError()) return value
  const tickerText = toText(tickerValue)
  if (isError(tickerText)) return tickerText
  const symbol = normaliseSymbol(tickerText)
  const fieldText = toText(fieldValue)
  if (isError(fieldText)) return fieldText
  const field = fundamentalField(fieldText)
  if (!symbol || !field) return error(ErrorType.VALUE)
  let period = fundamentalPeriod('')
  if (periodValue && !periodValue.isNull()) {
    const text = toText(periodValue)
    if (isError(text)) return text
    period = fundamentalPeriod(text)
  }
  if (!period) return error(ErrorType.VALUE)
  let fiscalYear: number | null = null
  if (yearValue && !yearValue.isNull()) {
    const year = toNumber(yearValue)
    if (isError(year)) return year
    if (!Number.isInteger(year) || year < 1900 || year > 2200 || period === 'ttm') return error(ErrorType.VALUE)
    fiscalYear = year
  }
  const entry = lookup(fn, { kind: 'fundamental', symbol, field, period, fiscalYear })
  if (!entry) return error(ErrorType.CONNECT)
  if (entry.state === 'error') return failure(entry)
  return number((entry.data as Fundamental).value)
}

export class FundamentalFunction extends BaseFunction {
  override minParams = 2
  override maxParams = 4

  override calculate(ticker: FunctionVariantType, field: FunctionVariantType, period?: FunctionVariantType, fiscalYear?: FunctionVariantType): BaseValueObject {
    const args = [ticker, field]
    const hasYear = !omitted(fiscalYear)
    if (!omitted(period) || hasYear) args.push(period!)
    if (hasYear) args.push(fiscalYear!)
    return broadcast(args, (t, f, p, y) => valueOf(this, t, f, omitted(period) ? undefined : p, y))
  }
}

export const fundamentalDescription = describe(
  'FUNDAMENTAL',
  FunctionType.Financial,
  'Returns a figure from a company\'s financial statements or market values, such as revenue or P/E (this app\'s own function).',
  [
    ['ticker', 'A ticker symbol in double quotes, such as "MSFT".', '"MSFT"'],
    ['field', `One of ${FUNDAMENTAL_FIELDS.map((f) => `"${f}"`).join(', ')}.`, '"revenue"'],
    ['period', '"annual" (default), "quarter" or "ttm" (trailing twelve months).', '"annual"', 'optional'],
    ['fiscal_year', 'The fiscal year (the year it ends in). Default: the latest. Not with "ttm".', '2024', 'optional'],
  ],
  `#VALUE! for an unknown field or period, or a fiscal year with "ttm"; #N/A when the provider has no such figure. Market values (market_cap, pe, ev, ev_ebitda) are current values with most providers. Not an Excel function: exported to .xlsx as its last value. ${SOURCE}`,
)
