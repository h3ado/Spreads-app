import type { BaseValueObject, ErrorValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import type { EtsFit, Series } from './ets-model'
import { detectSeasonality, EtsError, fitEts, forecast, forecastDeviation, MAX_SEASONALITY, normalInverse, prepareSeries } from './ets-model'
import { broadcast, cells, describe, error, ErrorType, FunctionType, isError, number, optionalNumber, scalar, toNumber } from './helpers'

/**
 * FORECAST.ETS, FORECAST.ETS.CONFINT, FORECAST.ETS.SEASONALITY and FORECAST.ETS.STAT:
 * forecasting with triple exponential smoothing. The numerical model, and an honest
 * statement of how closely it can match Excel, are in ets-model.ts.
 */

interface Model {
  series: Series
  fit: EtsFit
}

/** Reads a range of numbers. Empty cells are skipped (returned as null); text is #VALUE!. */
function numbers(arg: FunctionVariantType): Array<number | null> | ErrorValueObject {
  const out: Array<number | null> = []
  for (const row of cells(arg)) {
    for (const cell of row) {
      if (cell.isError()) return cell as ErrorValueObject
      if (cell.isNull()) out.push(null)
      else if (cell.isNumber()) out.push(cell.getValue() as number)
      else return error(ErrorType.VALUE)
    }
  }
  return out
}

interface Options {
  /** 1 detects the period, 0 turns seasonality off, anything else is the period. */
  seasonality: number
  fillWithZeros: boolean
  aggregation: number
}

function readOptions(seasonality?: FunctionVariantType, completion?: FunctionVariantType, aggregation?: FunctionVariantType): Options | ErrorValueObject {
  const season = optionalNumber(seasonality, 1)
  if (isError(season)) return season
  const fill = optionalNumber(completion, 1)
  if (isError(fill)) return fill
  const combine = optionalNumber(aggregation, 1)
  if (isError(combine)) return combine
  if (!Number.isInteger(season) || season < 0 || season > MAX_SEASONALITY) return error(ErrorType.NUM)
  if (fill !== 0 && fill !== 1) return error(ErrorType.NUM)
  if (!Number.isInteger(combine) || combine < 1 || combine > 7) return error(ErrorType.NUM)
  return { seasonality: season, fillWithZeros: fill === 0, aggregation: combine }
}

function errorFor(problem: unknown): ErrorValueObject {
  if (problem instanceof EtsError) return error(problem.code === 'na' ? ErrorType.NA : problem.code === 'value' ? ErrorType.VALUE : ErrorType.NUM)
  throw problem
}

function readSeries(values: FunctionVariantType, timeline: FunctionVariantType, options: Options): Series | ErrorValueObject {
  const y = numbers(values)
  if (isError(y)) return y
  const t = numbers(timeline)
  if (isError(t)) return t
  if (y.length !== t.length) return error(ErrorType.NA)
  // A row with no value or no date is a point that was never recorded; data completion fills it.
  const kept = y.map((_, i) => i).filter((i) => y[i] !== null && t[i] !== null)
  try {
    return prepareSeries(kept.map((i) => y[i]!), kept.map((i) => t[i]!), options.fillWithZeros, options.aggregation)
  } catch (problem) {
    return errorFor(problem)
  }
}

// A forecast column calls FORECAST.ETS once per row with the same history, and fitting is the
// costly part, so the last few fits are kept. Keyed on the prepared series, compared exactly.
const CACHE_SIZE = 8
const fitCache: Array<{ values: number[]; seasonality: number; fit: EtsFit }> = []

function fitSeries(series: Series, seasonality: number): EtsFit {
  const hit = fitCache.find((entry) => (
    entry.seasonality === seasonality
    && entry.values.length === series.values.length
    && entry.values.every((value, i) => value === series.values[i])
  ))
  if (hit) return hit.fit
  const period = seasonality === 1 ? detectSeasonality(series.values) : seasonality
  const fit = fitEts(series.values, period)
  fitCache.unshift({ values: series.values, seasonality, fit })
  fitCache.length = Math.min(fitCache.length, CACHE_SIZE)
  return fit
}

function buildModel(values: FunctionVariantType, timeline: FunctionVariantType, options: Options): Model | ErrorValueObject {
  const series = readSeries(values, timeline, options)
  if (isError(series)) return series
  return { series, fit: fitSeries(series, options.seasonality) }
}

/** Grid steps from the last historical point to `target`; #NUM! when the target lies before it. */
function stepsAhead(model: Model, target: BaseValueObject): number | ErrorValueObject {
  const time = toNumber(target)
  if (isError(time)) return time
  const steps = model.series.position(time) - (model.series.values.length - 1)
  // Tolerate rounding in the timeline arithmetic at the boundary.
  if (steps < -1e-9) return error(ErrorType.NUM)
  return Math.max(steps, 0)
}

export class ForecastEts extends BaseFunction {
  override minParams = 3
  override maxParams = 6

  override calculate(
    targetDate: BaseValueObject,
    values: BaseValueObject,
    timeline: BaseValueObject,
    seasonality?: BaseValueObject,
    dataCompletion?: BaseValueObject,
    aggregation?: BaseValueObject,
  ): BaseValueObject {
    const options = readOptions(seasonality, dataCompletion, aggregation)
    if (isError(options)) return options
    const model = buildModel(values, timeline, options)
    if (isError(model)) return model
    return broadcast([targetDate], (target) => {
      const steps = stepsAhead(model, target)
      return isError(steps) ? steps : number(forecast(model.fit, steps))
    })
  }
}

export class ForecastEtsConfint extends BaseFunction {
  override minParams = 3
  override maxParams = 7

  override calculate(
    targetDate: BaseValueObject,
    values: BaseValueObject,
    timeline: BaseValueObject,
    confidenceLevel?: BaseValueObject,
    seasonality?: BaseValueObject,
    dataCompletion?: BaseValueObject,
    aggregation?: BaseValueObject,
  ): BaseValueObject {
    const confidence = optionalNumber(confidenceLevel, 0.95)
    if (isError(confidence)) return confidence
    if (confidence <= 0 || confidence >= 1) return error(ErrorType.NUM)
    const options = readOptions(seasonality, dataCompletion, aggregation)
    if (isError(options)) return options
    const model = buildModel(values, timeline, options)
    if (isError(model)) return model
    const z = normalInverse((1 + confidence) / 2)
    return broadcast([targetDate], (target) => {
      const steps = stepsAhead(model, target)
      return isError(steps) ? steps : number(z * forecastDeviation(model.fit, steps))
    })
  }
}

export class ForecastEtsSeasonality extends BaseFunction {
  override minParams = 2
  override maxParams = 4

  override calculate(values: BaseValueObject, timeline: BaseValueObject, dataCompletion?: BaseValueObject, aggregation?: BaseValueObject): BaseValueObject {
    const options = readOptions(undefined, dataCompletion, aggregation)
    if (isError(options)) return options
    const series = readSeries(values, timeline, options)
    if (isError(series)) return series
    return number(detectSeasonality(series.values))
  }
}

export class ForecastEtsStat extends BaseFunction {
  override minParams = 3
  override maxParams = 6

  override calculate(
    values: BaseValueObject,
    timeline: BaseValueObject,
    statisticType: BaseValueObject,
    seasonality?: BaseValueObject,
    dataCompletion?: BaseValueObject,
    aggregation?: BaseValueObject,
  ): BaseValueObject {
    const options = readOptions(seasonality, dataCompletion, aggregation)
    if (isError(options)) return options
    const model = buildModel(values, timeline, options)
    if (isError(model)) return model
    const { fit, series } = model
    return broadcast([statisticType], (cell) => {
      const type = toNumber(scalar(cell))
      if (isError(type)) return type
      switch (type) {
        case 1: return number(fit.alpha)
        case 2: return number(fit.beta)
        case 3: return number(fit.gamma)
        case 4: return fit.mase === null ? error(ErrorType.DIV_BY_ZERO) : number(fit.mase)
        case 5: return number(fit.smape)
        case 6: return number(fit.mae)
        case 7: return number(fit.rmse)
        case 8: return number(series.step)
        default: return error(ErrorType.NUM)
      }
    })
  }
}

const VALUES = ['values', 'The historical values to forecast from.', 'B2:B25'] as const
const TIMELINE = ['timeline', 'The dates or numbers each value belongs to, with a constant step between them. Up to 30% of the points may be missing.', 'A2:A25'] as const
const SEASONALITY = ['seasonality', 'Length of the seasonal pattern. 1 (default) detects it, 0 means none, up to 8760.', '1', 'optional'] as const
const COMPLETION = ['data_completion', '1 (default) fills missing points from their neighbours, 0 treats them as zeros.', '1', 'optional'] as const
const AGGREGATION = ['aggregation', 'How to combine values with the same timestamp: 1 AVERAGE (default), 2 COUNT, 3 COUNTA, 4 MAX, 5 MEDIAN, 6 MIN, 7 SUM.', '1', 'optional'] as const
const APPROXIMATE = ' Excel does not publish how it chooses the smoothing weights, so results on noisy data are close to Excel\'s, not identical.'

export const forecastEtsDescriptions = [
  describe(
    'FORECAST.ETS',
    FunctionType.Statistical,
    'Forecasts a future value from history, using exponential triple smoothing (AAA).',
    [['target_date', 'The point in time to forecast. It must not be earlier than the end of the timeline.', 'A26'], [...VALUES], [...TIMELINE], [...SEASONALITY], [...COMPLETION], [...AGGREGATION]],
    `Returns a future value based on existing (historical) values by using the AAA version of the Exponential Smoothing (ETS) algorithm.${APPROXIMATE}`,
  ),
  describe(
    'FORECAST.ETS.CONFINT',
    FunctionType.Statistical,
    'Returns a confidence interval for a FORECAST.ETS forecast.',
    [['target_date', 'The point in time that was forecast.', 'A26'], [...VALUES], [...TIMELINE], ['confidence_level', 'Between 0 and 1, exclusive (default 0.95).', '0.95', 'optional'], [...SEASONALITY], [...COMPLETION], [...AGGREGATION]],
    `Returns the half-width of the confidence interval around the forecast: the forecast plus or minus this value.${APPROXIMATE}`,
  ),
  describe(
    'FORECAST.ETS.SEASONALITY',
    FunctionType.Statistical,
    'Returns the length of the repetitive pattern detected in a time series.',
    [[...VALUES], [...TIMELINE], [...COMPLETION], [...AGGREGATION]],
    'Returns the length of the repetitive pattern detected in the time series, or 1 when there is none.',
  ),
  describe(
    'FORECAST.ETS.STAT',
    FunctionType.Statistical,
    'Returns a statistic of the FORECAST.ETS model.',
    [[...VALUES], [...TIMELINE], ['statistic_type', '1 Alpha, 2 Beta, 3 Gamma, 4 MASE, 5 SMAPE, 6 MAE, 7 RMSE, 8 step size detected.', '1'], [...SEASONALITY], [...COMPLETION], [...AGGREGATION]],
    `Returns a statistical value as a result of time series forecasting.${APPROXIMATE}`,
  ),
]
