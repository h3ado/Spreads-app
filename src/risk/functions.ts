/**
 * RISK.NORMAL, RISK.LOGNORMAL, RISK.TRIANGULAR, RISK.UNIFORM, RISK.PERT and
 * RISK.DISCRETE: distributions written straight into a model's formulas.
 *
 * In an ordinary recalculation each returns its distribution's mean, so the
 * sheet is deterministic and stable. During a Monte Carlo trial (see
 * context.ts) each returns a draw. Excel has no such functions: xlsx export
 * writes their cells as values (src/io/xlsx/risk.ts).
 *
 * Registered on both threads through src/functions/index.ts; no DOM imports.
 */
import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { cells, describe, error, ErrorType, FunctionType, isError, number, scalar, toNumber } from '../functions/helpers'
import { riskUniform } from './context'
import { type Distribution, distributionMean, distributionProblem, sample } from './distributions'

interface RefInfo {
  _subUnitId?: string
  _row: number
  _column: number
}

abstract class RiskFunction extends BaseFunction {
  protected abstract read(args: FunctionVariantType[]): Distribution | BaseValueObject

  override calculate(...args: FunctionVariantType[]): BaseValueObject {
    const d = this.read(args)
    if (!('kind' in d)) return d
    if (distributionProblem(d)) return error(ErrorType.NUM)
    const { _subUnitId, _row, _column } = this as unknown as RefInfo
    const u = riskUniform(_subUnitId, _row, _column)
    return number(u === null ? distributionMean(d) : sample(d, u))
  }

  /** Numeric scalar arguments, or the first error among them. */
  protected numbers(args: FunctionVariantType[]): number[] | BaseValueObject {
    const out: number[] = []
    for (const arg of args) {
      const value = toNumber(scalar(arg))
      if (isError(value)) return value
      out.push(value)
    }
    return out
  }
}

function make(kind: 'normal' | 'lognormal' | 'uniform' | 'triangular' | 'pert', count: number) {
  return class extends RiskFunction {
    override minParams = count
    override maxParams = count
    protected read(args: FunctionVariantType[]): Distribution | BaseValueObject {
      const n = this.numbers(args)
      if (!Array.isArray(n)) return n
      switch (kind) {
        case 'normal':
        case 'lognormal':
          return { kind, mean: n[0], sd: n[1] }
        case 'uniform':
          return { kind, min: n[0], max: n[1] }
        default:
          return { kind, min: n[0], mode: n[1], max: n[2] }
      }
    }
  }
}

export const RiskNormal = make('normal', 2)
export const RiskLognormal = make('lognormal', 2)
export const RiskUniform = make('uniform', 2)
export const RiskTriangular = make('triangular', 3)
export const RiskPert = make('pert', 3)

export class RiskDiscrete extends RiskFunction {
  override minParams = 2
  override maxParams = 2
  protected read(args: FunctionVariantType[]): Distribution | BaseValueObject {
    const flat = (arg: FunctionVariantType) => {
      const out: number[] = []
      for (const row of cells(arg)) {
        for (const cell of row) {
          if (cell.isNull()) continue
          const value = toNumber(cell)
          if (isError(value)) return value
          out.push(value)
        }
      }
      return out
    }
    const values = flat(args[0])
    if (!Array.isArray(values)) return values
    const probabilities = flat(args[1])
    if (!Array.isArray(probabilities)) return probabilities
    return { kind: 'discrete', values, probabilities }
  }
}

/** Every RISK function name, for detection in formulas and the xlsx report. */
export const RISK_FUNCTION_NAMES = ['RISK.NORMAL', 'RISK.LOGNORMAL', 'RISK.TRIANGULAR', 'RISK.UNIFORM', 'RISK.PERT', 'RISK.DISCRETE'] as const

/** Whether formula text calls a RISK function. */
export function usesRiskFunction(formula: string | null | undefined): boolean {
  return !!formula && /\bRISK\.(NORMAL|LOGNORMAL|TRIANGULAR|UNIFORM|PERT|DISCRETE)\s*\(/i.test(formula)
}

export const riskFunctions = [
  [RiskNormal, 'RISK.NORMAL'],
  [RiskLognormal, 'RISK.LOGNORMAL'],
  [RiskTriangular, 'RISK.TRIANGULAR'],
  [RiskUniform, 'RISK.UNIFORM'],
  [RiskPert, 'RISK.PERT'],
  [RiskDiscrete, 'RISK.DISCRETE'],
] as const

const note = 'Returns the mean in a normal recalculation; draws a value in each Monte Carlo trial (Data › What-If Analysis › Monte Carlo).'

export const riskDescriptions = [
  describe('RISK.NORMAL', FunctionType.Statistical, 'A normally distributed uncertain value.', [
    ['mean', 'The mean of the distribution.', '100'],
    ['standard_dev', 'The standard deviation (0 or more).', '15'],
  ], `A normally distributed uncertain value. ${note}`),
  describe('RISK.LOGNORMAL', FunctionType.Statistical, 'A lognormally distributed uncertain value.', [
    ['mean', 'The mean of the distribution itself (greater than 0).', '100'],
    ['standard_dev', 'The standard deviation of the distribution itself.', '20'],
  ], `A lognormally distributed uncertain value, given by its own mean and standard deviation. ${note}`),
  describe('RISK.TRIANGULAR', FunctionType.Statistical, 'An uncertain value with a triangular distribution.', [
    ['min', 'The smallest possible value.', '80'],
    ['most_likely', 'The most likely value.', '100'],
    ['max', 'The largest possible value.', '130'],
  ], `An uncertain value with a triangular distribution. ${note}`),
  describe('RISK.UNIFORM', FunctionType.Statistical, 'An uncertain value equally likely anywhere between two bounds.', [
    ['min', 'The lower bound.', '0'],
    ['max', 'The upper bound.', '1'],
  ], `An uncertain value equally likely anywhere between min and max. ${note}`),
  describe('RISK.PERT', FunctionType.Statistical, 'An uncertain value with a PERT (beta) distribution.', [
    ['min', 'The smallest possible value.', '80'],
    ['most_likely', 'The most likely value.', '100'],
    ['max', 'The largest possible value.', '130'],
  ], `An uncertain value with a PERT distribution (a beta distribution with mean (min + 4·most likely + max)/6). ${note}`),
  describe('RISK.DISCRETE', FunctionType.Statistical, 'An uncertain value taken from a list with given probabilities.', [
    ['values', 'The possible values (a range or array).', '{1,2,3}'],
    ['probabilities', 'The probability of each value; they are scaled to add up to 1.', '{0.2,0.5,0.3}'],
  ], `An uncertain value taken from a list with given probabilities. ${note}`),
]
