import { builtin } from './builtin'

/**
 * LINEST, corrected: spill the whole result.
 * Univer marks LINEST as a legacy array function and writes only its first value
 * (the slope) when the formula is entered normally. Excel with dynamic arrays
 * spills slope and intercept (and the statistics rows when asked).
 */
export class Linest extends builtin('LINEST') {
  override returnsLegacyArrayAsScalar = false
}
