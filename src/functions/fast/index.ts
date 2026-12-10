import type { BaseFunction, IFunctionNames } from '@univerjs/preset-sheets-core'
import type { Ctor } from '@univerjs/presets'
import { Averageif, Averageifs, Countif, Countifs, Maxifs, Minifs, Sumif, Sumifs } from './ifs'
import { Hlookup, Match, Vlookup, Xlookup, Xmatch } from './lookups'

/**
 * Faster conditional aggregates and exact-match lookups over large ranges
 * (docs/recalc-performance.md, "Fast lookups"). Each class extends Univer's own function and
 * changes only how matching cells are found; anything unusual goes to the stock code.
 * `VITE_FAST_LOOKUPS=off` (dev server) or `createHeadlessEngine({ fast: false })` leaves them out.
 */
export const fastFunctions: Array<[Ctor<BaseFunction>, IFunctionNames]> = [
  [Sumifs, 'SUMIFS'],
  [Countifs, 'COUNTIFS'],
  [Averageifs, 'AVERAGEIFS'],
  [Maxifs, 'MAXIFS'],
  [Minifs, 'MINIFS'],
  [Sumif, 'SUMIF'],
  [Countif, 'COUNTIF'],
  [Averageif, 'AVERAGEIF'],
  [Xlookup, 'XLOOKUP'],
  [Xmatch, 'XMATCH'],
  [Match, 'MATCH'],
  [Vlookup, 'VLOOKUP'],
  [Hlookup, 'HLOOKUP'],
]

export { fastStats, fastTuning } from './pass-cache'
