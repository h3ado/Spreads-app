/**
 * The finance model colour convention for inputs: blue type (Finance › Colour by Type, the
 * model builders, EDGAR imports, AI-built models) and, from the builders, a light cream fill.
 * Pure and tiny, so the accessibility rules can use it without loading the finance code.
 */
import type { IStyleData } from '@univerjs/presets'

/** Font colour of an input (typed-in number) in the convention. */
export const INPUT_FONT = '#0000FF'
/** Fill the model builders give input cells. */
export const INPUT_FILL = '#FFF8DC'

const same = (a: unknown, b: string) => typeof a === 'string' && a.trim().toLowerCase() === b.toLowerCase()

/**
 * Whether a cell's style marks it as a model input by the convention: blue type, and no fill
 * or the builders' input fill. A blue cell with any other fill is not (that fill may mean something).
 */
export function isFinanceInputStyle(style: IStyleData | null | undefined): boolean {
  if (!style || !same(style.cl?.rgb, INPUT_FONT)) return false
  const fill = style.bg?.rgb
  return !fill || same(fill, INPUT_FILL)
}
