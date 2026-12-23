/**
 * Cell indent (Home › Increase/Decrease Indent). Excel stores it as `alignment/@indent`, a count
 * of steps from the side the text is aligned to; Univer has no indent, so it is kept as cell
 * padding on that side: Univer's own 2 px plus INDENT_PX per step. Pure; shared by the ribbon
 * commands (./index.ts) and the xlsx converter (src/io/xlsx/styles.ts).
 */
export const INDENT_PX = 9
export const MAX_INDENT = 15
/** Univer's default cell padding (its DEFAULT_PADDING_DATA). */
export const BASE_PADDING = { t: 0, b: 2, l: 2, r: 2 } as const

export interface Padding { t?: number; b?: number; l?: number; r?: number }
/** Loose on purpose: Univer's own style type marks these fields as possibly void. */
interface Indented { pd?: Padding | null | void; ht?: number | null | void }

/** Univer's HorizontalAlign.RIGHT. */
const RIGHT = 3

/** Indent steps of a cell style (0 for none). */
export function indentOf(style: Indented | null | undefined): number {
  const pd = style?.pd
  if (!pd) return 0
  const extra = Math.max((pd.l ?? BASE_PADDING.l) - BASE_PADDING.l, (pd.r ?? BASE_PADDING.r) - BASE_PADDING.r)
  return Math.max(0, Math.min(MAX_INDENT, Math.round(extra / INDENT_PX)))
}

/** The padding for `level` indent steps: on the right for right-aligned cells, else on the left. Null clears it. */
export function indentPadding(level: number, horizontal?: number | null | void): Required<Padding> | null {
  const steps = Math.max(0, Math.min(MAX_INDENT, Math.round(level)))
  if (!steps) return null
  const px = steps * INDENT_PX
  return horizontal === RIGHT ? { ...BASE_PADDING, r: BASE_PADDING.r + px } : { ...BASE_PADDING, l: BASE_PADDING.l + px }
}
