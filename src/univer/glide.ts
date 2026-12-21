/**
 * Selection glide: the maths and the rules, kept pure for tests (tests/univer/glide.test.ts).
 * The Univer glue is ./selection-glide.ts.
 *
 * When the active selection moves (click, arrow keys, Tab/Enter, Shift+arrow), its rectangle slides
 * from where it was drawn to the new cells over GLIDE_MS with an ease-out curve, as in recent Excel.
 * A move that arrives mid-glide starts from wherever the rectangle is drawn at that moment
 * (retargeting), so nothing jumps back. Display only: the selection itself changes at once.
 */

/** How long a glide takes. */
export const GLIDE_MS = 120
/** A move further than this many rows or columns (Ctrl+arrow, Ctrl+A, the Name Box) jumps instead. */
export const GLIDE_MAX_CELLS = 25
/** Moves closer together than this (a burst of keys) jump: the rectangle keeps up with the keyboard. */
export const GLIDE_FAST_MS = 40

/** A selection rectangle in sheet coordinates, with the cells it covers. */
export interface GlideRange {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
  startX: number
  startY: number
  endX: number
  endY: number
}

export type GlideRect = Pick<GlideRange, 'startX' | 'startY' | 'endX' | 'endY'>

/** Ease-out (cubic): quick start, gentle landing. */
export function easeOut(t: number): number {
  const p = Math.min(1, Math.max(0, t))
  return 1 - (1 - p) ** 3
}

/** Where the rectangle is drawn `elapsed` ms into a glide from `from` to `to`; `done` once it has landed. */
export function glideAt(from: GlideRect, to: GlideRect, elapsed: number, duration = GLIDE_MS): { rect: GlideRect; done: boolean } {
  if (elapsed >= duration || duration <= 0) return { rect: pick(to), done: true }
  const e = easeOut(elapsed / duration)
  const mix = (a: number, b: number) => a + (b - a) * e
  return {
    rect: { startX: mix(from.startX, to.startX), startY: mix(from.startY, to.startY), endX: mix(from.endX, to.endX), endY: mix(from.endY, to.endY) },
    done: false,
  }
}

function pick(r: GlideRect): GlideRect {
  return { startX: r.startX, startY: r.startY, endX: r.endX, endY: r.endY }
}

/** What is known about a selection change when it is drawn. */
export interface GlideInput {
  /** Animations on (the Animations switch and the system's reduced-motion), and not the phone layout. */
  enabled: boolean
  /** The cells the rectangle covered, or null for a new rectangle. */
  from: GlideRange | null
  to: GlideRange
  /** The same sheet as the last time this rectangle was drawn. */
  sameSheet: boolean
  /** ms since this rectangle last changed cells. */
  sinceLast: number
  /** The pointer is held and has moved (selecting by dragging, or a drag in progress). */
  dragging: boolean
  /** The change comes from a held-down key's auto-repeat. */
  keyRepeat: boolean
}

/** Whether a selection change glides; otherwise the rectangle jumps to its new place. */
export function shouldGlide(input: GlideInput): boolean {
  const { from, to } = input
  if (!input.enabled || !from || !input.sameSheet || input.dragging || input.keyRepeat) return false
  if (input.sinceLast < GLIDE_FAST_MS) return false
  // A new rectangle has nowhere to come from.
  if (!(from.endX > from.startX && from.endY > from.startY)) return false
  if (from.startRow === to.startRow && from.endRow === to.endRow && from.startColumn === to.startColumn && from.endColumn === to.endColumn) return false
  return cellDistance(from, to) <= GLIDE_MAX_CELLS
}

/** The furthest any edge of the selection moved, in rows or columns. */
export function cellDistance(a: GlideRange, b: GlideRange): number {
  return Math.max(
    Math.abs(a.startRow - b.startRow),
    Math.abs(a.endRow - b.endRow),
    Math.abs(a.startColumn - b.startColumn),
    Math.abs(a.endColumn - b.endColumn),
  )
}
