/**
 * Smooth zoom: the maths, kept pure for tests (tests/univer/zoom-maths.test.ts). The Univer glue
 * is ./smooth-zoom.ts.
 *
 * Univer added a fixed slice of the ratio per wheel event and rounded to whole percents, with the
 * top-left cell held still. A pinch sends dozens of tiny events a second, so the grid shook, moved
 * in uneven steps and slid away from under the pointer. Here a gesture multiplies the zoom (the
 * same finger travel feels the same at 50% and at 300%), events are gathered into one change per
 * frame, a mouse wheel notch eases to its target, and the point under the pointer stays put.
 */
export const MIN_ZOOM = 0.1
export const MAX_ZOOM = 4
/** A wheel event smaller than this is a trackpad pinch or glide; larger is a mouse wheel notch. */
const NOTCH = 40

export const clampZoom = (zoom: number): number => Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, zoom))

/** Wheel delta in pixels, whatever unit the device reports. */
export function wheelPixels(event: { deltaX: number; deltaY: number; deltaMode: number }): number {
  const delta = Math.abs(event.deltaY) >= Math.abs(event.deltaX) ? event.deltaY : event.deltaX
  return delta * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? 800 : 1)
}

/** True for a mouse wheel notch (eased), false for a pinch (followed directly). */
export const isNotch = (pixels: number): boolean => Math.abs(pixels) >= NOTCH

/** The zoom a wheel event asks for, from the zoom already aimed at. */
export function zoomTarget(target: number, pixels: number): number {
  if (!Number.isFinite(pixels) || pixels === 0) return clampZoom(target)
  // A pinch: 1% of zoom per pixel, at most 12% an event. A notch (about 100 px): 10%, at most 30%.
  const step = isNotch(pixels) ? Math.max(-0.3, Math.min(0.3, -pixels * 0.001)) : Math.max(-0.12, Math.min(0.12, -pixels * 0.01))
  return clampZoom(target * Math.exp(step))
}

/** One frame of easing towards the target; lands exactly once it is close. */
export function easeZoom(current: number, target: number): number {
  const next = current + (target - current) * 0.35
  return Math.abs(target - next) < 0.004 ? target : next
}

/** Where a gesture comes to rest: whole percents, and exactly 100% when it ends within 3% of it. */
export function restZoom(zoom: number): number {
  const rounded = Math.round(clampZoom(zoom) * 100) / 100
  return Math.abs(rounded - 1) < 0.031 ? 1 : rounded
}

export interface AxisView {
  /** Sheet pixels (unzoomed) scrolled past, measured from the sheet's first row or column. */
  scroll: number
  /** Unzoomed size of the header plus any frozen rows or columns: the part of the screen that does not scroll. */
  fixed: number
  /** Sheet pixel where the scrolling part starts (0, or the end of the frozen rows or columns). */
  origin: number
}

/** The sheet pixel under a pointer `pointer` screen pixels from the canvas edge, or null over the header or a frozen pane. */
export function pointUnder(view: AxisView, pointer: number, zoom: number): number | null {
  const past = pointer / zoom - view.fixed
  return past < 0 ? null : view.scroll + past
}

/** The scroll that puts sheet pixel `point` back under the pointer at a new zoom. */
export function scrollFor(view: AxisView, pointer: number, point: number, zoom: number): number {
  return Math.max(view.origin, point - (pointer / zoom - view.fixed))
}

/** A scroll position as Univer stores it: the first row or column in view and the offset into it. */
export function scrollIndex(ends: ArrayLike<number>, scroll: number): { index: number; offset: number } {
  let low = 0
  let high = ends.length - 1
  while (low < high) {
    const mid = (low + high) >> 1
    if (ends[mid] > scroll) high = mid
    else low = mid + 1
  }
  const start = low > 0 ? ends[low - 1] : 0
  return { index: low, offset: Math.max(0, scroll - start) }
}
