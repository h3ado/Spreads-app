/**
 * The phone layout's bottom sheet (the tools that replace the ribbon): where it rests and
 * how it follows a drag. Pure, so the snapping rules are tested without a browser.
 *
 * Three resting heights: `peek` (the handle, the group tabs and one row of buttons, always
 * on screen and taking its own room under the grid), `half` and `full` (both drawn over the
 * grid). Tapping the handle goes peek → half → peek (full → half); Arrow keys on the handle
 * step up and down; Esc goes back to peek; a drag follows the finger and lets go at the
 * nearest height, or at the next one in the direction of a quick flick.
 */
export type SheetSnap = 'peek' | 'half' | 'full'
export const SNAPS: readonly SheetSnap[] = ['peek', 'half', 'full']

export interface SheetMetrics {
  /** Height of the window's visible area (CSS px). */
  viewport: number
  /** Height of the peek state (CSS px). */
  peek: number
  /** Room kept free above the sheet when full (top bar). */
  topReserve: number
}

export interface SheetState {
  snap: SheetSnap
  /** While a drag is going on: the height the sheet follows, else null. */
  dragHeight: number | null
  /** Where the drag started (pointer y) and the height then. */
  dragFrom: { y: number; height: number } | null
}

export type SheetEvent =
  | { type: 'toggle' }
  | { type: 'up' }
  | { type: 'down' }
  | { type: 'escape' }
  | { type: 'set'; snap: SheetSnap }
  | { type: 'dragStart'; y: number }
  | { type: 'dragMove'; y: number }
  /** `velocity` is px/ms, positive upwards (the finger moving up grows the sheet). */
  | { type: 'dragEnd'; y: number; velocity: number }
  | { type: 'dragCancel' }

export const INITIAL_SHEET: SheetState = Object.freeze({ snap: 'peek', dragHeight: null, dragFrom: null }) as SheetState

/** A flick faster than this (px/ms) moves one step in its direction whatever the distance. */
export const FLICK_VELOCITY = 0.5
/** A press on the handle that moves less than this (px) is a tap, not a drag. */
export const TAP_SLOP = 6

/** The resting height of a snap for these metrics (never below peek, never above the window). */
export function heightOf(snap: SheetSnap, metrics: SheetMetrics): number {
  const max = Math.max(metrics.peek, metrics.viewport - metrics.topReserve)
  if (snap === 'peek') return metrics.peek
  if (snap === 'full') return max
  return Math.min(max, Math.max(metrics.peek, Math.round(metrics.viewport * 0.5)))
}

/** The height to draw: the drag height while dragging, else the snap's. */
export function currentHeight(state: SheetState, metrics: SheetMetrics): number {
  return state.dragHeight ?? heightOf(state.snap, metrics)
}

const step = (snap: SheetSnap, by: 1 | -1): SheetSnap => SNAPS[Math.min(SNAPS.length - 1, Math.max(0, SNAPS.indexOf(snap) + by))]

/** The snap nearest a height, or one step on from where the drag started for a flick. */
export function snapFor(height: number, velocity: number, from: SheetSnap, metrics: SheetMetrics): SheetSnap {
  if (Math.abs(velocity) >= FLICK_VELOCITY) {
    // From the height the finger reached, the next snap in the flick's direction.
    const direction = velocity > 0 ? 1 : -1
    const ordered = direction > 0 ? SNAPS : [...SNAPS].reverse()
    const next = ordered.find((snap) => (direction > 0 ? heightOf(snap, metrics) > height + 1 : heightOf(snap, metrics) < height - 1))
    return next ?? step(from, direction)
  }
  let best: SheetSnap = 'peek'
  let distance = Number.POSITIVE_INFINITY
  for (const snap of SNAPS) {
    const d = Math.abs(heightOf(snap, metrics) - height)
    if (d < distance) {
      best = snap
      distance = d
    }
  }
  return best
}

export function sheetReducer(state: SheetState, event: SheetEvent, metrics: SheetMetrics): SheetState {
  const rest = (snap: SheetSnap): SheetState => (snap === state.snap && state.dragHeight === null && state.dragFrom === null ? state : { snap, dragHeight: null, dragFrom: null })
  switch (event.type) {
    case 'toggle':
      return rest(state.snap === 'peek' ? 'half' : state.snap === 'half' ? 'peek' : 'half')
    case 'up':
      return rest(step(state.snap, 1))
    case 'down':
      return rest(step(state.snap, -1))
    case 'escape':
      return rest('peek')
    case 'set':
      return rest(event.snap)
    case 'dragStart':
      return { snap: state.snap, dragHeight: null, dragFrom: { y: event.y, height: currentHeight(state, metrics) } }
    case 'dragMove': {
      if (!state.dragFrom) return state
      const moved = state.dragFrom.y - event.y
      // Below the tap slop it is not a drag yet: the sheet stays where it is.
      if (state.dragHeight === null && Math.abs(moved) < TAP_SLOP) return state
      const height = clampHeight(state.dragFrom.height + moved, metrics)
      return { ...state, dragHeight: height }
    }
    case 'dragEnd': {
      if (!state.dragFrom) return state
      const moved = state.dragFrom.y - event.y
      // A press that never moved is a tap on the handle.
      if (state.dragHeight === null && Math.abs(moved) < TAP_SLOP) return sheetReducer({ ...state, dragFrom: null }, { type: 'toggle' }, metrics)
      const height = clampHeight(state.dragFrom.height + moved, metrics)
      return rest(snapFor(height, event.velocity, state.snap, metrics))
    }
    case 'dragCancel':
      return rest(state.snap)
  }
}

function clampHeight(height: number, metrics: SheetMetrics): number {
  return Math.round(Math.min(heightOf('full', metrics), Math.max(metrics.peek, height)))
}
