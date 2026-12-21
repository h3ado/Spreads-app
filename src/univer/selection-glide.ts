/**
 * The selection rectangle glides to its new cells (rules and maths in ./glide.ts).
 *
 * Univer 1.6.3's SelectionControl can already animate a move (`updateRangeBySelectionWithCoord(…,
 * animate)`: it draws `_animatedRange` instead of the model while a frame loop runs, and the fill
 * handle, borders and header highlight follow it), but nothing passes `animate`. Two prototype
 * patches, no fork:
 *   - `updateRangeBySelectionWithCoord` passes `animate` when ./glide.ts `shouldGlide` says so
 *     (Animations on, not the phone layout, not while dragging, not a held key's repeat, not a
 *     burst of moves, not a jump of more than 25 rows/columns, same sheet);
 *   - `_animateMove` runs our curve and duration (`glideAt`), retargeting from wherever the
 *     rectangle is drawn when a new move arrives (Univer passes that as `from`).
 * The selection model and commands are untouched: only where the rectangle is drawn for ~120 ms.
 * If Univer's private methods change, the patch does not install and selections simply jump.
 */
import { requestNewFrame, SelectionControl } from '@univerjs/preset-sheets-core'
import { keyRepeating, pointerDragging, watchMotion } from '../app/motion'
import { glideAt, shouldGlide, type GlideRange, type GlideRect } from './glide'

const PATCHED = Symbol.for('spreads.selection-glide')

interface Shape {
  evented: boolean
}

interface ControlLike {
  getRange(): GlideRange
  selectionShapeGroup: { getObjects(): Shape[] }
  _animatedRange: (GlideRange & Record<string, unknown>) | null
  _moveAnimationFrame: number
  _restoreMoveEvents: (() => void) | null
  _stopMoveAnimation(): void
  _updateLayoutOfSelectionControl(): void
  _updateControlCoord(): void
}

type Update = (this: ControlLike, selection: { rangeWithCoord: GlideRange; primaryWithCoord?: unknown }, skeleton?: object, animate?: boolean) => void

/** Per rectangle: the sheet layout it was last drawn on and when it last changed cells. */
const seen = new WeakMap<object, { skeleton: object | undefined; at: number }>()
/** The rectangle last moved, for the e2e check (`window.__glide` in dev). */
let lastControl: ControlLike | null = null

/** Animations on and the desktop layout (App.tsx sets data-reduce-motion for the switch and the system setting). */
export function glideEnabled(root: HTMLElement = document.documentElement): boolean {
  return !root.hasAttribute('data-reduce-motion') && root.dataset.layout !== 'phone'
}

export function installSelectionGlide(): void {
  const proto = SelectionControl.prototype as unknown as ControlLike & { updateRangeBySelectionWithCoord: Update; _animateMove(from: GlideRange): void; [PATCHED]?: boolean }
  if (proto[PATCHED]) return
  const needed = ['updateRangeBySelectionWithCoord', '_animateMove', '_stopMoveAnimation', '_updateLayoutOfSelectionControl', '_updateControlCoord', 'getRange'] as const
  if (needed.some((name) => typeof (proto as unknown as Record<string, unknown>)[name] !== 'function')) return
  const original = proto.updateRangeBySelectionWithCoord

  proto.updateRangeBySelectionWithCoord = function (selection, skeleton, animate) {
    let glide = !!animate
    try {
      const now = performance.now()
      const to = selection?.rangeWithCoord
      const last = seen.get(this)
      // Where the rectangle is drawn now: mid-glide, that is where the next glide starts.
      const from = last ? (this._animatedRange ?? this.getRange()) : null
      const changed = !!to && !!from && (from.startRow !== to.startRow || from.endRow !== to.endRow || from.startColumn !== to.startColumn || from.endColumn !== to.endColumn)
      if (!glide && to) {
        glide = shouldGlide({
          enabled: glideEnabled(),
          from,
          to,
          // Univer passes the sheet's layout when it redraws for a sheet switch; a new layout is another sheet.
          sameSheet: !skeleton || !last?.skeleton || last.skeleton === skeleton,
          sinceLast: last ? now - last.at : Infinity,
          dragging: pointerDragging(),
          keyRepeat: keyRepeating(),
        })
      }
      seen.set(this, { skeleton: skeleton ?? last?.skeleton, at: changed || !last ? now : last.at })
      if (changed || !lastControl) lastControl = this
    } catch {
      glide = false
    }
    original.call(this, selection, skeleton, glide)
  }

  proto._animateMove = function (from) {
    const target = this.getRange()
    const started = performance.now()
    const evented = this.selectionShapeGroup.getObjects().filter((shape) => shape.evented)
    // The border cannot be grabbed (to move cells) while it is still sliding.
    evented.forEach((shape) => (shape.evented = false))
    this._restoreMoveEvents = () => evented.forEach((shape) => (shape.evented = true))
    const draw = (rect: GlideRect | null) => {
      this._animatedRange = rect ? { ...target, ...rect } : null
      this._updateLayoutOfSelectionControl()
      this._updateControlCoord()
    }
    draw(from)
    const frame = () => {
      const { rect, done } = glideAt(from, target, performance.now() - started)
      if (done) {
        this._stopMoveAnimation()
        draw(null)
        return
      }
      draw(rect)
      this._moveAnimationFrame = requestNewFrame(frame)
    }
    this._moveAnimationFrame = requestNewFrame(frame)
  }
  proto[PATCHED] = true
  watchMotion()

  if (import.meta.env.DEV) {
    ;(window as unknown as { __glide?: unknown }).__glide = {
      /** Where the active rectangle is drawn now and where it is going (sheet coordinates). */
      box: () => {
        const c = lastControl
        if (!c) return null
        const target = c.getRange()
        const drawn = c._animatedRange ?? target
        return { drawn: { startX: drawn.startX, startY: drawn.startY, endX: drawn.endX, endY: drawn.endY }, target: { startX: target.startX, startY: target.startY, endX: target.endX, endY: target.endY }, gliding: !!c._animatedRange }
      },
    }
  }
}
