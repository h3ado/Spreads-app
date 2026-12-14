/**
 * Touch on the grid in the phone layout.
 *
 * Univer 1.6.3's desktop sheets UI (the one this app runs) reads touches as a mouse: a
 * one-finger drag selects cells instead of scrolling, there is no pinch zoom, and a long
 * press does nothing useful. Univer also ships a separate mobile sheets UI
 * (`UniverSheetsMobileUIPlugin` with touch scrolling, pinch zoom and long-press menus), but
 * it replaces the whole desktop UI plugin, its ribbon and menus, so it cannot be switched
 * on and off live and the app's 30-odd features would lose their buttons. So the desktop
 * UI stays, and this layer sits in front of its canvas:
 *
 * - one finger drags scroll the sheet (Univer's own relative-scroll command), with a short
 *   glide afterwards unless reduced motion is on;
 * - a tap is replayed to the canvas as a mouse click, so Univer selects the cell (and picks
 *   drawings) exactly as it does for a click; in "select range" mode a tap extends the
 *   selection (shift-click) and a drag is replayed as a mouse drag;
 * - a double tap opens the phone cell editor, a long press (500 ms) the cell actions sheet;
 * - two fingers pinch-zoom the sheet (50–200 %).
 *
 * Only touches that start on the grid's canvas are taken; floating objects (charts,
 * slicers, form controls) are their own DOM and keep their touches. Mouse and pen input
 * pass straight through, so a tablet with a mouse in the phone layout still works.
 */
import type { FUniver } from '@univerjs/presets'

export interface GestureHost {
  /** The element Univer's grid lives in. */
  container: HTMLElement
  api: FUniver
  /** Taps extend the selection and drags select (the bottom sheet's "Select range"). */
  rangeMode(): boolean
  onDoubleTap(): void
  onLongPress(point: { x: number; y: number }): void
  /** Animations off: no glide after a flick. */
  reduceMotion(): boolean
}

/** Finger travel (CSS px) under which a touch is still a tap. */
export const TAP_SLOP = 10
export const LONG_PRESS_MS = 500
export const DOUBLE_TAP_MS = 320
export const DOUBLE_TAP_DISTANCE = 30
export const MIN_ZOOM = 0.5
export const MAX_ZOOM = 2

/** The zoom for a pinch: the start zoom scaled by the fingers' spread, clamped, in 5 % steps. */
export function pinchZoom(startZoom: number, startDistance: number, distance: number): number {
  if (!(startDistance > 0) || !(distance > 0)) return startZoom
  const raw = startZoom * (distance / startDistance)
  return Math.round(Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, raw)) * 20) / 20
}

interface Point {
  x: number
  y: number
}

interface Touch extends Point {
  id: number
  startX: number
  startY: number
  t: number
}

type Mode = 'idle' | 'press' | 'pan' | 'pinch' | 'select' | 'held'

const distance = (a: Point, b: Point) => Math.hypot(a.x - b.x, a.y - b.y)

export function installGestures(host: GestureHost): () => void {
  const touches = new Map<number, Touch>()
  let mode: Mode = 'idle'
  let canvas: HTMLCanvasElement | null = null
  let longPress: ReturnType<typeof setTimeout> | null = null
  let lastTap: { x: number; y: number; t: number } | null = null
  let pinch: { distance: number; zoom: number } | null = null
  let velocity = { x: 0, y: 0 }
  let lastMove = 0
  let glide: number | null = null

  const sheet = () => host.api.getActiveWorkbook()?.getActiveSheet() as unknown as { getZoom?(): number; zoom?(ratio: number): unknown } | undefined
  const zoomNow = () => sheet()?.getZoom?.() ?? 1

  const isGridCanvas = (target: EventTarget | null): target is HTMLCanvasElement =>
    target instanceof HTMLCanvasElement && host.container.contains(target) && target.id.startsWith('univer-sheet-main-canvas')

  /** A mouse event replayed to the canvas, so Univer handles it as it handles a click or drag. */
  const replay = (type: 'pointerdown' | 'pointermove' | 'pointerup', point: Point, shift = false, pressed = type === 'pointerdown') => {
    if (!canvas) return
    const init: PointerEventInit = {
      bubbles: true, cancelable: true, composed: true, clientX: point.x, clientY: point.y, screenX: point.x, screenY: point.y,
      pointerId: 1, pointerType: 'mouse', isPrimary: true, button: type === 'pointermove' ? -1 : 0, buttons: pressed ? 1 : 0, shiftKey: shift,
    }
    canvas.dispatchEvent(new PointerEvent(type, init))
  }

  const cancelLongPress = () => {
    if (longPress !== null) clearTimeout(longPress)
    longPress = null
  }

  const stopGlide = () => {
    if (glide !== null) cancelAnimationFrame(glide)
    glide = null
  }

  const scrollBy = (dx: number, dy: number) => {
    const zoom = zoomNow() || 1
    // Univer's own relative scroll: the finger moving down shows rows above.
    void host.api.executeCommand('sheet.command.set-scroll-relative', { offsetX: -dx / zoom, offsetY: -dy / zoom })
  }

  const startGlide = () => {
    if (host.reduceMotion()) return
    let { x, y } = velocity
    let last = performance.now()
    const frame = (now: number) => {
      const dt = Math.min(48, now - last)
      last = now
      x *= Math.pow(0.95, dt / 16)
      y *= Math.pow(0.95, dt / 16)
      if (Math.hypot(x, y) < 0.03) {
        glide = null
        return
      }
      scrollBy(x * dt, y * dt)
      glide = requestAnimationFrame(frame)
    }
    if (Math.hypot(x, y) > 0.25) glide = requestAnimationFrame(frame)
  }

  const onDown = (event: PointerEvent) => {
    if (!isGridCanvas(event.target)) {
      // A press anywhere else (a button, a dialog) ends any double tap.
      if (event.isTrusted) lastTap = null
      return
    }
    if (event.pointerType !== 'touch') return
    event.stopImmediatePropagation()
    event.preventDefault()
    canvas = event.target
    stopGlide()
    touches.set(event.pointerId, { id: event.pointerId, x: event.clientX, y: event.clientY, startX: event.clientX, startY: event.clientY, t: event.timeStamp })
    if (touches.size === 2) {
      cancelLongPress()
      if (mode === 'select') {
        const first = [...touches.values()][0]
        replay('pointerup', first)
      }
      const [a, b] = [...touches.values()]
      pinch = { distance: distance(a, b), zoom: zoomNow() }
      mode = 'pinch'
      return
    }
    if (touches.size > 2) return
    mode = 'press'
    velocity = { x: 0, y: 0 }
    lastMove = event.timeStamp
    const point = { x: event.clientX, y: event.clientY }
    longPress = setTimeout(() => {
      longPress = null
      if (mode !== 'press') return
      mode = 'held'
      // The cell under the finger becomes the selection unless it is already inside it.
      if (!insideSelection(point)) {
        replay('pointerdown', point)
        replay('pointerup', point)
      }
      host.onLongPress(point)
    }, LONG_PRESS_MS)
  }

  /**
   * The cell under a point: a hover is replayed to the canvas and Univer's own hit test
   * answers through its CellPointerMove event (synchronously), so zoom, scroll, frozen
   * panes and hidden rows are all accounted for.
   */
  const cellAt = (point: Point): { row: number; column: number } | null => {
    let cell: { row: number; column: number } | null = null
    const sub = host.api.addEvent(host.api.Event.CellPointerMove, (params) => {
      cell = { row: params.row, column: params.column }
    })
    try {
      replay('pointermove', point)
    } finally {
      sub.dispose()
    }
    return cell
  }

  /** Whether a point is inside the current selection (a long press on it keeps the selection). */
  const insideSelection = (point: Point): boolean => {
    try {
      const range = host.api.getActiveWorkbook()?.getActiveSheet().getActiveRange()
      const cell = cellAt(point)
      if (!range || !cell) return false
      return cell.row >= range.getRow() && cell.row < range.getRow() + range.getHeight() && cell.column >= range.getColumn() && cell.column < range.getColumn() + range.getWidth()
    } catch {
      return false
    }
  }

  const onMove = (event: PointerEvent) => {
    const touch = touches.get(event.pointerId)
    if (event.pointerType !== 'touch' || !touch) return
    event.stopImmediatePropagation()
    event.preventDefault()
    const dx = event.clientX - touch.x
    const dy = event.clientY - touch.y
    touch.x = event.clientX
    touch.y = event.clientY
    if (mode === 'pinch' && pinch && touches.size >= 2) {
      const [a, b] = [...touches.values()]
      const next = pinchZoom(pinch.zoom, pinch.distance, distance(a, b))
      if (Math.abs(next - zoomNow()) >= 0.05) sheet()?.zoom?.(next)
      return
    }
    if (mode === 'press' && Math.hypot(touch.x - touch.startX, touch.y - touch.startY) > TAP_SLOP) {
      cancelLongPress()
      if (host.rangeMode()) {
        mode = 'select'
        replay('pointermove', { x: touch.startX, y: touch.startY })
        replay('pointerdown', { x: touch.startX, y: touch.startY })
      } else mode = 'pan'
    }
    if (mode === 'select') {
      replay('pointermove', touch, false, true)
    } else if (mode === 'pan') {
      // Mostly vertical or mostly horizontal drags keep to their axis, like a list.
      const lockX = Math.abs(dy) > Math.abs(dx) * 2
      const lockY = Math.abs(dx) > Math.abs(dy) * 2
      const mx = lockX ? 0 : dx
      const my = lockY ? 0 : dy
      scrollBy(mx, my)
      const dt = Math.max(1, event.timeStamp - lastMove)
      lastMove = event.timeStamp
      velocity = { x: velocity.x * 0.6 + (mx / dt) * 0.4, y: velocity.y * 0.6 + (my / dt) * 0.4 }
    }
  }

  const onUp = (event: PointerEvent) => {
    const touch = touches.get(event.pointerId)
    if (event.pointerType !== 'touch' || !touch) return
    event.stopImmediatePropagation()
    event.preventDefault()
    touches.delete(event.pointerId)
    cancelLongPress()
    if (event.type === 'pointercancel') {
      if (mode === 'select') replay('pointerup', touch)
      if (!touches.size) mode = 'idle'
      return
    }
    if (mode === 'pinch') {
      if (!touches.size) {
        mode = 'idle'
        pinch = null
      }
      return
    }
    if (touches.size) return
    const point = { x: touch.x, y: touch.y }
    const was = mode
    mode = 'idle'
    if (was === 'select') {
      replay('pointerup', point)
      return
    }
    if (was === 'pan') {
      // A glide only for a finger still moving when it lifted.
      if (event.timeStamp - lastMove < 80) startGlide()
      return
    }
    if (was !== 'press') return
    const now = event.timeStamp
    // A second quick tap on the cell the first one selected.
    if (lastTap && now - lastTap.t < DOUBLE_TAP_MS && distance(lastTap, point) < DOUBLE_TAP_DISTANCE && insideSelection(point)) {
      lastTap = null
      host.onDoubleTap()
      return
    }
    lastTap = { ...point, t: now }
    const shift = host.rangeMode()
    // A mouse is always moved to where it clicks; Univer keeps the last position.
    replay('pointermove', point, shift)
    replay('pointerdown', point, shift)
    replay('pointerup', point, shift)
  }

  // Univer's own context menu (desktop) would open on a long press in some browsers.
  const onContextMenu = (event: Event) => {
    if (!isGridCanvas(event.target)) return
    if ((event as PointerEvent).pointerType === 'mouse') return
    event.preventDefault()
    event.stopImmediatePropagation()
  }
  // No page scroll, browser zoom or emulated mouse events from touches on the grid.
  const onTouch = (event: TouchEvent) => {
    if (isGridCanvas(event.target)) event.preventDefault()
  }

  window.addEventListener('pointerdown', onDown, true)
  window.addEventListener('pointermove', onMove, true)
  window.addEventListener('pointerup', onUp, true)
  window.addEventListener('pointercancel', onUp, true)
  window.addEventListener('contextmenu', onContextMenu, true)
  host.container.addEventListener('touchstart', onTouch, { capture: true, passive: false })
  host.container.addEventListener('touchmove', onTouch, { capture: true, passive: false })
  return () => {
    cancelLongPress()
    stopGlide()
    window.removeEventListener('pointerdown', onDown, true)
    window.removeEventListener('pointermove', onMove, true)
    window.removeEventListener('pointerup', onUp, true)
    window.removeEventListener('pointercancel', onUp, true)
    window.removeEventListener('contextmenu', onContextMenu, true)
    host.container.removeEventListener('touchstart', onTouch, { capture: true })
    host.container.removeEventListener('touchmove', onTouch, { capture: true })
  }
}
