/**
 * When the file bar shows with "Auto-hide file bar" on. Pure state and timing, so it can be
 * tested with fake timers; the app shell (App.tsx) feeds it pointer, focus and popup events
 * and draws the bar from `visible`.
 *
 * The bar shows while any of these holds:
 * - the setting is off;
 * - the pointer reached the hot zone at the top edge, or is over the bar, and has not been
 *   away from both for `hideDelay` ms;
 * - something inside the bar has keyboard focus (Tab into it);
 * - a menu inside the bar is open (Export);
 * - it was opened with the touch handle (until the next press outside it).
 */
export interface AutoHideTimers {
  set(callback: () => void, ms: number): unknown
  clear(handle: unknown): void
}

export interface AutoHideOptions {
  /** How long the bar stays after the pointer leaves it (ms). */
  hideDelay?: number
  /** Height of the band at the top edge that brings the bar in (px). */
  hotZone?: number
  timers?: AutoHideTimers
}

const realTimers: AutoHideTimers = {
  set: (callback, ms) => setTimeout(callback, ms),
  clear: (handle) => clearTimeout(handle as ReturnType<typeof setTimeout>),
}

export class AutoHideBar {
  readonly hideDelay: number
  readonly hotZone: number
  private readonly timers: AutoHideTimers
  private enabled = false
  /** Brought in by the pointer, and not yet timed out. */
  private hovered = false
  private timer: unknown = null
  private focused = false
  private popupOpen = false
  private tapped = false
  private shown = true

  constructor(private readonly onChange: (visible: boolean) => void = () => {}, options: AutoHideOptions = {}) {
    this.hideDelay = options.hideDelay ?? 600
    this.hotZone = options.hotZone ?? 6
    this.timers = options.timers ?? realTimers
  }

  get visible(): boolean {
    return this.shown
  }

  get isEnabled(): boolean {
    return this.enabled
  }

  setEnabled(on: boolean): void {
    if (on === this.enabled) return
    this.enabled = on
    this.hovered = false
    this.tapped = false
    this.cancelTimer()
    this.update()
  }

  /**
   * Every pointer move: its distance from the top of the window and whether it is over the
   * bar (or a popup inside it).
   */
  pointerAt(y: number, overBar: boolean): void {
    if (!this.enabled) return
    const near = y <= this.hotZone || (this.shown && overBar)
    if (near) {
      this.cancelTimer()
      this.hovered = true
    } else if (this.hovered && this.timer === null) {
      this.timer = this.timers.set(() => {
        this.timer = null
        this.hovered = false
        this.update()
      }, this.hideDelay)
    }
    this.update()
  }

  /** The pointer left the window. */
  pointerLeftWindow(): void {
    this.pointerAt(Number.POSITIVE_INFINITY, false)
  }

  /** Whether keyboard focus is inside the bar (focus from a mouse click does not count). */
  setFocusWithin(focused: boolean): void {
    if (focused === this.focused) return
    this.focused = focused
    this.update()
  }

  setPopupOpen(open: boolean): void {
    if (open === this.popupOpen) return
    this.popupOpen = open
    this.update()
  }

  /** The touch handle was tapped: show until the next press outside the bar. */
  tap(): void {
    if (!this.enabled) return
    this.tapped = true
    this.update()
  }

  /** A press (mouse or touch) outside the bar. */
  pressOutside(): void {
    if (!this.tapped) return
    this.tapped = false
    this.update()
  }

  dispose(): void {
    this.cancelTimer()
  }

  private cancelTimer(): void {
    if (this.timer === null) return
    this.timers.clear(this.timer)
    this.timer = null
  }

  private update(): void {
    const next = !this.enabled || this.hovered || this.focused || this.popupOpen || this.tapped
    if (next === this.shown) return
    this.shown = next
    this.onChange(next)
  }
}
