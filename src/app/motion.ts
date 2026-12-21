/**
 * Shared motion state (Smoother movement, CLAUDE.md):
 *   - `motionOn()`: animations are wanted. Off when Settings › Animations is off or the system asks
 *     for reduced motion (App.tsx sets `data-reduce-motion` on <html> for both; app.css then zeroes
 *     every transition and animation).
 *   - `pointerDragging()`, `userMoving()`, `whenStill()`: whether the user is scrolling or dragging,
 *     so background work (the accessibility check over every cell…) waits until they stop instead of
 *     landing as a long task in the middle of a drag or a scroll.
 *   - `exitGhost()`: a closing panel fades out without holding up the close itself (see there).
 */
import { type RefObject, useCallback } from 'react'

const pointer = { down: false, moved: false, x: 0, y: 0, at: 0 }
const keys = { repeat: false, at: 0 }
let lastWheel = -Infinity
let listening = false

/** After a wheel event or a drag, the user counts as still moving for this long. */
export const STILL_AFTER_MS = 300

export function motionOn(root: HTMLElement = document.documentElement): boolean {
  return !root.hasAttribute('data-reduce-motion')
}

/** Starts watching the pointer, keys and wheel (capture phase, passive: nothing is stopped or delayed). */
export function watchMotion(): void {
  if (listening || typeof document === 'undefined') return
  listening = true
  const opts = { capture: true, passive: true }
  document.addEventListener('pointerdown', (e) => Object.assign(pointer, { down: e.button === 0, moved: false, x: e.clientX, y: e.clientY, at: performance.now() }), opts)
  document.addEventListener('pointermove', (e) => {
    if (!pointer.down) return
    if (!pointer.moved && Math.hypot(e.clientX - pointer.x, e.clientY - pointer.y) > 3) pointer.moved = true
    pointer.at = performance.now()
  }, opts)
  const up = () => Object.assign(pointer, { down: false, moved: false, at: performance.now() })
  document.addEventListener('pointerup', up, opts)
  document.addEventListener('pointercancel', up, opts)
  window.addEventListener('blur', up)
  document.addEventListener('wheel', () => (lastWheel = performance.now()), opts)
  document.addEventListener('keydown', (e) => Object.assign(keys, { repeat: e.repeat, at: performance.now() }), opts)
}

/** The primary button is held and the pointer has moved (selecting by dragging, moving cells, a chart…). */
export function pointerDragging(): boolean {
  return pointer.down && pointer.moved
}

/** The last key press was a held key's auto-repeat, within `withinMs`. */
export function keyRepeating(withinMs = 150): boolean {
  return keys.repeat && performance.now() - keys.at < withinMs
}

/** The user is dragging, or scrolled or dragged in the last STILL_AFTER_MS. */
export function userMoving(now = performance.now()): boolean {
  return pointer.down || now - lastWheel < STILL_AFTER_MS || (pointer.moved && now - pointer.at < STILL_AFTER_MS)
}

type Idle = (cb: () => void, opts?: { timeout: number }) => number

/**
 * Runs `task` once the user is not scrolling or dragging, in an idle moment. Gives up waiting after
 * `maxWaitMs` (a drag held for minutes still gets its update). Returns a cancel function.
 */
export function whenStill(task: () => void, maxWaitMs = 10_000): () => void {
  watchMotion()
  const started = performance.now()
  let timer: ReturnType<typeof setTimeout> | null = null
  let idle = 0
  let cancelled = false
  const ric = (globalThis as unknown as { requestIdleCallback?: Idle }).requestIdleCallback
  const cic = (globalThis as unknown as { cancelIdleCallback?: (id: number) => void }).cancelIdleCallback
  const attempt = () => {
    timer = null
    if (cancelled) return
    if (userMoving() && performance.now() - started < maxWaitMs) {
      timer = setTimeout(attempt, STILL_AFTER_MS)
      return
    }
    if (ric) idle = ric(() => !cancelled && task(), { timeout: 500 })
    else task()
  }
  attempt()
  return () => {
    cancelled = true
    if (timer) clearTimeout(timer)
    if (idle && cic) cic(idle)
  }
}

/** How long the exit fade of a panel or dialog lasts (app.css `sa-exit`). */
export const EXIT_MS = 140

/**
 * Lets a panel or dialog that has just closed fade out. The real element is removed at once (so focus
 * goes back straight away and nothing can be clicked in it); a lifeless copy of it — no ids, `inert`,
 * hidden from assistive technology, ignoring the pointer — is left in its place for EXIT_MS with the
 * exit animation, then removed. Only for elements positioned on their own (fixed), whose look does
 * not depend on where they sit in the page. Nothing happens when animations are off.
 */
export function exitGhost(element: Element | null, parent: Element | null = element?.parentElement ?? null, variant: 'pop' | 'slide' | 'fade' = 'pop'): void {
  if (!element || !parent || !motionOn() || typeof document === 'undefined') return
  const ghost = element.cloneNode(true) as HTMLElement
  // Nothing in the copy may be found as the real thing: no ids (labels, aria references), no test ids.
  for (const el of [ghost, ...ghost.querySelectorAll('[id], [data-testid]')]) {
    el.removeAttribute('id')
    el.removeAttribute('data-testid')
  }
  ghost.setAttribute('aria-hidden', 'true')
  ghost.setAttribute('inert', '')
  ghost.setAttribute('data-sa-exit', variant)
  ghost.style.pointerEvents = 'none'
  ;(parent.isConnected ? parent : document.body).appendChild(ghost)
  let done = false
  const remove = () => {
    if (done) return
    done = true
    ghost.remove()
  }
  ghost.addEventListener('animationend', remove, { once: true })
  setTimeout(remove, EXIT_MS + 80)
}

/**
 * A React ref for a panel or dialog that should fade out when it closes: on unmount a fading copy is
 * left behind (exitGhost). `also` (an object ref the component uses itself) is kept pointing at the
 * element. The callback is stable, so React calls its cleanup only on unmount.
 */
export function useExitRef<T extends HTMLElement>(variant: 'pop' | 'slide' | 'fade' = 'pop', also?: RefObject<T | null>): (element: T | null) => (() => void) | undefined {
  return useCallback((element: T | null) => {
    if (also) also.current = element
    if (!element) return undefined
    const parent = element.parentElement
    return () => {
      if (also) also.current = null
      exitGhost(element, parent, variant)
    }
  }, [variant, also])
}
