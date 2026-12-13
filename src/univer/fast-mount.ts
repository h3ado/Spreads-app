/**
 * Univer 1.6.3's desktop UI (`DesktopUIController._bootstrapWorkbench` in @univerjs/ui) waits a fixed
 * `setTimeout(…, 300)` after the workbench has rendered and the first workbook exists before it puts
 * the grid canvas into the page and moves to the Rendered stage. The page is idle for those 300 ms
 * (docs/performance.md). This shortens that one timer to 0: the canvas is mounted on the next task,
 * after the workbench's React tree has already rendered, so nothing else changes.
 *
 * Only a 300 ms timer whose callback mounts the renderers (it calls `getRenderAll`) is changed, once;
 * `window.setTimeout` is restored at that call, or after 10 s if it never comes (e.g. a Univer upgrade
 * changed the code; check docs/performance.md before upgrading Univer). `VITE_FAST_MOUNT=off` turns it off.
 *
 * @returns restores `window.setTimeout` (idempotent).
 */
export function skipUniverMountDelay(): () => void {
  if (import.meta.env.VITE_FAST_MOUNT === 'off' || typeof window === 'undefined') return () => {}
  // Not in the desktop app: there the window is still hidden while it loads, and mounting early
  // left the grid ignoring clicks and typing in `npm run desktop:smoke` (it passed every run with
  // Univer's own delay). The preload script defines `window.desktop` before any page code runs.
  if (typeof (window as { desktop?: unknown }).desktop === 'object') return () => {}
  const original = window.setTimeout
  type Timer = (handler: TimerHandler, timeout?: number, ...args: unknown[]) => number
  const start = (handler: TimerHandler, timeout?: number, ...args: unknown[]) => Reflect.apply(original as unknown as Timer, window, [handler, timeout, ...args]) as number
  let active = true
  const restore = () => {
    if (!active) return
    active = false
    if (window.setTimeout === shortened) window.setTimeout = original
  }
  const shortened = function (this: unknown, handler: TimerHandler, timeout?: number, ...args: unknown[]): number {
    if (active && timeout === 300 && typeof handler === 'function' && String(handler).includes('getRenderAll')) {
      restore()
      return start(handler, 0, ...args)
    }
    return start(handler, timeout, ...args)
  } as typeof window.setTimeout
  window.setTimeout = shortened
  start(restore, 10_000)
  return restore
}
