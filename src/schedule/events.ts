/**
 * Small shared signals, so features can follow scheduled refreshes without importing the
 * scheduler: alerts (src/alerts) re-check their rules after a scheduled run, and the desktop
 * shell is told whether background work exists (timers must keep running while minimised).
 */

export interface ScheduledRunEvent {
  unitId: string
  /** Item key → whether it succeeded. */
  results: Record<string, boolean>
}

const runListeners = new Set<(event: ScheduledRunEvent) => void>()

export function onScheduledRun(listener: (event: ScheduledRunEvent) => void): () => void {
  runListeners.add(listener)
  return () => runListeners.delete(listener)
}

export function emitScheduledRun(event: ScheduledRunEvent): void {
  for (const listener of [...runListeners]) {
    try {
      listener(event)
    } catch (error) {
      console.warn('After-schedule listener failed', error)
    }
  }
}

/**
 * Background work: the desktop window stops throttling its timers only while some feature
 * has something timed to do (a schedule or an alert rule), see electron/main.cjs.
 */
const needs = new Map<string, boolean>()
let sent: boolean | null = null

interface BackgroundBridge {
  setBackgroundWork?(active: boolean): void
}

export function backgroundWorkNeeded(): boolean {
  return [...needs.values()].some(Boolean)
}

export function setBackgroundNeed(source: string, need: boolean): void {
  needs.set(source, need)
  const active = backgroundWorkNeeded()
  if (active === sent) return
  sent = active
  const bridge = typeof window !== 'undefined' ? (window as unknown as { desktop?: BackgroundBridge }).desktop : undefined
  try {
    bridge?.setBackgroundWork?.(active)
  } catch {
    // An older desktop shell without the channel: timers are throttled as before.
  }
}
