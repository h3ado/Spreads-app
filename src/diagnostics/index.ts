/**
 * Local diagnostics: the error log (log.ts, store.ts, scrub.ts) and what feeds it.
 *
 * This module is in the app's entry chunk and in the formula worker, so it stays tiny and
 * does nothing at import time: `installCapture()` (called from src/main.tsx before the first
 * render) adds the page-wide hooks; the IndexedDB database is opened on the first write.
 * The Report a Problem dialog is a lazy chunk (./ui/ReportDialog.tsx).
 *
 * Nothing here sends anything anywhere.
 */
import { createLogger, describeArgs, type Logger, type LogKind, type RecordOptions } from './log'
import { indexedDbStore, type LogStore, memoryStore } from './store'

export type { LogEntry, LogKind } from './log'

let store: LogStore | null = null

/** What the user was doing, without anything from the workbook: the ribbon tab, and whether a dialog was open. */
function currentContext(): string | undefined {
  if (typeof document === 'undefined') return 'formula worker'
  const parts: string[] = []
  const tab = document.querySelector('[role=tab][aria-selected=true]')?.textContent?.trim()
  // Ribbon tab names are short words; anything else is left out.
  if (tab && /^[A-Za-z &]{1,24}$/.test(tab)) parts.push(`tab: ${tab}`)
  if (document.querySelector('[role=dialog][aria-modal=true]')) parts.push('a dialog was open')
  if (document.visibilityState === 'hidden') parts.push('page hidden')
  return parts.join('; ') || undefined
}

export const diagnostics: Logger = createLogger({
  store: () => (store ??= indexedDbStore() ?? memoryStore()),
  context: currentContext,
})

/** Logs an error. Safe anywhere (UI thread or worker); never throws. */
export function recordError(kind: LogKind, reason: unknown, options?: RecordOptions): void {
  diagnostics.record(kind, reason, options)
}

/** The app is showing the user a message about the failure that just happened: it does not count as a new problem. */
export function noteHandledError(): void {
  diagnostics.markHandledAround(2000)
}

let installed = false
/** The original console.error, for code that must print without being logged. */
export let originalConsoleError: (...args: unknown[]) => void = (...args) => console.error(...args)

/** Page-wide hooks: uncaught errors, unhandled rejections, console.error. Once per page. */
export function installCapture(): void {
  if (installed || typeof window === 'undefined') return
  installed = true
  window.addEventListener('error', (event: ErrorEvent) => {
    // The browser's notice that a resize handler changed a size again and was put off to the next frame:
    // not an error, though it arrives as one.
    if (isBrowserNotice(event.message)) return
    // Resource loading errors don't bubble to the window; this is a script error.
    recordError('error', event.error ?? { name: 'Error', message: event.message || 'Script error' })
  })
  window.addEventListener('unhandledrejection', (event: PromiseRejectionEvent) => {
    recordError('rejection', event.reason)
  })
  const original = console.error.bind(console)
  originalConsoleError = original
  console.error = (...args: unknown[]) => {
    try {
      diagnostics.record('console', { name: 'Error', ...describeArgs(args) })
    } catch {
      // ignored
    }
    original(...args)
  }
  // The desktop app's main process reports its own errors over the preload bridge.
  const bridge = (window as unknown as { desktop?: { onMainError?: (listener: (entry: unknown) => void) => () => void } }).desktop
  bridge?.onMainError?.((entry) => {
    const main = mainErrorOf(entry)
    if (main) diagnostics.record('main', { name: 'Error', ...main }, { context: 'desktop main process' })
  })
}

/** "ResizeObserver loop completed with undelivered notifications." and Chrome's older wording of it. */
export const isBrowserNotice = (message: string | undefined): boolean => /^ResizeObserver loop /.test(message ?? '')

/** A main-process error as the desktop shell sends it (electron/core.cjs `mainErrorEntry`); anything else is ignored. */
export function mainErrorOf(entry: unknown): { message: string; stack?: string } | null {
  if (!entry || typeof entry !== 'object') return null
  const { message, stack } = entry as { message?: unknown; stack?: unknown }
  if (typeof message !== 'string' || !message || message.length > 4000) return null
  return { message, stack: typeof stack === 'string' && stack.length <= 8000 ? stack : undefined }
}

/** Formula worker failures seen from the page: the worker's own `error` and `messageerror` events. */
export function watchWorker(worker: Worker, name = 'formula worker'): void {
  try {
    worker.addEventListener('error', (event: ErrorEvent) => {
      recordError('worker', { name: 'Error', message: `${name}: ${event.message || 'failed to start or crashed'}`, stack: event.filename ? `at ${event.filename}:${event.lineno}:${event.colno}` : undefined })
    })
    worker.addEventListener('messageerror', () => recordError('worker', { name: 'Error', message: `${name}: a message could not be read (messageerror)` }))
  } catch {
    // A worker stand-in without events (tests).
  }
}

/** Dev builds only: hooks for the end-to-end tests (tests/e2e/flows/report-problem.spec.ts). */
export function exposeDevHooks(extra: Record<string, unknown> = {}): void {
  if (!import.meta.env.DEV || typeof window === 'undefined') return
  ;(window as unknown as { __diagnostics?: unknown }).__diagnostics = {
    logger: diagnostics,
    /** Logs a synthetic error the way console.error would (the e2e fixtures must allow it). */
    test: (message = 'Synthetic diagnostics test error') => {
      console.error('[diagnostics test]', new Error(message))
    },
    entries: () => diagnostics.entries(),
    count: () => diagnostics.sessionCount(),
    ...extra,
  }
}
