import { Component, type ErrorInfo, lazy, type ReactNode, Suspense, useSyncExternalStore } from 'react'
import { originalConsoleError, recordError } from '.'

// The dialog is its own chunk, loaded only if the user asks for it.
const ReportDialog = lazy(() => import('./ui/ReportDialog'))

/**
 * React render errors in the app shell (src/main.tsx wraps <App /> in this): instead of a blank
 * page, a friendly screen with Reload and Report a Problem. Only the shell; Univer's grid and
 * menus have their own handling. The error itself is logged by `reportRenderError` (the root's
 * onCaughtError), once.
 */
export class ShellErrorBoundary extends Component<{ children: ReactNode }, { failed: boolean; reportOpen: boolean }> {
  state = { failed: false, reportOpen: false }

  static getDerivedStateFromError(): { failed: boolean } {
    return { failed: true }
  }

  render(): ReactNode {
    if (!this.state.failed) {
      return (
        <>
          {import.meta.env.DEV && <CrashSwitch />}
          {this.props.children}
        </>
      )
    }
    return (
      <div className="app-crash" role="alert" aria-labelledby="app-crash-title">
        <div className="app-crash__box">
          <h1 id="app-crash-title">Something went wrong</h1>
          <p>The app ran into a problem it could not recover from. Reloading usually fixes it; if you had unsaved changes, Version History may have an autosaved copy.</p>
          <p>You can also save a problem report to look at or share. Nothing is sent anywhere.</p>
          <div className="app-crash__actions">
            <button type="button" className="app-crash__primary" onClick={() => location.reload()}>Reload</button>
            <button type="button" onClick={() => this.setState({ reportOpen: true })}>Report a problem…</button>
          </div>
        </div>
        {this.state.reportOpen && (
          <Suspense fallback={null}>
            <ReportDialog onClose={() => this.setState({ reportOpen: false })} />
          </Suspense>
        )}
      </div>
    )
  }
}

/** For createRoot's onCaughtError / onUncaughtError: logs the error (kind 'render') and still prints it for developers. */
export function reportRenderError(error: unknown, info?: ErrorInfo): void {
  recordError('render', error, { context: 'app shell' })
  originalConsoleError('The app shell failed to render', error, info?.componentStack ?? '')
}

// ------------------------------------------------------------- development only

let crash = false
const crashListeners = new Set<() => void>()

/** Dev builds: makes the shell throw while rendering, to show the error screen (tests/e2e/flows/report-problem.spec.ts). */
export function crashShellForTest(): void {
  crash = true
  for (const listener of crashListeners) listener()
}

function CrashSwitch(): null {
  const now = useSyncExternalStore((onChange) => {
    crashListeners.add(onChange)
    return () => crashListeners.delete(onChange)
  }, () => crash)
  // Stays set: React renders once more before it gives up, and that render must fail too.
  if (now) throw new Error('Synthetic render error (diagnostics test)')
  return null
}
