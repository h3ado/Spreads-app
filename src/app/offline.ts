/**
 * Whether the app can reach its server, and the "offline" state features show instead of
 * network errors. Eager and tiny.
 *
 * Everything that needs the server (the AI assistant, market data, SEC filings, collaboration,
 * data connections) goes through the page's `fetch` wrapper (src/app/page-token.ts), which
 * refuses `/api/*` requests at once with an `OfflineError` while the browser is offline, and
 * turns a failed request into one when the network went away. Features show `error.message`
 * (it names the feature and says why) or check `isOfflineError(error)` to show their own state.
 * The file bar shows one "Offline" chip listing what is unavailable.
 */

export type ServerFeature = 'ai' | 'market' | 'edgar' | 'collab' | 'connections' | 'server'

const FEATURE_NAMES: Record<ServerFeature, string> = {
  ai: 'The AI assistant',
  market: 'Market data',
  edgar: 'SEC filings',
  collab: 'Collaboration',
  connections: 'Data connections',
  server: 'This feature',
}

/** What is unavailable offline, for the chip's tooltip and the Customise panel. */
export const OFFLINE_SUMMARY = 'The AI assistant, market data, SEC filings, collaboration and data connections need a connection. Everything else works offline, and your work is kept in this browser.'

/** Which server feature an /api/ path belongs to. */
export function featureOfPath(pathname: string): ServerFeature {
  const m = /^\/api\/([a-z-]+)/.exec(pathname)
  switch (m?.[1]) {
    case 'ai': return 'ai'
    case 'market': return 'market'
    case 'edgar': return 'edgar'
    case 'collab': return 'collab'
    case 'connections': return 'connections'
    default: return 'server'
  }
}

/**
 * The message a feature shows while offline (`offline`: the browser has no network) or while the
 * app's server does not answer (`unreachable`: e.g. the installed app opened while the local
 * server is stopped).
 */
export function offlineMessage(feature: ServerFeature, reason: 'offline' | 'unreachable' = 'offline'): string {
  return reason === 'offline'
    ? `You're offline. ${FEATURE_NAMES[feature]} needs a connection to the app's server; try again when you're back online.`
    : `The app's server can't be reached. ${FEATURE_NAMES[feature]} needs it; the rest of the app keeps working.`
}

export class OfflineError extends Error {
  readonly offline = true
  constructor(readonly feature: ServerFeature = 'server', readonly reason: 'offline' | 'unreachable' = 'offline') {
    super(offlineMessage(feature, reason))
    this.name = 'OfflineError'
  }
}

export function isOfflineError(error: unknown): error is OfflineError {
  return !!error && typeof error === 'object' && (error as { offline?: unknown }).offline === true
}

/** Whether the browser says it is online (true where it cannot tell). */
export function isOnline(): boolean {
  return typeof navigator === 'undefined' || navigator.onLine !== false
}

/**
 * Fired on `window` when the desktop app's local server restarted (Spreads › Settings… changed a key
 * or setting; src/app/App.tsx relays the shell's message). Features re-check their status as after
 * coming back online.
 */
export const SERVER_RESTARTED_EVENT = 'sa:server-restarted'

/** Calls `listener(online)` whenever the browser goes offline or back online, or the desktop app's server restarted. */
export function onConnectivityChange(listener: (online: boolean) => void): () => void {
  if (typeof window === 'undefined') return () => undefined
  const on = () => listener(true)
  const off = () => listener(false)
  window.addEventListener('online', on)
  window.addEventListener('offline', off)
  window.addEventListener(SERVER_RESTARTED_EVENT, on)
  return () => {
    window.removeEventListener('online', on)
    window.removeEventListener('offline', off)
    window.removeEventListener(SERVER_RESTARTED_EVENT, on)
  }
}

/** A failed server request's message: the offline wording for an `OfflineError`, else `fallback`. */
export function serverErrorMessage(error: unknown, fallback: string): string {
  return isOfflineError(error) ? error.message : fallback
}
