/**
 * The installable web app: the browser's install prompt (offered as an
 * "Install app" button once the browser says the app can be installed), and
 * files the operating system opens with the installed app (manifest
 * `file_handlers`, delivered through `window.launchQueue`).
 *
 * The service worker and manifest come from vite-plugin-pwa in production
 * builds only (vite.config.ts); the dev server has neither.
 */

interface InstallPromptEvent extends Event {
  prompt(): Promise<void>
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed' }>
}

interface LaunchParams {
  files?: FileSystemFileHandle[]
}

declare global {
  interface Window {
    launchQueue?: { setConsumer(consumer: (params: LaunchParams) => void): void }
  }
}

let deferred: InstallPromptEvent | null = null
const listeners = new Set<() => void>()
const emit = () => listeners.forEach((listener) => listener())

if (typeof window !== 'undefined') {
  window.addEventListener('beforeinstallprompt', (event) => {
    event.preventDefault()
    deferred = event as InstallPromptEvent
    emit()
  })
  window.addEventListener('appinstalled', () => {
    deferred = null
    emit()
  })
}

/** True when the browser offers to install the app (and it is not installed yet). */
export function installAvailable(): boolean {
  return deferred !== null
}

export function onInstallAvailability(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

/** Shows the browser's install dialog. Resolves to true when the user installed. */
export async function promptInstall(): Promise<boolean> {
  const event = deferred
  if (!event) return false
  await event.prompt()
  const choice = await event.userChoice
  deferred = null
  emit()
  return choice.outcome === 'accepted'
}

/**
 * Hands files the OS opened with the installed app to `open`, one at a time.
 * Does nothing in a browser tab or a browser without the File Handling API.
 */
export function handleLaunchedFiles(open: (name: string, bytes: Uint8Array) => Promise<void>): void {
  if (typeof window === 'undefined' || !window.launchQueue) return
  window.launchQueue.setConsumer(async (params) => {
    for (const handle of params.files ?? []) {
      try {
        const file = await handle.getFile()
        await open(file.name, new Uint8Array(await file.arrayBuffer()))
      } catch (error) {
        console.error('Could not open the file the system passed to the app', error)
      }
    }
  })
}

/**
 * Registers the installable app's service worker (production builds served over http(s); see
 * vite.config.ts) once the grid is up and the browser is idle, so its precache downloads never
 * compete with start-up (docs/performance.md). Same conditions as before: production builds, pages
 * served over http(s) only.
 */
export function registerServiceWorkerWhenIdle(): void {
  if (!import.meta.env.PROD || typeof navigator === 'undefined' || !('serviceWorker' in navigator) || !location.protocol.startsWith('http')) return
  const register = () => {
    navigator.serviceWorker.register('./sw.js', { scope: './' }).catch((error: unknown) => console.warn('Offline support is unavailable:', error))
  }
  whenIdle(register, 5000)
}

/** Runs `run` when the page is next idle (at the latest after `timeout` ms). */
export function whenIdle(run: () => void, timeout = 2000): void {
  if (typeof requestIdleCallback === 'function') requestIdleCallback(() => run(), { timeout })
  else setTimeout(run, 200)
}
