/**
 * The installable web app: the browser's install prompt (offered as an
 * "Install app" button once the browser says the app can be installed), and
 * files the operating system opens with the installed app (manifest
 * `file_handlers`, delivered through `window.launchQueue`).
 *
 * Also the service worker's registration and its update flow: a new version
 * waits until the user clicks "Reload" on the update toast (src/app/App.tsx).
 * The worker itself is src/sw/sw.ts (built into dist/sw.js by
 * scripts/sw-build.mjs); the manifest is public/manifest.webmanifest.
 */
import { MSG_SKIP_WAITING, MSG_WARM } from '../sw/routing'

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

// ------------------------------------------------------------------ the service worker (src/sw/)

export interface ServiceWorkerEnvironment {
  production: boolean
  supported: boolean
  /** window.isSecureContext: https, or http on localhost / 127.0.0.1. */
  secure: boolean
  protocol: string
  /** The desktop app (Electron), which loads the app from its own local server and needs no offline cache. */
  desktop: boolean
}

/** Why the service worker is not registered here, or null when it is. Pure (tested). */
export function serviceWorkerBlocked(env: ServiceWorkerEnvironment): string | null {
  if (!env.production) return 'development build'
  if (env.desktop) return 'desktop app'
  if (!env.supported) return 'not supported by this browser'
  if (env.protocol !== 'https:' && env.protocol !== 'http:') return 'not served over http(s)'
  if (!env.secure) return 'needs https (or localhost)'
  return null
}

function currentEnvironment(): ServiceWorkerEnvironment {
  const w = typeof window !== 'undefined' ? (window as Window & { desktop?: unknown }) : null
  return {
    production: import.meta.env.PROD,
    supported: typeof navigator !== 'undefined' && 'serviceWorker' in navigator,
    secure: !!w?.isSecureContext,
    protocol: typeof location !== 'undefined' ? location.protocol : '',
    desktop: !!w?.desktop || (typeof navigator !== 'undefined' && /\bElectron\//.test(navigator.userAgent)),
  }
}

/** Why offline use is unavailable here, or null when the service worker is (or will be) registered. */
export function offlineUnavailableReason(): string | null {
  return serviceWorkerBlocked(currentEnvironment())
}

let waiting: ServiceWorker | null = null
let offlineReady = false
let reloadRequested = false
const updateListeners = new Set<() => void>()
const emitUpdate = () => updateListeners.forEach((listener) => listener())

/** True when a new version of the app has been downloaded and waits for a reload. */
export function updateAvailable(): boolean {
  return waiting !== null
}

/** True once a service worker controls this page: the app will start offline next time. */
export function offlineReadyNow(): boolean {
  return offlineReady
}

export function onServiceWorkerChange(listener: () => void): () => void {
  updateListeners.add(listener)
  return () => updateListeners.delete(listener)
}

/**
 * Starts the waiting version: the page reloads when it takes over. Call only after the user
 * agreed (the update toast's Reload, after asking about unsaved changes).
 */
export function applyUpdate(): boolean {
  if (!waiting) return false
  reloadRequested = true
  waiting.postMessage({ type: MSG_SKIP_WAITING })
  return true
}

function watchInstalling(registration: ServiceWorkerRegistration): void {
  const worker = registration.installing
  if (!worker) return
  worker.addEventListener('statechange', () => {
    // A worker installed while another controls the page is an update: it waits for the user.
    if (worker.state === 'installed' && navigator.serviceWorker.controller) {
      waiting = worker
      emitUpdate()
    }
  })
}

/** Files this page loaded before the worker controlled it (the first visit): the worker keeps them for offline use. */
function sendWarmList(): void {
  const controller = navigator.serviceWorker.controller
  if (!controller || typeof performance === 'undefined') return
  const urls = performance.getEntriesByType('resource').map((entry) => entry.name).filter((name) => name.startsWith(location.origin))
  controller.postMessage({ type: MSG_WARM, urls })
}

/**
 * Registers the service worker (src/sw/sw.ts → dist/sw.js) once the grid is up and the browser is
 * idle, so its precache download never competes with start-up (docs/performance.md). Production
 * builds over https or localhost only; never in development and never in the desktop app (which
 * also drops a worker an older version registered).
 */
export function registerServiceWorkerWhenIdle(): void {
  const env = currentEnvironment()
  const blocked = serviceWorkerBlocked(env)
  if (blocked) {
    if (env.desktop && env.supported) void navigator.serviceWorker.getRegistrations().then((list) => list.forEach((r) => void r.unregister())).catch(() => undefined)
    return
  }
  const register = async () => {
    try {
      const container = navigator.serviceWorker
      container.addEventListener('controllerchange', () => {
        if (reloadRequested) {
          location.reload()
          return
        }
        offlineReady = true
        sendWarmList()
        emitUpdate()
      })
      const registration = await container.register('./sw.js', { scope: './', updateViaCache: 'none' })
      if (registration.waiting && container.controller) {
        waiting = registration.waiting
        emitUpdate()
      }
      watchInstalling(registration)
      registration.addEventListener('updatefound', () => watchInstalling(registration))
      if (container.controller) {
        offlineReady = true
        sendWarmList()
        emitUpdate()
      }
      // Look for a new version when the page comes back to the front (at most every 10 minutes).
      let checked = Date.now()
      document.addEventListener('visibilitychange', () => {
        if (document.visibilityState !== 'visible' || Date.now() - checked < 10 * 60_000) return
        checked = Date.now()
        void registration.update().catch(() => undefined)
      })
    } catch (error) {
      console.warn('Offline support is unavailable:', error)
    }
  }
  whenIdle(() => void register(), 5000)
}

/** Runs `run` when the page is next idle (at the latest after `timeout` ms). */
export function whenIdle(run: () => void, timeout = 2000): void {
  if (typeof requestIdleCallback === 'function') requestIdleCallback(() => run(), { timeout })
  else setTimeout(run, 200)
}
