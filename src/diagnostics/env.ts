/**
 * What a problem report says about the app and the machine, gathered when the dialog
 * builds a report (part of the dialog's lazy chunk). Nothing from the workbook.
 */
import { getUiSettings } from '../app/ui-settings'
import { APP_VERSION } from './log'
import { browserName, osName } from './report'

interface DesktopInfo { name: string; version: string; electron: string; chrome: string; platform: string }

export async function environmentInfo(): Promise<Record<string, unknown>> {
  const nav = typeof navigator !== 'undefined' ? navigator : undefined
  const userAgent = nav?.userAgent ?? ''
  const platform = (nav as { userAgentData?: { platform?: string } } | undefined)?.userAgentData?.platform ?? nav?.platform ?? ''
  const info: Record<string, unknown> = {
    appVersion: APP_VERSION,
    build: import.meta.env.DEV ? 'development' : 'production',
    browser: browserName(userAgent),
    os: osName(userAgent, platform),
    userAgent,
    language: nav?.language,
    screen: typeof screen !== 'undefined' ? `${screen.width}×${screen.height}` : undefined,
    window: typeof window !== 'undefined' ? `${window.innerWidth}×${window.innerHeight}` : undefined,
    devicePixelRatio: typeof window !== 'undefined' ? window.devicePixelRatio : undefined,
    cpuCores: nav?.hardwareConcurrency,
    memoryGB: (nav as { deviceMemory?: number } | undefined)?.deviceMemory,
    online: nav?.onLine,
    installedApp: typeof matchMedia === 'function' ? matchMedia('(display-mode: standalone)').matches : undefined,
    desktop: false,
  }
  const desktop = (window as unknown as { desktop?: { appInfo?: () => Promise<DesktopInfo | null> } }).desktop
  if (desktop) {
    info.desktop = true
    try {
      const app = await desktop.appInfo?.()
      if (app) info.desktopApp = { version: app.version, electron: app.electron, chrome: app.chrome, platform: app.platform }
    } catch {
      // The shell did not answer; the report goes without it.
    }
  }
  return info
}

/** The Customise preferences (src/app/ui-settings.ts): theme, layout, features. */
export function settingsInfo(): Record<string, unknown> {
  try {
    return { ...getUiSettings() }
  } catch {
    return {}
  }
}

/** Build flags, what the browser supports, and which ribbon tabs (feature sets) are installed. */
export function featuresInfo(): Record<string, unknown> {
  const env = import.meta.env as Record<string, unknown>
  const flags: Record<string, unknown> = {}
  for (const name of ['VITE_FAST_MOUNT', 'VITE_RECALC_PERF', 'VITE_FAST_LOOKUPS', 'VITE_RIBBON_FIT']) flags[name] = env[name] ?? 'default'
  const g = globalThis as Record<string, unknown>
  const nav = typeof navigator !== 'undefined' ? navigator as Navigator & { storage?: { getDirectory?: unknown } } : undefined
  const capabilities = {
    indexedDB: typeof indexedDB !== 'undefined',
    opfs: typeof nav?.storage?.getDirectory === 'function',
    fileSystemAccess: typeof g.showSaveFilePicker === 'function',
    webAssembly: typeof g.WebAssembly === 'object',
    sharedArrayBuffer: typeof g.SharedArrayBuffer === 'function',
    crossOriginIsolated: g.crossOriginIsolated === true,
    serviceWorker: !!nav?.serviceWorker?.controller,
    clipboard: !!nav?.clipboard,
  }
  const tabs = typeof document !== 'undefined'
    ? [...document.querySelectorAll('[role=tab]')].map((t) => t.textContent?.trim() ?? '').filter((t) => /^[A-Za-z &]{1,24}$/.test(t))
    : []
  return {
    flags,
    capabilities,
    ribbonTabs: [...new Set(tabs)],
    ribbon: typeof document !== 'undefined' ? document.documentElement.dataset.ribbon ?? null : null,
    theme: typeof document !== 'undefined' ? { scheme: document.documentElement.dataset.theme ?? null, variant: document.documentElement.dataset.variant ?? null } : null,
  }
}
