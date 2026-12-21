import { isDesktop, openDesktopSettings } from './files'

/**
 * "Open Settings…" beside the setup text of features that need a key (AI, market data, SEC EDGAR).
 * Keys are typed only in the Settings window (kept in the Keychain), never in this page, so this
 * opens that window. Desktop only; the web app reads keys from the server's .env.local.
 */
export function SettingsButton({ label = 'Open Settings…', className }: { label?: string; className?: string }) {
  if (!isDesktop) return null
  return (
    <button type="button" className={className ?? 'sa-settings-button'} onClick={openDesktopSettings}>
      {label}
    </button>
  )
}
