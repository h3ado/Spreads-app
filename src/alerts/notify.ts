/**
 * System notifications for alerts: the browser's Notification API, or the desktop shell's
 * native notification over the narrow `alerts:notify` channel (electron/main.cjs).
 *
 * What a notification may say is fixed here: the rule's name, the target's address and the
 * target's displayed value, each plain one-line text, the value cut at 100 characters. Never
 * the rule's message, never other cells.
 *
 * Whether to send one at all is the user's choice per computer ("Notify me on this computer",
 * asked only from a click in the Alerts dialog) and, for a workbook not started here, per
 * workbook and session (the trust bar in service.ts).
 */
import { cleanText, MAX_NAME } from './model'

export const MAX_VALUE_CHARS = 100
export const MAX_ADDRESS_CHARS = 120
export const NOTIFICATION_TITLE = 'Spreadsheet alert'

export interface NotificationText {
  title: string
  body: string
}

/** The whole text of a notification: rule name, target address, displayed value (≤ 100 characters). */
export function notificationText(ruleName: string, address: string, displayed: string): NotificationText {
  const name = cleanText(ruleName, MAX_NAME) || 'Alert'
  const where = cleanText(address, MAX_ADDRESS_CHARS)
  const value = cleanText(displayed, MAX_VALUE_CHARS)
  return { title: NOTIFICATION_TITLE, body: `${name}: ${where} = ${value}` }
}

const PREF_KEY = 'spreadsheet.alerts.notify'

/** The user's choice on this computer (set from the Alerts dialog). */
export function notifyPreference(): boolean {
  try {
    return typeof localStorage !== 'undefined' && localStorage.getItem(PREF_KEY) === 'on'
  } catch {
    return false
  }
}

export function setNotifyPreference(on: boolean): void {
  try {
    if (on) localStorage.setItem(PREF_KEY, 'on')
    else localStorage.removeItem(PREF_KEY)
  } catch {
    // Storage blocked: notifications simply stay off.
  }
}

interface DesktopAlerts {
  notify(request: { title: string; body: string; id: string }): void
  onActivate(listener: (id: string) => void): () => void
}

export function desktopAlerts(): DesktopAlerts | null {
  if (typeof window === 'undefined') return null
  const desktop = (window as unknown as { desktop?: { alerts?: DesktopAlerts } }).desktop
  return desktop?.alerts && typeof desktop.alerts.notify === 'function' ? desktop.alerts : null
}

export type PermissionState = 'granted' | 'denied' | 'default' | 'unsupported'

/** Whether system notifications can be shown here now. */
export function permissionState(): PermissionState {
  if (desktopAlerts()) return 'granted'
  if (typeof Notification === 'undefined') return 'unsupported'
  return Notification.permission as PermissionState
}

/** Asks the browser for permission. Call only from a click (the Alerts dialog's button). */
export async function requestPermission(): Promise<PermissionState> {
  if (desktopAlerts()) return 'granted'
  if (typeof Notification === 'undefined') return 'unsupported'
  try {
    return (await Notification.requestPermission()) as PermissionState
  } catch {
    return Notification.permission as PermissionState
  }
}

/** Shows one notification; `onClick` focuses the app and selects the target. Returns whether one was sent. */
export function sendSystemNotification(text: NotificationText, id: string, onClick: () => void): boolean {
  const desktop = desktopAlerts()
  if (desktop) {
    desktop.notify({ title: text.title, body: text.body, id })
    return true
  }
  if (typeof Notification === 'undefined' || Notification.permission !== 'granted') return false
  try {
    const notification = new Notification(text.title, { body: text.body, tag: id })
    notification.onclick = () => {
      window.focus()
      notification.close()
      onClick()
    }
    return true
  } catch {
    return false
  }
}
