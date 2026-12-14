/**
 * What the file bar needs from alerts, without loading the feature: how many alerts fired
 * since the user last looked at the Alerts log, and a way to open the dialog there.
 */
export type AlertsTab = 'rules' | 'log'

let unseen = 0
const listeners = new Set<() => void>()
const openers = new Set<(tab: AlertsTab) => void>()

export function unseenAlerts(): number {
  return unseen
}

export function subscribeUnseenAlerts(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

export function setUnseenAlerts(count: number): void {
  if (count === unseen) return
  unseen = count
  for (const listener of [...listeners]) listener()
}

export function openAlertsDialog(tab: AlertsTab = 'rules'): void {
  for (const opener of [...openers]) opener(tab)
}

export function onOpenAlertsDialog(opener: (tab: AlertsTab) => void): () => void {
  openers.add(opener)
  return () => openers.delete(opener)
}
