/** The page's collaboration controller, for the app shell and other features (null in tests and before start-up). */
import type { CollabController } from './session'

let current: CollabController | null = null
const listeners = new Set<() => void>()

export function setCollab(next: CollabController | null): void {
  current = next
  for (const listener of [...listeners]) listener()
}

export function getCollab(): CollabController | null {
  return current
}

export function onCollabChange(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}
