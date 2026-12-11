/** The dashboard controller of the running grid, for components Univer mounts (slicers) and the app shell. */
import { useSyncExternalStore } from 'react'
import type { DashboardController } from './controller'

let current: DashboardController | null = null

export function getDashboard(): DashboardController | null {
  return current
}

export function setDashboard(next: DashboardController | null): void {
  current = next
}

const noop = () => () => {}

export function useDashboard(): DashboardController | null {
  const controller = current
  useSyncExternalStore(controller?.subscribe ?? noop, controller?.getVersion ?? (() => 0))
  return controller
}
