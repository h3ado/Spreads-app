/**
 * The data controller of the running spreadsheet. Side-panel and slicer components
 * are created by Univer, not by this code, so they cannot be handed the controller
 * as a prop; they read it from here instead.
 */
import { useSyncExternalStore } from 'react'
import type { DataController } from './controller'

let current: DataController | null = null

export function getController(): DataController | null {
  return current
}

export function setController(controller: DataController | null): void {
  current = controller
}

const noop = () => () => {}

/** The controller, re-rendering the caller whenever anything it reports changes. */
export function useController(): DataController | null {
  const controller = current
  useSyncExternalStore(controller?.subscribe ?? noop, controller?.getVersion ?? (() => 0))
  return controller
}
