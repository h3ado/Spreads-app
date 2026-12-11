/**
 * The objects controller of the running spreadsheet. Object frames are created
 * by Univer, not by this code, so they read the controller from here.
 *
 * The controller is a lazy chunk; features that register button actions
 * (src/scripts) subscribe with `onObjectsController` and register when it
 * arrives.
 */
import type { ObjectsController } from './controller'

let current: ObjectsController | null = null
const listeners = new Set<(controller: ObjectsController | null) => void>()

export function getObjectsController(): ObjectsController | null {
  return current
}

export function setObjectsController(controller: ObjectsController | null): void {
  current = controller
  for (const listener of [...listeners]) listener(controller)
}

/** Calls `listener` with the controller now (if there is one) and whenever it changes. */
export function onObjectsController(listener: (controller: ObjectsController | null) => void): () => void {
  listeners.add(listener)
  if (current) listener(current)
  return () => listeners.delete(listener)
}
