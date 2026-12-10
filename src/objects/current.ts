/**
 * The objects controller of the running spreadsheet. Object frames are created
 * by Univer, not by this code, so they read the controller from here.
 */
import type { ObjectsController } from './controller'

let current: ObjectsController | null = null

export function getObjectsController(): ObjectsController | null {
  return current
}

export function setObjectsController(controller: ObjectsController | null): void {
  current = controller
}
