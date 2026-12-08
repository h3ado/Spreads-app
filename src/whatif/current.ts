/**
 * The controller of the running spreadsheet. Dialog components are created by
 * Univer, not by this code, so they cannot be handed the controller as a prop;
 * they read it from here instead.
 */
import type { WhatIfController } from './controller'

let current: WhatIfController | null = null

export function getController(): WhatIfController | null {
  return current
}

export function setController(controller: WhatIfController | null): void {
  current = controller
}
