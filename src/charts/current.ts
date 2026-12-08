/**
 * The controller of the running spreadsheet. Chart components are created by
 * Univer, not by this code, so they cannot be handed the controller as a prop;
 * they read it from here instead.
 */
import type { ChartController } from './controller'

let current: ChartController | null = null

export function getController(): ChartController | null {
  return current
}

export function setController(controller: ChartController | null): void {
  current = controller
}
