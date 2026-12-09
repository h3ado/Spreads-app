/**
 * The controller of the running spreadsheet. Dialog components are created by
 * Univer, not by this code, so they read the controller from here.
 */
import type { AnalysisController } from './controller'

let current: AnalysisController | null = null

export function getController(): AnalysisController | null {
  return current
}

export function setController(controller: AnalysisController | null): void {
  current = controller
}
