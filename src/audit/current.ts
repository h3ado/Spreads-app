/**
 * The audit controller of the running spreadsheet. Dialog components are
 * created by Univer, not by this code, so they cannot be handed the controller
 * as a prop; they read it from here instead.
 */
import type { AuditController } from './runtime'

let current: AuditController | null = null

export function getController(): AuditController | null {
  return current
}

export function setController(controller: AuditController | null): void {
  current = controller
}
