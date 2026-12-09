/**
 * The running assistant. The panel is mounted by Univer, not by this code, so it
 * cannot be handed the controller as a prop; it reads it from here instead.
 */
import type { AssistantController } from './runtime'

let current: AssistantController | null = null

export function getAssistant(): AssistantController | null {
  return current
}

export function setAssistant(controller: AssistantController | null): void {
  current = controller
}
