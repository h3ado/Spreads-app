/**
 * The running assistant. The panel is mounted by Univer, not by this code, so it
 * cannot be handed the controller as a prop; it reads it from here instead.
 */
import type { AssistantController } from './runtime'

let current: AssistantController | null = null

/** Asks the fx ✨ box by the formula bar (installed eagerly by index.ts) to open for the active cell. */
export const OPEN_FORMULA_BOX_EVENT = 'ai-formula-box:open'

export function getAssistant(): AssistantController | null {
  return current
}

export function setAssistant(controller: AssistantController | null): void {
  current = controller
}
