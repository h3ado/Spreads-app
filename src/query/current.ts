/**
 * The running app's query controller, for code that must not install the feature
 * itself (the AI assistant's query tools, src/ai/agent/query-tools.ts).
 */
import type { QueryController } from './controller'

let current: QueryController | null = null

export function setQueryController(controller: QueryController | null): void {
  current = controller
}

/** Null before the app has started (or in a headless test without the feature). */
export function getQueryController(): QueryController | null {
  return current
}
