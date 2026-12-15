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

let loader: (() => Promise<WhatIfController | null>) | null = null

/** Set by installWhatIf: loads the what-if chunk (once) and gives its controller. */
export function setWhatIfLoader(load: (() => Promise<WhatIfController | null>) | null): void {
  loader = load
}

/** The what-if controller, loading its chunk first; null when what-if is not installed. Other features (src/finance/scenarios) use its evaluator and data tables. */
export function loadWhatIf(): Promise<WhatIfController | null> {
  return loader ? loader() : Promise.resolve(null)
}
