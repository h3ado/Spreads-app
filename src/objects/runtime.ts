/**
 * Entry of the lazily loaded objects implementation: controller, frames and
 * the format panel. `index.ts` imports it the first time an object is needed.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { ObjectsController, PANEL_COMPONENT_KEY } from './controller'
import { getObjectsController, setObjectsController } from './current'
import { FormatPanel } from './ui/FormatPanel'

export { ObjectFrame } from './ui/ObjectFrame'
export type { ObjectsController } from './controller'

export function startObjects(engine: { univer: Univer; univerAPI: FUniver }): ObjectsController {
  const controller = new ObjectsController(engine.univer, engine.univerAPI)
  const panel = engine.univerAPI.registerComponent(PANEL_COMPONENT_KEY, FormatPanel)
  setObjectsController(controller)
  // Handle for automated tests and console debugging in development builds only, next to `window.__sheet`.
  if (import.meta.env.DEV) (window as unknown as { __objects?: unknown }).__objects = controller
  const dispose = controller.dispose.bind(controller)
  controller.dispose = () => {
    panel.dispose()
    dispose()
    if (getObjectsController() === controller) setObjectsController(null)
  }
  return controller
}
