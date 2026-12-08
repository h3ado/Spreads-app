/**
 * Entry of the lazily loaded what-if implementation: the service, the
 * controller and the dialogs. Nothing here is in the initial bundle;
 * `index.ts` imports this module the first time a tool is needed.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { DIALOG_KEYS, WhatIfController } from './controller'
import { getController, setController } from './current'
import type { WhatIfStore } from './store'
import { DataTableDialog } from './ui/DataTableDialog'
import { ForecastDialog } from './ui/ForecastDialog'
import { GoalSeekDialog } from './ui/GoalSeekDialog'
import { ScenarioDialog } from './ui/ScenarioDialog'

export type { WhatIfController } from './controller'

export function startWhatIf(engine: { univer: Univer; univerAPI: FUniver }, store: WhatIfStore): WhatIfController {
  const controller = new WhatIfController(engine.univer, engine.univerAPI, store)
  const components = [
    engine.univerAPI.registerComponent(DIALOG_KEYS['goal-seek'], GoalSeekDialog),
    engine.univerAPI.registerComponent(DIALOG_KEYS['data-table'], DataTableDialog),
    engine.univerAPI.registerComponent(DIALOG_KEYS['scenario-manager'], ScenarioDialog),
    engine.univerAPI.registerComponent(DIALOG_KEYS['forecast-sheet'], ForecastDialog),
  ]
  setController(controller)
  const dispose = controller.dispose.bind(controller)
  controller.dispose = () => {
    components.forEach((component) => component.dispose())
    dispose()
    if (getController() === controller) setController(null)
  }
  return controller
}
