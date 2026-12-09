/**
 * Entry of the lazily loaded Solver and ToolPak implementation: services,
 * controller and dialogs. `index.ts` imports this the first time either is used.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { AnalysisController, DIALOG_KEYS } from './controller'
import { getController, setController } from './current'
import type { SolverStore } from './store'
import { DataAnalysisDialog } from './ui/DataAnalysisDialog'
import { SolverDialog } from './ui/SolverDialog'

export type { AnalysisController } from './controller'

export function startAnalysis(engine: { univer: Univer; univerAPI: FUniver }, store: SolverStore): AnalysisController {
  const controller = new AnalysisController(engine.univer, engine.univerAPI, store)
  const components = [
    engine.univerAPI.registerComponent(DIALOG_KEYS.solver, SolverDialog),
    engine.univerAPI.registerComponent(DIALOG_KEYS['data-analysis'], DataAnalysisDialog),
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
