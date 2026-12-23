/**
 * Entry of the lazily loaded charts implementation: the controller, the chart
 * renderer (with ECharts) and the editor. Nothing here is in the initial
 * bundle; `index.ts` imports this module the first time a chart is needed.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { sheetColorScheme } from '../app/theme'
import { ChartController, EDITOR_COMPONENT_KEY } from './controller'
import { getController, setController } from './current'
import { ChartEditor } from './editor/ChartEditor'

export { ChartFrame } from './render/ChartFrame'
export type { ChartController } from './controller'

export function startCharts(engine: { univer: Univer; univerAPI: FUniver }): ChartController {
  const controller = new ChartController(engine.univer, engine.univerAPI)
  const editor = engine.univerAPI.registerComponent(EDITOR_COMPONENT_KEY, ChartEditor)
  setController(controller)
  // Charts follow the sheet they lie on, which is white in the Dark theme (src/workbook/darkmode.ts switches them later).
  controller.setTheme(sheetColorScheme())
  // Handle for automated tests and console debugging in development builds only, next to `window.__sheet`.
  if (import.meta.env.DEV) (window as unknown as { __charts?: unknown }).__charts = controller
  const dispose = controller.dispose.bind(controller)
  controller.dispose = () => {
    editor.dispose()
    dispose()
    if (getController() === controller) setController(null)
  }
  return controller
}
