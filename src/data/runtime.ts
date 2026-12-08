/**
 * Entry of the lazily loaded data implementation: the controller, DuckDB, the side
 * panel, the viewer and the slicer. Nothing here is in the initial bundle;
 * `index.ts` imports this module the first time a data feature is needed.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { DataController } from './controller'
import { getController, setController } from './current'
import type { DataStore } from './store'
import { ViewerHost } from './ui/Viewer'

export { SIDEBAR_COMPONENT_KEY } from './controller'
export type { DataController } from './controller'
export { DataSidebar } from './ui/Sidebar'
export { SlicerFrame } from './ui/Slicer'

export function startData(engine: { univer: Univer; univerAPI: FUniver }, store: DataStore): DataController {
  const controller = new DataController(engine.univer, engine.univerAPI, store)
  setController(controller)

  // The viewer is a window over the whole app, so it has its own root outside the grid.
  const host = document.createElement('div')
  host.className = 'sd-viewer-host'
  document.body.appendChild(host)
  const root = createRoot(host)
  root.render(createElement(ViewerHost))
  // The host renders from the controller; tell it when the viewer opens or closes.
  const stop = controller.subscribe(() => root.render(createElement(ViewerHost)))

  // Handle for automated tests and console debugging in development builds only, next to `window.__sheet`.
  if (import.meta.env.DEV) (window as unknown as { __data?: unknown }).__data = controller

  const dispose = controller.dispose.bind(controller)
  controller.dispose = () => {
    stop()
    dispose()
    root.unmount()
    host.remove()
    if (getController() === controller) setController(null)
  }
  return controller
}
