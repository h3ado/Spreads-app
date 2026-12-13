/**
 * One React root for the workbook dialogs, mounted on <body> beside the grid.
 * Renders whichever dialog the controller says is open.
 */
import { lazy, Suspense, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import type { WorkbookServices } from '../services'
import './workbook.css'

const OpenDialog = lazy(() => import('./dialogs'))

function Host({ services }: { services: WorkbookServices }) {
  const { controller } = services
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  if (!controller.dialog) return null
  return (
    <Suspense fallback={null}>
      <OpenDialog services={services} />
    </Suspense>
  )
}

export function mountHost(services: WorkbookServices): () => void {
  const element = document.createElement('div')
  element.className = 'wb-host'
  document.body.appendChild(element)
  const root: Root = createRoot(element)
  root.render(<Host services={services} />)
  return () => {
    queueMicrotask(() => root.unmount())
    element.remove()
  }
}
