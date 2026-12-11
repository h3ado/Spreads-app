/**
 * The script editor's React root, mounted on <body> beside the grid the first
 * time the panel opens. This module (and Monaco with it) is a lazy chunk.
 */
import { useSyncExternalStore } from 'react'
import { createRoot } from 'react-dom/client'
import type { ScriptsController } from '../controller'
import { ScriptsPanel } from './ScriptsPanel'

function Host({ controller }: { controller: ScriptsController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  return controller.panelOpen ? <ScriptsPanel controller={controller} /> : null
}

export function mountScriptsPanel(controller: ScriptsController): () => void {
  const element = document.createElement('div')
  element.className = 'sc-host'
  document.body.appendChild(element)
  const root = createRoot(element)
  root.render(<Host controller={controller} />)
  return () => {
    queueMicrotask(() => root.unmount())
    element.remove()
  }
}
