/**
 * The plugins' React root (the manager and browse dialogs and the open plugin panel), mounted on <body>
 * the first time either opens. A lazy chunk.
 */
import { useSyncExternalStore } from 'react'
import { createRoot } from 'react-dom/client'
import type { PluginManager } from '../manager'
import { BrowseDialog } from './BrowseDialog'
import { ManagerDialog } from './ManagerDialog'
import { PanelView } from './PanelView'
import './plugins.css'

function Host({ manager }: { manager: PluginManager }) {
  useSyncExternalStore(manager.subscribe, manager.getVersion)
  return (
    <>
      {manager.panel && <PanelView manager={manager} panel={manager.panel} />}
      {manager.managerOpen && <ManagerDialog manager={manager} />}
      {manager.browseOpen && <BrowseDialog manager={manager} />}
    </>
  )
}

export function mountPluginsUi(manager: PluginManager): () => void {
  const element = document.createElement('div')
  element.className = 'pl-host'
  document.body.appendChild(element)
  const root = createRoot(element)
  root.render(<Host manager={manager} />)
  return () => {
    queueMicrotask(() => root.unmount())
    element.remove()
  }
}
