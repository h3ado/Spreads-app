/**
 * Entry of the lazily loaded notebook page (src/notebook/index.ts loads it the
 * first time a notebook opens): the controller, the live evaluator and the
 * React page mounted in Univer's content area.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { type ComponentType, useEffect } from 'react'
import { NotebookController } from './controller'
import type { NotebookLive } from './live'
import type { NotebookStore } from './store'
import type { NotebookUiState } from './ui-state'
import { NotebookView, PickBar } from './ui/NotebookView'

let controller: NotebookController | null = null

export function currentLive(): NotebookLive | null {
  return controller?.live ?? null
}

export function currentController(): NotebookController | null {
  return controller
}

/** The controller, created if the page has not been shown yet (exports from elsewhere). */
export function ensureController(engine: { univer: Univer; univerAPI: FUniver }, store: NotebookStore, ui: NotebookUiState): NotebookController {
  controller ??= new NotebookController(engine, store, ui)
  return controller
}

/** The page component for Univer's content area, bound to one running app. */
export function bindNotebookView(engine: { univer: Univer; univerAPI: FUniver }, store: NotebookStore, ui: NotebookUiState): ComponentType {
  controller ??= new NotebookController(engine, store, ui)
  const bound = controller
  return function NotebookPage() {
    useEffect(() => {
      // Evaluate as soon as the page shows (values may have changed while it was closed).
      void bound.live.refresh()
    }, [])
    return (
      <>
        <NotebookView controller={bound} />
        <PickBar controller={bound} />
      </>
    )
  }
}

/** Stops the live evaluator (the app is shutting down). */
export function disposeNotebookRuntime(): void {
  controller?.dispose()
  controller = null
}
