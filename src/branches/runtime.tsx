/**
 * The lazy part of workbook branches: the controller (controller.ts), the merge and its apply,
 * and the dialogs, mounted in their own React root.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { BranchesController } from './controller'
import type { BranchStore } from './store'
import { DeleteDialog, ManageDialog, MergeDialog, NewBranchDialog, RenameDialog } from './ui/BranchesDialogs'
import type { BranchVersions } from './versions'
import './ui/branches.css'

function Host({ controller }: { controller: BranchesController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  const dialog = controller.state.dialog
  if (!dialog) return null
  if (dialog.kind === 'manage') return <ManageDialog controller={controller} />
  if (dialog.kind === 'new') return <NewBranchDialog controller={controller} />
  if (dialog.kind === 'rename') return <RenameDialog key={dialog.id} controller={controller} id={dialog.id} />
  if (dialog.kind === 'delete') return <DeleteDialog controller={controller} id={dialog.id} />
  return <MergeDialog controller={controller} />
}

export interface BranchesRuntime {
  controller: BranchesController
  dispose(): void
}

export function startBranches(api: FUniver, injector: Injector, store: BranchStore, versions: BranchVersions): BranchesRuntime {
  const controller = new BranchesController(api, injector, store, versions)
  const element = document.createElement('div')
  element.className = 'br-host'
  document.body.appendChild(element)
  const root: Root = createRoot(element)
  root.render(<Host controller={controller} />)
  const offStore = store.subscribe(() => controller.refresh())
  return {
    controller,
    dispose() {
      offStore()
      controller.dispose()
      queueMicrotask(() => root.unmount())
      element.remove()
    },
  }
}
