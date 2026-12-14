/**
 * The plugin runtime chunk: the manager with the browser's stores and the script sandbox.
 * Loaded by src/plugins/index.ts only when there is a plugin to run or the manager opens.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, Injector } from '@univerjs/presets'
import { createSandboxWorker } from '../scripts/sandbox-worker'
import { PluginManager } from './manager'
import type { WorkbookPluginsStore } from './store'
import { indexedDbPluginStore, memoryPluginStore } from './user-store'

export function startPluginManager({ univerAPI, injector, store }: { univerAPI: FUniver; injector: Injector; store: WorkbookPluginsStore }): PluginManager {
  let storage: Storage | null = null
  try {
    storage = globalThis.localStorage ?? null
  } catch {
    storage = null
  }
  return new PluginManager({
    univerAPI,
    injector,
    store,
    userStore: indexedDbPluginStore() ?? memoryPluginStore(),
    createWorker: createSandboxWorker,
    storage,
    ui: { menus: injector.get(IMenuManagerService), icons: injector.get(IconManager), buttonType: MenuItemType.BUTTON },
  })
}
