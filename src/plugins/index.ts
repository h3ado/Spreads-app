/**
 * Plugins (src/plugins/): packages (`*.saplugin.json`) that add functions, commands, ribbon
 * buttons and panels, each running in its own script sandbox with the permissions the user
 * agreed to. Called once on the UI thread.
 *
 * Eager and small: the per-workbook store (it must claim `SHEET_PLUGINS_PLUGIN` before a
 * workbook loads) and the Developer › Plugins button. Everything else (the manager, the
 * sandboxes, the dialogs) is a lazy chunk, loaded only when a plugin is installed for this
 * user, a workbook carries plugins, or the manager opens: with no plugins nothing more loads.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import type { PluginManager } from './manager'
import { WorkbookPluginsStore } from './store'
import { hasUserPlugins } from './user-store'

export const OPEN_PLUGIN_MANAGER = 'plugins.open-manager'
export const BROWSE_PLUGINS = 'plugins.browse'
/** Developer › Plugins ▾ (a dropdown: Browse Plugins…, Manage Plugins…). */
export const PLUGINS_MENU = 'plugins.menu'

let current: Promise<PluginManager> | null = null

/** The running app's plugin manager, if it was loaded. */
export function pluginManagerIfLoaded(): Promise<PluginManager> | null {
  return current
}

export function installPlugins(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univer, univerAPI } = engine
  const injector = univer.__getInjector()
  const store = new WorkbookPluginsStore(injector)
  const disposables: IDisposable[] = []
  let disposed = false
  let manager: Promise<PluginManager> | null = null

  const load = (): Promise<PluginManager> => {
    manager ??= import('./runtime').then(({ startPluginManager }) => {
      const m = startPluginManager({ univerAPI, injector, store })
      if (disposed) m.dispose()
      else m.reconcile()
      return m
    })
    current = manager
    return manager
  }

  disposables.push({ dispose: store.subscribe((event) => {
    if (event.type !== 'unloaded' && store.get(event.unitId).plugins.length) void load()
  }) })
  // Plugins installed "for me" start once the grid is up, when the browser is idle.
  if (hasUserPlugins()) {
    const start = () => {
      if (!disposed) void load()
    }
    if (typeof requestIdleCallback === 'function') requestIdleCallback(start, { timeout: 2000 })
    else setTimeout(start, 300)
  }

  const commands = injector.get(ICommandService)
  disposables.push(commands.registerCommand({
    id: OPEN_PLUGIN_MANAGER,
    type: CommandType.COMMAND,
    handler: () => {
      void load().then((m) => m.openManager())
      return true
    },
  }))
  disposables.push(commands.registerCommand({
    id: BROWSE_PLUGINS,
    type: CommandType.COMMAND,
    handler: () => {
      void load().then((m) => m.openBrowser())
      return true
    },
  }))
  disposables.push(injector.get(IconManager).register('plugins-manager-icon', () => createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('path', { d: 'M2.5 6.5h3v-2a1.5 1.5 0 0 1 3 0v2h3v3h-2a1.5 1.5 0 0 0 0 3h2v2h-9z' }))))
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.developer': {
        'ribbon.developer.plugins': {
          order: 2,
          title: 'Plugins',
          [PLUGINS_MENU]: {
            order: 0,
            menuItemFactory: () => ({ id: PLUGINS_MENU, type: MenuItemType.SUBITEMS, title: 'Plugins', icon: 'plugins-manager-icon', tooltip: 'Browse the plugin directory, or install, update and manage plugins' }),
            [BROWSE_PLUGINS]: { order: 0, menuItemFactory: () => ({ id: BROWSE_PLUGINS, type: MenuItemType.BUTTON, title: 'Browse Plugins…', icon: 'plugins-manager-icon', tooltip: 'Plugins made for this app and shipped with it: install, update or remove them' }) },
            [OPEN_PLUGIN_MANAGER]: { order: 1, menuItemFactory: () => ({ id: OPEN_PLUGIN_MANAGER, type: MenuItemType.BUTTON, title: 'Manage Plugins…', icon: 'plugins-manager-icon', tooltip: 'Installed plugins, and installing from a .saplugin.json file' }) },
          },
        },
      },
    },
  })

  if (import.meta.env.DEV) {
    ;(window as unknown as { __plugins?: unknown }).__plugins = {
      store,
      manager: () => load(),
      /** Installs a plugin file's text without the dialog (tests): `scope` 'user' or 'workbook'. */
      install: async (text: string, scope: 'user' | 'workbook' = 'user', options: { network?: boolean; remember?: boolean } = {}) => {
        const m = await load()
        const prepared = await m.prepare(text)
        if (!prepared.ok) return prepared.errors.join(' ')
        return m.install(prepared.manifest, scope, options)
      },
      entries: async () => (await load()).entries().map((e) => ({ key: e.key, id: e.manifest.id, version: e.manifest.version, scope: e.scope, status: e.status, error: e.error, functions: e.functions, clashes: e.clashes, network: e.network })),
      open: async () => (await load()).openManager(),
      browse: async () => (await load()).openBrowser(),
      /** The bundled directory's entries. */
      directory: async () => (await load()).directory(),
      /** Installs a directory plugin without the dialog (fetch, SHA-256 check, then install). */
      installFromDirectory: async (id: string, scope: 'user' | 'workbook' = 'user') => {
        const m = await load()
        const prepared = await m.prepareFromDirectory(id)
        if (!prepared.ok) return prepared.errors.join(' ')
        return m.install(prepared.manifest, scope, { origin: prepared.origin })
      },
      /** Tests: trust an Ed25519 public key (raw, base64) generated for this run. */
      trustTestKey: async (name: string, publicKey: string) => (await load()).trustTestPublisher(name, publicKey),
    }
  }

  return () => {
    disposed = true
    disposables.forEach((d) => d.dispose())
    void manager?.then((m) => m.dispose())
    if (current === manager) current = null
    store.dispose()
  }
}
