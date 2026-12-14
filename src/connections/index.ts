import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { TableManager } from '@univerjs/sheets-table'
import { type ComponentType, createElement, lazy, Suspense } from 'react'
import { loadDataController } from '../data'
import { ConnectionsController, type DuckDbTarget } from './controller'
import type { ConnectionKind } from './model'
import { setTableManagerToken } from './sheet'
import { ConnectionStore } from './store'

const PANEL_COMPONENT = 'data-connections-panel'

let current: ConnectionsController | null = null
/** The running connections controller (src/query refreshes connection sources and follows their refreshes through it). */
export function connectionsController(): ConnectionsController | null {
  return current
}
const SIDEBAR_ID = 'data-connections'

/**
 * Data connections (Data tab > Get Data, Connections, Refresh All): CSV/JSON
 * from a URL, REST APIs, Google Sheets and Postgres, loaded into cells or into a
 * DuckDB data table, refreshed by hand, on open or on a timer. The server does
 * the fetching (server/connections/); see docs/data-connections.md.
 *
 * Eager: the store (its resource must be in place before a workbook loads), the
 * controller (on-open and timed refresh run without the panel) and the ribbon.
 * The panel is a lazy chunk.
 *
 * @returns a function that removes everything this installed.
 */
export function installConnections(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  setTableManagerToken(TableManager)
  const store = new ConnectionStore(injector)

  let sidebar: IDisposable | null = null
  const openSidebar = () => {
    if (sidebar || !univerAPI.getActiveWorkbook()) return
    sidebar = univerAPI.openSidebar({
      id: SIDEBAR_ID,
      header: { title: 'Data Connections' },
      children: { label: PANEL_COMPONENT },
      width: 460,
      onClose: () => {
        sidebar = null
      },
    })
  }
  const controller = new ConnectionsController(engine, store, {
    duckdb: () => loadDataController() as unknown as Promise<DuckDbTarget>,
    openPanel: openSidebar,
  })
  current = controller
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookDisposed, () => {
    const open = sidebar
    sidebar = null
    open?.dispose()
  }))

  const Panel = lazy(() => import('./ui/ConnectionsPanel').then((module) => ({ default: (() => createElement(module.ConnectionsPanel, { controller })) as ComponentType })))
  disposables.push(univerAPI.registerComponent(PANEL_COMPONENT, () => createElement(Suspense, { fallback: createElement('div', null, 'Loading…') }, createElement(Panel))))

  // ---- ribbon
  const icons = injector.get(IconManager)
  const svg = (...children: ReturnType<typeof createElement>[]) =>
    createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
  disposables.push(
    icons.register('connections-icon-get', () => svg(
      createElement('ellipse', { key: 'a', cx: 6, cy: 3.5, rx: 4, ry: 1.6 }),
      createElement('path', { key: 'b', d: 'M2 3.5v6c0 .9 1.8 1.6 4 1.6M10 3.5v3' }),
      createElement('path', { key: 'c', d: 'M12 8.5v6M9.5 12l2.5 2.5 2.5-2.5' }),
    )),
    icons.register('connections-icon-panel', () => svg(
      createElement('rect', { key: 'a', x: 1.5, y: 2.5, width: 5, height: 4, rx: 0.8 }),
      createElement('rect', { key: 'b', x: 9.5, y: 9.5, width: 5, height: 4, rx: 0.8 }),
      createElement('path', { key: 'c', d: 'M6.5 4.5h3.5a1.5 1.5 0 0 1 1.5 1.5v3.5' }),
    )),
    icons.register('connections-icon-refresh', () => svg(createElement('path', { d: 'M13 8a5 5 0 1 1-1.5-3.6M13 2.5v2.5h-2.5' }))),
  )

  const commands = injector.get(ICommandService)
  const register = (id: string, run: () => unknown) => {
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: () => {
        Promise.resolve().then(run).catch((error: unknown) => univerAPI.showMessage({ content: error instanceof Error ? error.message : String(error), type: 'error' as never }))
        return true
      },
    }))
    return id
  }
  const create = (kind: ConnectionKind) => () => controller.openPanel({ mode: 'create', kind })
  const getUrl = register('connections.get-data.url', create('url-csv'))
  const getRest = register('connections.get-data.rest', create('rest'))
  const getSheets = register('connections.get-data.google-sheets', create('google-sheets'))
  const getDb = register('connections.get-data.postgres', create('postgres'))
  const panel = register('connections.open-panel', () => controller.openPanel({ mode: 'list' }))
  const refreshAll = register('connections.refresh-all', () => controller.refreshAll({ interactive: true }))

  const button = (id: string, order: number, title: string, tooltip: string, icon?: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, icon }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.data': {
      'ribbon.data.connections': {
        order: -1,
        title: 'Get & Transform Data',
        'connections.menu.get-data': {
          order: 0,
          menuItemFactory: () => ({ id: 'connections.menu.get-data', type: MenuItemType.SUBITEMS, title: 'Get Data', tooltip: 'Load data from a web address, an API, a Google Sheet or a database', icon: 'connections-icon-get' }),
          ...button(getUrl, 0, 'From URL (CSV/JSON)', 'Load a CSV or JSON file from a web address'),
          ...button(getRest, 1, 'From REST API', 'Load JSON or CSV from an API (keys stay on the server)'),
          ...button(getSheets, 2, 'From Google Sheets', 'Load a shared or published Google Sheet'),
          ...button(getDb, 3, 'From Database (Postgres)', 'Run a read-only query on a database configured on the server'),
        },
      },
      // Excel's "Queries & Connections" group (queries and Edit Links join it from their own modules).
      'ribbon.data.queries': {
        order: -0.5,
        title: 'Queries & Connections',
        ...button(refreshAll, 0, 'Refresh All Connections', 'Fetch the data of every connection again', 'connections-icon-refresh'),
        ...button(panel, 2, 'Connections', 'List, edit and refresh the data connections of this workbook', 'connections-icon-panel'),
      },
    },
  })

  // Handle for automated tests and console use in development builds, next to `window.__sheet`.
  if (import.meta.env.DEV) (window as unknown as { __connections?: unknown }).__connections = controller

  return () => {
    sidebar?.dispose()
    sidebar = null
    controller.dispose()
    if (current === controller) current = null
    disposables.forEach((d) => d.dispose())
    store.dispose()
    if (import.meta.env.DEV) delete (window as unknown as { __connections?: unknown }).__connections
  }
}
