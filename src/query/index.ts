import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { type ComponentType, createElement, lazy, Suspense } from 'react'
import { connectionsController } from '../connections'
import { loadDataController } from '../data'
import { dataBackend, type DataControllerLike } from './backend'
import { QueryController } from './controller'
import { setQueryController } from './current'
import type { Query, StepType } from './model'
import { QueryStore } from './store'
import { testHooks } from '../app/test-hooks'

const PANEL_COMPONENT = 'queries-connections-panel'
const SIDEBAR_ID = 'queries-connections'

type EditorHost = typeof import('./ui/host')

/**
 * Queries, Power Query-style (Data tab > Get & Transform): From Table/Range,
 * From Connection, Queries & Connections, Edit Query, Refresh All Queries.
 * A query reads a source, applies steps (compiled to DuckDB SQL by compile.ts)
 * and loads the result into cells, a data table, or nowhere.
 *
 * Eager: the store (its resource must be in place before a workbook loads), the
 * controller (connection refreshes re-run dependent queries without any UI) and
 * the ribbon. The editor and the panel are lazy chunks; DuckDB starts on first use.
 *
 * @returns a function that removes everything this installed.
 */
export function installQueries(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = new QueryStore(injector)

  let sidebar: IDisposable | null = null
  const openSidebar = () => {
    if (sidebar || !univerAPI.getActiveWorkbook()) return
    sidebar = univerAPI.openSidebar({
      id: SIDEBAR_ID,
      header: { title: 'Queries & Connections' },
      children: { label: PANEL_COMPONENT },
      width: 420,
      onClose: () => {
        sidebar = null
      },
    })
  }
  let host: Promise<EditorHost> | null = null
  const loadHost = () => (host ??= import('./ui/host'))
  const controller: QueryController = new QueryController(engine, store, {
    backend: dataBackend(() => loadDataController() as unknown as Promise<DataControllerLike>),
    connections: () => connectionsController(),
    openPanel: openSidebar,
    openEditor: (draft: Query, isNew: boolean, form?: StepType) => {
      void loadHost().then((module) => module.openEditor(controller, draft, isNew, form))
    },
  })
  setQueryController(controller)
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookDisposed, () => {
    const open = sidebar
    sidebar = null
    open?.dispose()
    controller.forgetSources(null)
    void host?.then((module) => module.currentEditor()?.close())
  }))

  const Panel = lazy(() => import('./ui/QueriesPanel').then((module) => ({
    default: (() => createElement(module.QueriesPanel, {
      controller,
      onConnections: () => connectionsController()?.openPanel({ mode: 'list' }),
    })) as ComponentType,
  })))
  disposables.push(univerAPI.registerComponent(PANEL_COMPONENT, () => createElement(Suspense, { fallback: createElement('div', null, 'Loading…') }, createElement(Panel))))

  // ---- ribbon
  const icons = injector.get(IconManager)
  const svg = (...children: ReturnType<typeof createElement>[]) =>
    createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
  disposables.push(
    icons.register('query-icon-table', () => svg(
      createElement('rect', { key: 'a', x: 1.5, y: 2.5, width: 9, height: 9, rx: 0.8 }),
      createElement('path', { key: 'b', d: 'M1.5 5.5h9M5 2.5v9' }),
      createElement('path', { key: 'c', d: 'M12 6v6.5M9.8 10.5l2.2 2.2 2.2-2.2' }),
    )),
    icons.register('query-icon-panel', () => svg(
      createElement('path', { key: 'a', d: 'M2 3h12M2 6.5h8M2 10h12M2 13.5h6' }),
      createElement('circle', { key: 'b', cx: 13, cy: 6.5, r: 1.3 }),
    )),
    icons.register('query-icon-edit', () => svg(
      createElement('path', { key: 'a', d: 'M2 4h7M2 7.5h5M2 11h4' }),
      createElement('path', { key: 'b', d: 'M9 13.5l.5-2 4-4 1.5 1.5-4 4z' }),
    )),
    icons.register('query-icon-example', () => svg(
      createElement('path', { key: 'a', d: 'M2 3.5h5M2 7h5M2 10.5h5' }),
      createElement('path', { key: 'b', d: 'M9 7h5M12 5l2 2-2 2' }),
      createElement('path', { key: 'c', d: 'M10 12.5l1.2-3 1.2 3M10.4 11.6h1.6' }),
    )),
    icons.register('query-icon-connection', () => svg(
      createElement('ellipse', { key: 'a', cx: 5.5, cy: 3.5, rx: 3.5, ry: 1.5 }),
      createElement('path', { key: 'b', d: 'M2 3.5v6c0 .8 1.6 1.5 3.5 1.5s3.5-.7 3.5-1.5v-6' }),
      createElement('path', { key: 'c', d: 'M11 9h4M13 7v4' }),
    )),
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
  const fromTable = register('query.from-table', () => controller.fromSelection())
  const fromConnection = register('query.from-connection', () => {
    const connections = controller.connections()
    if (connections.length === 1) controller.createFrom({ kind: 'connection', connectionId: connections[0].id })
    else openSidebar()
  })
  const cleanByExample = register('query.clean-by-example', async () => {
    const opened = controller.cleanByExampleFromSelection()
    if (!opened) return
    // The editor is opened through the same lazy chunk; by then it is the current one.
    const module = await loadHost()
    const editor = module.currentEditor()
    if (editor?.state.draft.id === opened.draft.id) editor.openByExampleWhenReady('replace', opened.columnIndex)
  })
  const panel = register('query.open-panel', () => openSidebar())
  const edit = register('query.edit', () => {
    const query = controller.queryAtSelection() ?? (controller.list().length === 1 ? controller.list()[0] : null)
    if (query) controller.edit(query.id)
    else {
      openSidebar()
      if (!controller.list().length) univerAPI.showMessage({ content: 'This workbook has no queries yet. Use From Table/Range to make one.', type: 'info' as never })
    }
  })
  const refreshAll = register('query.refresh-all', () => controller.refreshAll({ interactive: true }))
  // Get Data › Merge Queries… / Append Queries… (Excel's Combine Queries): a new query, from a first table picked in a dialog.
  const mergeQueries = register('query.merge-queries', async () => (await loadHost()).openCombine(controller, 'merge'))
  const appendQueries = register('query.append-queries', async () => (await loadHost()).openCombine(controller, 'append'))

  const button = (id: string, order: number, title: string, tooltip: string, icon?: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, icon }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.data': {
      'ribbon.data.connections': {
        ...button(fromTable, 10, 'From Table/Range', 'Make a query from the selected cells or table, to clean and reshape them in the Query Editor', 'query-icon-table'),
        ...button(fromConnection, 11, 'From Connection', 'Make a query from a data connection\'s result', 'query-icon-connection'),
        ...button(cleanByExample, 11.5, 'Clean by Example', 'Clean the selected column by typing what a few rows should look like: a query with the steps that do it', 'query-icon-example'),
        'connections.menu.get-data': {
          ...button(mergeQueries, 20, 'Combine: Merge Queries…', 'A new query joining two queries or tables on matching columns (left, right, full, inner, anti; exact or fuzzy)'),
          ...button(appendQueries, 21, 'Combine: Append Queries…', 'A new query stacking the rows of two or more queries or tables, columns matched by name or position'),
        },
      },
      'ribbon.data.queries': {
        order: -0.5,
        title: 'Queries & Connections',
        ...button(panel, 12, 'Queries & Connections', 'List, edit and refresh the queries of this workbook', 'query-icon-panel'),
        ...button(edit, 13, 'Edit Query', 'Open the query that loaded the selected cells in the Query Editor', 'query-icon-edit'),
        ...button(refreshAll, 14, 'Refresh All Queries', 'Run every query again (after refreshing their data connections)', 'query-icon-refresh'),
      },
    },
  })

  // Handle for automated tests and console use in development builds, next to `window.__sheet`.
  if (testHooks()) {
    ;(window as unknown as { __query?: unknown }).__query = Object.assign(controller, {
      /** The open editor (or null), once its chunk loaded. */
      editor: async () => (await loadHost()).currentEditor(),
    })
  }

  return () => {
    sidebar?.dispose()
    sidebar = null
    void host?.then((module) => module.disposeEditorHost())
    setQueryController(null)
    controller.dispose()
    disposables.forEach((d) => d.dispose())
    store.dispose()
    if (testHooks()) delete (window as unknown as { __query?: unknown }).__query
  }
}
