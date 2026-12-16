/**
 * Notebooks: document pages inside the workbook that mix prose with live
 * spreadsheet content (src/notebook/model.ts). Called once on the UI thread
 * after the grid starts.
 *
 * Eager (small): the store (its resource must be in place when a workbook
 * loads), the commands, the View › Notebook ribbon button, the "Notebook" tab
 * beside the sheet tabs, and an empty host in Univer's content area (over the
 * grid canvas, under the formula bar and above the sheet tabs). The page
 * itself, the live evaluator, export and the charts it draws are a separate
 * chunk (runtime.tsx), loaded the first time a notebook opens.
 *
 * Why an overlay of the grid area rather than a real sheet tab: Univer 1.6.3's
 * sheet bar only lists worksheets and has no extension point for other kinds
 * of tab, and a notebook is not a worksheet (it must not appear in formulas,
 * sheet lists or exports as a sheet). So the "Notebook" tab is a button placed
 * after the sheet tabs, and the page swaps in for the grid while it is open;
 * clicking any sheet tab goes back to the grid.
 *
 * `window.__notebook` (dev builds): `open()`, `close()`, `state()`, `store`,
 * `notebooks()`, `create(title)`, `live()` and `controller()` (once loaded).
 *
 * @returns a function that removes everything this installed.
 */
import { setNotebookSource } from '../present/sources'
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { type ComponentType, createElement, lazy, Suspense, useSyncExternalStore } from 'react'
import { newNotebook, type Notebook } from './model'
import { NotebookStore } from './store'
import { NotebookUiState } from './ui-state'
import './ui/notebook.css'

type Runtime = typeof import('./runtime')

export const NOTEBOOK_TOGGLE = 'notebook.toggle'
const ICON = 'notebook-icon'

function NotebookIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('path', { key: 'a', d: 'M3.5 1.5h8a1 1 0 0 1 1 1v11a1 1 0 0 1-1 1h-8z' }),
    createElement('path', { key: 'b', d: 'M3.5 1.5v13M2 4h3M2 8h3M2 12h3' }),
    createElement('path', { key: 'c', d: 'M7 5h3.5M7 7.5h3.5M7 10l1.2-1.4 1 .9 1.3-1.8', strokeWidth: 1 }),
  )
}

export function installNotebook(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = new NotebookStore(injector)
  const ui = new NotebookUiState()
  let disposed = false
  let runtime: Runtime | null = null
  let loading: Promise<Runtime> | null = null
  const load = (): Promise<Runtime> => {
    loading ??= import('./runtime').then((module) => {
      if (!disposed) runtime = module
      return module
    })
    return loading
  }
  const unitId = () => univerAPI.getActiveWorkbook()?.getId() ?? ''

  // The page, mounted in Univer's content area; empty until a notebook opens.
  const Page = lazy(() => load().then((module) => ({ default: module.bindNotebookView(engine, store, ui) as ComponentType })))
  function NotebookHost() {
    const open = useSyncExternalStore(ui.subscribe, () => ui.state.open)
    if (!open) return null
    return createElement(Suspense, { fallback: createElement('div', { className: 'nb-host nb-host--loading', role: 'status' }, 'Opening the notebook…') }, createElement(Page))
  }
  const api = univerAPI as FUniver & { registerUIPart?: (key: string, component: ComponentType) => IDisposable }
  if (api.registerUIPart) disposables.push(api.registerUIPart('content', NotebookHost))

  disposables.push(injector.get(IconManager).register(ICON, NotebookIcon))
  disposables.push(injector.get(ICommandService).registerCommand({
    id: NOTEBOOK_TOGGLE,
    type: CommandType.COMMAND,
    handler: () => {
      if (ui.state.open) ui.close()
      else ui.open()
      return true
    },
  }))
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.view': {
        'ribbon.view.notebook': {
          order: 80,
          title: 'Notebook',
          [NOTEBOOK_TOGGLE]: {
            order: 0,
            menuItemFactory: () => ({
              id: NOTEBOOK_TOGGLE, type: MenuItemType.BUTTON, icon: ICON, title: 'Notebook',
              tooltip: 'A document page that mixes text with live values, tables and charts from this workbook',
            }),
          },
        },
      },
    },
  })

  // Back to the grid when another workbook opens or a sheet is chosen.
  disposables.push(univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, () => {
    if (ui.state.open && !ui.state.picking) ui.close()
  }))
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookCreated, () => ui.close()))
  disposables.push({ dispose: store.subscribe((event) => {
    if (event.type === 'unloaded' && event.unitId === ui.state.unitId) ui.close()
  }) })

  const tab = mountSheetBarTab(ui)

  // Export › PowerPoint / Word (src/present) lists notebooks and exports one without opening it.
  setNotebookSource({
    list: () => store.get(unitId()).notebooks.map((n) => ({ id: n.id, title: n.title })),
    snapshot: async (id) => (await load()).ensureController(engine, store, ui).snapshot(id),
  })
  disposables.push({ dispose: () => setNotebookSource(null) })

  if (import.meta.env.DEV) {
    ;(window as unknown as { __notebook?: unknown }).__notebook = {
      open: (notebookId?: string) => ui.open(notebookId),
      close: () => ui.close(),
      state: () => ui.state,
      store,
      notebooks: () => store.get(unitId()).notebooks,
      create: (title = 'Notebook', blocks: Notebook['blocks'] = []) => {
        const notebook = newNotebook(title, blocks)
        store.set(unitId(), notebook.id, notebook)
        return notebook.id
      },
      live: () => runtime?.currentLive() ?? null,
      controller: () => runtime?.currentController() ?? null,
      ready: () => load(),
    }
  }

  return () => {
    disposed = true
    runtime?.disposeNotebookRuntime()
    tab.dispose()
    ui.close()
    disposables.forEach((d) => d.dispose())
    store.dispose()
  }
}

/**
 * The "Notebook" tab after the sheet tabs. Univer's sheet bar has no slot for it,
 * so a button is placed next to its tab strip and put back whenever Univer
 * re-renders the bar.
 */
function mountSheetBarTab(ui: NotebookUiState): IDisposable {
  if (typeof document === 'undefined') return { dispose() {} }
  const button = document.createElement('button')
  button.type = 'button'
  button.className = 'nb-sheet-tab'
  button.dataset.notebookTab = 'true'
  button.title = 'Notebook: text with live values, tables and charts (View › Notebook)'
  button.innerHTML = '<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3.5 1.5h8a1 1 0 0 1 1 1v11a1 1 0 0 1-1 1h-8zM3.5 1.5v13M2 4h3M2 8h3M2 12h3"/></svg>'
  const label = document.createElement('span')
  label.textContent = 'Notebook'
  button.appendChild(label)
  const sync = () => {
    button.setAttribute('aria-pressed', ui.state.open ? 'true' : 'false')
    button.classList.toggle('nb-sheet-tab--active', ui.state.open)
  }
  button.addEventListener('click', () => (ui.state.open ? ui.close() : ui.open()))
  const offUi = ui.subscribe(sync)
  sync()
  let frame = 0
  const place = () => {
    frame = 0
    // The tab strip sits in a clipped wrapper; the button goes right after that wrapper.
    const strip = document.querySelector('[data-u-comp=slide-tab-bar]')?.parentElement
    if (!strip?.parentElement) return
    if (button.previousElementSibling !== strip) strip.after(button)
  }
  // A sheet tab clicked while the notebook is open goes back to the grid (also for the sheet already active).
  const onClick = (event: MouseEvent) => {
    if (!ui.state.open || ui.state.picking) return
    const target = event.target as Element | null
    if (target?.closest?.('[data-u-comp=slide-tab-item]')) ui.close()
  }
  document.addEventListener('click', onClick, true)
  const observer = new MutationObserver(() => {
    if (!frame && !button.isConnected) frame = requestAnimationFrame(place)
  })
  observer.observe(document.body, { childList: true, subtree: true })
  place()
  return {
    dispose() {
      observer.disconnect()
      if (frame) cancelAnimationFrame(frame)
      document.removeEventListener('click', onClick, true)
      offUi()
      button.remove()
    },
  }
}
