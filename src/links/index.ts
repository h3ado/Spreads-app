/**
 * References to other workbooks (Data > Workbook Links, which opens the Edit Links dialog). Called once on the UI
 * thread after the grid starts.
 *
 * Eager (small): the link-cache store (its resource must be in place before a
 * workbook loads), handing the cache to the formula worker and recalculating
 * when it changes, and noticing typed references to new files. The Edit Links
 * dialog is a separate chunk.
 *
 * `window.__links` (dev builds): `list()`, `state()`, `uses(file?)`,
 * `update(file, { name, bytes })`, `changeSource(from, { name, bytes })`,
 * `breakLink(file)`, `open()`.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IConfigService } from '@univerjs/presets'
import { createElement } from 'react'
import { LINKS_CACHE_MESSAGE, setLinkBooks } from './function'
import { findExternalReferences } from './refs'
import { LinksService } from './service'
import { LinksStore } from './store'

type Controller = import('./runtime').LinksController

export const EDIT_LINKS_COMMAND = 'links.edit-links'
const ICON = 'links-edit-icon'

function LinkIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('path', { key: 'a', d: 'M6.5 9.5l3-3' }),
    createElement('path', { key: 'b', d: 'M7.5 4.5l1-1a2.5 2.5 0 0 1 3.5 3.5l-1 1M8.5 11.5l-1 1a2.5 2.5 0 0 1-3.5-3.5l1-1' }),
  )
}

export function installLinks(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = new LinksStore(injector)
  const service = new LinksService(univerAPI, store)
  let disposed = false

  // ---- the cache, on this thread and in the formula worker
  const worker = (injector.get(IConfigService).getConfig('rpc.main-thread.config') as { workerURL?: unknown } | undefined)?.workerURL
  let recalcTimer = 0
  let hadLinks = false
  const sync = () => {
    const books = store.all().flatMap((state) => state.books)
    setLinkBooks(books)
    if (typeof Worker !== 'undefined' && worker instanceof Worker) worker.postMessage({ type: LINKS_CACHE_MESSAGE, books })
    // Only recalculate when there are (or were) links: an ordinary workbook load costs nothing.
    if (!books.length && !hadLinks) return
    hadLinks = books.length > 0
    clearTimeout(recalcTimer)
    recalcTimer = window.setTimeout(() => univerAPI.getFormula().executeCalculation(), 30)
  }
  disposables.push({ dispose: () => clearTimeout(recalcTimer) })
  disposables.push({ dispose: store.subscribe(sync) })

  // ---- a typed formula naming a new file creates its link entry (status "missing")
  disposables.push(univerAPI.addEvent(univerAPI.Event.CommandExecuted, ({ id, params }) => {
    if (id !== 'sheet.mutation.set-range-values') return
    const cellValue = (params as { cellValue?: Record<string, Record<string, { f?: string | null } | null>> } | undefined)?.cellValue
    const files = new Set<string>()
    for (const row of Object.values(cellValue ?? {})) {
      for (const cell of Object.values(row ?? {})) {
        if (typeof cell?.f === 'string' && cell.f.includes('[')) for (const ref of findExternalReferences(cell.f)) files.add(ref.file)
      }
    }
    // After the edit has finished (a mutation inside a mutation would join its undo entry).
    if (files.size) queueMicrotask(() => !disposed && service.ensureEntries([...files]))
  }))

  // ---- ribbon and dialog
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null
  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      if (!disposed) controller = runtime.startLinks(univerAPI, service, store)
      return controller
    })
    return loading
  }
  disposables.push(injector.get(IconManager).register(ICON, LinkIcon))
  disposables.push(injector.get(ICommandService).registerCommand({
    id: EDIT_LINKS_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      void load().then((loaded) => loaded?.show())
      return true
    },
  }))
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.data': {
        // In Excel's "Queries & Connections" group, with the connections and queries.
        'ribbon.data.queries': {
          order: -0.5,
          title: 'Queries & Connections',
          [EDIT_LINKS_COMMAND]: {
            order: 0,
            menuItemFactory: () => ({ id: EDIT_LINKS_COMMAND, type: MenuItemType.BUTTON, icon: ICON, title: 'Workbook Links', tooltip: 'Workbooks this one refers to: update their values, change source, break links' }),
          },
        },
      },
    },
  })

  if (import.meta.env.DEV) {
    const bytesOf = (file: { name: string; bytes: Uint8Array | ArrayBuffer | number[] }) => ({ name: file.name, bytes: file.bytes instanceof Uint8Array ? file.bytes : new Uint8Array(file.bytes as ArrayBuffer) })
    ;(window as unknown as { __links?: unknown }).__links = {
      list: () => service.list(),
      state: () => service.state(),
      uses: (file?: string) => service.uses(file),
      update: async (file: string, source?: { name: string; bytes: Uint8Array }) => (await load())?.update(file, source ? bytesOf(source) : undefined),
      changeSource: async (from: string, source?: { name: string; bytes: Uint8Array }) => (await load())?.changeSource(from, source ? bytesOf(source) : undefined),
      breakLink: (file: string) => service.breakLink(file),
      open: async () => (await load())?.show(),
      store,
    }
  }

  return () => {
    disposed = true
    controller?.dispose()
    disposables.forEach((d) => d.dispose())
    store.dispose()
  }
}
