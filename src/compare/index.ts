/**
 * Workbook compare (Review > Compare Workbooks). Called once on the UI thread
 * after the grid starts. Only the ribbon button and the command are loaded at
 * startup; the compare itself and its dialog are a separate chunk.
 *
 * `window.__compare` (dev builds): `open()`, `choose(side, choice)`, `run()`,
 * `compare(before, after)`, `result()`, `reportBytes('xlsx' | 'csv')`, `close()`.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'

type Controller = import('./runtime').CompareController
type Source = import('./sources').CompareSource

let loader: (() => Promise<Controller | null>) | null = null

/** Opens Compare Workbooks on two given sides (used by src/branches). False when compare is not installed. */
export async function compareSources(before: Source, after: Source): Promise<boolean> {
  const controller = await loader?.()
  if (!controller) return false
  await controller.showWith(before, after)
  return true
}

export const COMPARE_COMMAND = 'compare.open'
const ICON = 'compare-workbooks-icon'

function CompareIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('path', { key: 'a', d: 'M1.5 2.5h5v11h-5zM9.5 2.5h5v11h-5z' }),
    createElement('path', { key: 'b', d: 'M3 6h2M3 8.5h2M11 6h2M11 8.5h2', strokeWidth: 0.9 }),
    createElement('path', { key: 'c', d: 'M9.6 10.5h4.8', stroke: 'currentColor', strokeWidth: 2.2, opacity: 0.45 }),
  )
}

export function installCompare(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null
  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      if (!disposed) controller = runtime.startCompare(univerAPI)
      return controller
    })
    return loading
  }
  loader = load

  disposables.push(injector.get(IconManager).register(ICON, CompareIcon))
  disposables.push(injector.get(ICommandService).registerCommand({
    id: COMPARE_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      void load().then((loaded) => loaded?.show())
      return true
    },
  }))
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.review': {
        'ribbon.review.compare': {
          order: 2,
          title: 'Compare',
          [COMPARE_COMMAND]: {
            order: 0,
            menuItemFactory: () => ({ id: COMPARE_COMMAND, type: MenuItemType.BUTTON, icon: ICON, title: 'Compare Workbooks', tooltip: 'Compare this workbook with a file or a saved version, or two files' }),
          },
        },
      },
    },
  })

  if (import.meta.env.DEV) {
    (window as unknown as { __compare?: unknown }).__compare = {
      open: async () => (await load())?.show(),
      close: async () => (await load())?.close(),
      choose: async (side: 'before' | 'after', choice: import('./runtime').SideChoice) => (await load())?.choose(side, choice),
      run: async () => (await load())?.run(),
      compare: async (before: unknown, after: unknown) => (await load())?.compare(before as never, after as never),
      result: async () => (await load())?.state.result ?? null,
      reportBytes: async (format: 'xlsx' | 'csv') => (await load())?.reportBytes(format),
      controller: () => load(),
    }
  }

  return () => {
    disposed = true
    if (loader === load) loader = null
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
  }
}
