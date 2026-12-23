import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'

type Controller = import('./runtime').MapController

export const MODEL_MAP_COMMAND = 'sheet-audit.model-map'
export const TRACE_NUMBER_COMMAND = 'sheet-audit.trace-number'

/** Menu icons: 16-unit line drawings in the current text colour. */
const ICONS: Record<string, string[]> = {
  'sheet-audit-icon-model-map': ['M1.5 3h4v3h-4zM10.5 2h4v3h-4zM10.5 11h4v3h-4zM6 9.5h4v3H6z', 'M5.5 4.5h2.5l2.5-1M5.5 4.5l1.5 5M10 11l.5 1.5M12.5 5v6'],
  'sheet-audit-icon-trace-number': ['M2 2.5h5v3H2z', 'M4 5.5v3h3M4 8.5v4h3', 'M7 7h5v3H7zM7 11h5v3H7z'],
}

function icon(paths: string[]) {
  return () => createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true, fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round' },
    ...paths.map((d, i) => createElement('path', { key: i, d })),
  )
}

/**
 * The Model Map (Formulas › Model Map: a diagram of how the workbook flows, from inputs
 * through calculations to outputs, per sheet) and Trace This Number (Formulas tab and the
 * cell menu: a report sheet of everything that feeds the active cell). Both are built in
 * the formula worker from the audit engine's reference graph (map/model.ts,
 * map/trace-tree.ts); the drawing and the report are a lazy chunk (runtime.tsx).
 *
 * Nothing is saved with the workbook: the map is worked out each time it is opened or
 * refreshed, and the report is an ordinary sheet.
 *
 * @returns a function that removes everything this installed.
 */
export function installModelMap(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null
  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      if (!disposed) controller = runtime.startModelMap(engine)
      return controller
    })
    return loading
  }

  const icons = injector.get(IconManager)
  for (const [key, paths] of Object.entries(ICONS)) disposables.push(icons.register(key, icon(paths)))

  const commands = injector.get(ICommandService)
  const register = (id: string, run: (c: Controller) => unknown) => disposables.push(commands.registerCommand({
    id,
    type: CommandType.COMMAND,
    handler: () => {
      void load().then((loaded) => loaded && loaded.guard(() => run(loaded)))
      return true
    },
  }))
  register(MODEL_MAP_COMMAND, (c) => c.open())
  register(TRACE_NUMBER_COMMAND, (c) => c.traceNumber())

  const button = (id: string, order: number, title: string, tooltip: string, iconKey?: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, icon: iconKey }) },
  })
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    'ribbon.formulas': {
      'ribbon.formulas.auditing': {
        ...button(MODEL_MAP_COMMAND, 9, 'Model Map', 'A diagram of how the workbook flows: blocks of inputs, calculations and outputs on each sheet and the links between them', 'sheet-audit-icon-model-map'),
        ...button(TRACE_NUMBER_COMMAND, 10, 'Trace This Number', 'A report sheet listing everything that feeds the active cell, with links back to each cell', 'sheet-audit-icon-trace-number'),
      },
    },
  })
  menus.mergeMenu({
    'contextMenu.mainArea': {
      'contextMenu.data': {
        ...button(TRACE_NUMBER_COMMAND, 45, 'Trace This Number', 'A report sheet of everything that feeds this cell', 'sheet-audit-icon-trace-number'),
      },
    },
  })

  if (import.meta.env.DEV) {
    (window as unknown as { __modelMap?: unknown }).__modelMap = new Proxy({}, {
      get: (_target, name: string) => async (...args: unknown[]) => {
        const loaded = await load()
        if (!loaded) throw new Error('The spreadsheet has been closed.')
        const member = (loaded.api as unknown as Record<string, unknown>)[name]
        if (typeof member !== 'function') throw new Error(`window.__modelMap has no "${name}". Try: ${Object.keys(loaded.api).join(', ')}`)
        return (member as (...a: unknown[]) => unknown)(...args)
      },
    })
  }

  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
    if (import.meta.env.DEV) delete (window as unknown as { __modelMap?: unknown }).__modelMap
  }
}
