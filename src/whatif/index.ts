import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { RiskStore } from '../risk/store'
import { WhatIfStore } from './store'
import { setWhatIfLoader } from './current'
import { testHooks } from '../app/test-hooks'

type Runtime = typeof import('./runtime')
type Controller = import('./runtime').WhatIfController
export type WhatIfTool = 'scenario-manager' | 'goal-seek' | 'data-table' | 'forecast-sheet' | 'sensitivity' | 'monte-carlo'

const WHATIF_ICON = 'sheet-whatif-icon'
const FORECAST_ICON = 'sheet-forecast-icon'

const svg = (...children: ReturnType<typeof createElement>[]) =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)

/** A grid with a question mark: "what if this cell were different?". */
function WhatIfIcon() {
  return svg(
    createElement('path', { key: 'grid', d: 'M2 2.5h7.5M2 6.5h5M2 10.5h5M2 2.5v11.5h5M6 2.5v11.5' }),
    createElement('path', { key: 'mark', d: 'M10.2 7.4a2 2 0 1 1 3 1.7c-.7.5-1 .9-1 1.7' }),
    createElement('circle', { key: 'dot', cx: 12.2, cy: 13.2, r: 0.5, fill: 'currentColor', stroke: 'none' }),
  )
}

/** A line that continues, dashed, into a widening band. */
function ForecastIcon() {
  return svg(
    createElement('path', { key: 'axes', d: 'M2 2v11.5h12' }),
    createElement('path', { key: 'history', d: 'M3.5 10.5l2.2-3 2 1.6 1.8-2.6' }),
    createElement('path', { key: 'forecast', d: 'M9.5 6.5l4-2.2', strokeDasharray: '1.6 1.6' }),
    createElement('path', { key: 'band', d: 'M9.5 6.5l4-4M9.5 6.5l4 .6', strokeWidth: 0.7, opacity: 0.6 }),
  )
}

/**
 * What-if analysis: Goal Seek, Data Tables, Scenario Manager and Forecast Sheet, and risk
 * analysis (Sensitivity, Monte Carlo; src/risk).
 * Called once on the UI thread after the grid starts. Workbooks are replaced when the
 * user opens a file or starts a new one, so anything installed here must follow the
 * active workbook rather than capture it.
 *
 * Loaded at startup: the ribbon entries, and the store that reads data tables and
 * scenarios out of an opened file. The tools themselves (solver, evaluator glue,
 * dialogs) are a separate chunk, fetched the first time one is used or when a
 * workbook that contains data tables is opened, since those must be kept calculated.
 *
 * @returns a function that removes everything this installed.
 */
export function installWhatIf(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = new WhatIfStore(injector)
  // Risk analysis (src/risk) shares this feature's chunk; its saved Monte Carlo set-up must load with the file.
  const riskStore = new RiskStore(injector)
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Runtime> | null = null

  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      // The grid may have been torn down while the chunk was downloading.
      if (!disposed) controller = runtime.startWhatIf(engine, store, riskStore)
      return runtime
    })
    return loading.then(() => controller)
  }
  setWhatIfLoader(load)

  // A workbook with data tables needs them recalculated as soon as it opens.
  disposables.push({ dispose: store.subscribe((event) => {
    if (event.type === 'loaded' && store.hasTables(event.unitId)) void load()
  }) })

  disposables.push(injector.get(IconManager).register(WHATIF_ICON, WhatIfIcon), injector.get(IconManager).register(FORECAST_ICON, ForecastIcon))

  // Each menu entry is a command whose id is the menu id, which is what the ribbon executes.
  const commands = injector.get(ICommandService)
  const command = (tool: WhatIfTool) => {
    const id = `sheet-whatif.${tool}`
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then((loaded) => loaded?.open(tool))
        return true
      },
    }))
    return id
  }
  const entry = (tool: WhatIfTool, title: string, order: number) => {
    const id = command(tool)
    return { [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title }) } }
  }
  const forecast = command('forecast-sheet')
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.data': {
      'ribbon.data.analysis': {
        'sheet-whatif.menu': {
          order: 30,
          menuItemFactory: () => ({
            id: 'sheet-whatif.menu',
            type: MenuItemType.SUBITEMS,
            icon: WHATIF_ICON,
            title: 'What-If Analysis',
            tooltip: 'Try out different values for the formulas in the sheet',
          }),
          ...entry('scenario-manager', 'Scenario Manager…', 0),
          ...entry('goal-seek', 'Goal Seek…', 1),
          ...entry('data-table', 'Data Table…', 2),
          ...entry('sensitivity', 'Sensitivity…', 3),
          ...entry('monte-carlo', 'Monte Carlo…', 4),
        },
        [forecast]: {
          order: 31,
          menuItemFactory: () => ({
            id: forecast,
            type: MenuItemType.BUTTON,
            icon: FORECAST_ICON,
            title: 'Forecast Sheet',
            tooltip: 'Forecast a series of dated values on a new sheet',
          }),
        },
      },
    },
  })

  // Handle for automated tests and console use in development builds, next to `window.__sheet`.
  // Every property is a function that loads the tools first, so it works before any menu is used.
  if (testHooks()) {
    (window as unknown as { __whatif?: unknown }).__whatif = new Proxy({}, {
      get: (_target, name: string) => async (...args: unknown[]) => {
        const loaded = await load()
        if (!loaded) throw new Error('The spreadsheet has been closed.')
        const member = (loaded.api as unknown as Record<string, unknown>)[name]
        if (typeof member !== 'function') throw new Error(`window.__whatif has no "${name}". Try: ${Object.keys(loaded.api).join(', ')}`)
        return (member as (...a: unknown[]) => unknown)(...args)
      },
    })
    // Risk analysis (sensitivity, Monte Carlo, RISK.* functions): see WhatIfController.riskApi.
    ;(window as unknown as { __risk?: unknown }).__risk = new Proxy({}, {
      get: (_target, name: string) => async (...args: unknown[]) => {
        const loaded = await load()
        if (!loaded) throw new Error('The spreadsheet has been closed.')
        const member = (loaded.riskApi as unknown as Record<string, unknown>)[name]
        if (typeof member !== 'function') throw new Error(`window.__risk has no "${name}". Try: ${Object.keys(loaded.riskApi).join(', ')}`)
        return (member as (...a: unknown[]) => unknown)(...args)
      },
    })
  }

  return () => {
    disposed = true
    setWhatIfLoader(null)
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
    store.dispose()
    riskStore.dispose()
  }
}
