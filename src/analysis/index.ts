import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { testHooks } from '../app/test-hooks'
import { SolverStore } from './store'

type Runtime = typeof import('./runtime')
type Controller = import('./runtime').AnalysisController
export type AnalysisDialog = 'solver' | 'data-analysis'

const SOLVER_ICON = 'sheet-analysis-solver-icon'
const DATA_ANALYSIS_ICON = 'sheet-analysis-data-icon'

const svg = (...children: ReturnType<typeof createElement>[]) =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)

/** A target with a path homing in on it: optimisation. */
function SolverIcon() {
  return svg(
    createElement('circle', { key: 'outer', cx: 10.5, cy: 5.5, r: 3.5 }),
    createElement('circle', { key: 'inner', cx: 10.5, cy: 5.5, r: 1, fill: 'currentColor', stroke: 'none' }),
    createElement('path', { key: 'path', d: 'M2 14c1.5-3 3-1 4.5-4S8.5 7 9.6 6.4' }),
  )
}

/** Bars under a fitted curve: statistics. */
function DataAnalysisIcon() {
  return svg(
    createElement('path', { key: 'axes', d: 'M2 2v11.5h12' }),
    createElement('path', { key: 'bars', d: 'M4.5 13v-3M7 13V7M9.5 13V8.5M12 13v-5' }),
    createElement('path', { key: 'curve', d: 'M3.5 9.5C5 4 8 3.5 9.5 5.5s2.5 2 4-.5', strokeWidth: 0.9 }),
  )
}

/**
 * Solver and the Analysis ToolPak, on the Data tab like Excel's add-ins.
 * Called once on the UI thread after the grid starts.
 *
 * Loaded at startup: the ribbon buttons and the store that keeps each sheet's
 * Solver model (it must be in place when a workbook is opened). The tools
 * themselves (solving methods, statistics, dialogs) are a separate chunk, and
 * HiGHS a further one, fetched when Simplex LP first runs.
 *
 * @returns a function that removes everything this installed.
 */
export function installAnalysis(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = new SolverStore(injector)
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Runtime> | null = null

  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      if (!disposed) controller = runtime.startAnalysis(engine, store)
      return runtime
    })
    return loading.then(() => controller)
  }

  disposables.push(
    injector.get(IconManager).register(SOLVER_ICON, SolverIcon),
    injector.get(IconManager).register(DATA_ANALYSIS_ICON, DataAnalysisIcon),
  )
  const commands = injector.get(ICommandService)
  const command = (dialog: AnalysisDialog) => {
    const id = `sheet-analysis.${dialog}`
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then((loaded) => loaded?.open(dialog))
        return true
      },
    }))
    return id
  }
  const solver = command('solver')
  const dataAnalysis = command('data-analysis')
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.data': {
      // Excel's "Analyze" group, where its Solver and Analysis ToolPak add-ins put their buttons.
      'ribbon.data.analyze': {
        order: 45,
        [dataAnalysis]: {
          order: 0,
          menuItemFactory: () => ({ id: dataAnalysis, type: MenuItemType.BUTTON, icon: DATA_ANALYSIS_ICON, title: 'Data Analysis', tooltip: 'Analysis ToolPak: regression, ANOVA, t-tests, histograms and more' }),
        },
        [solver]: {
          order: 1,
          menuItemFactory: () => ({ id: solver, type: MenuItemType.BUTTON, icon: SOLVER_ICON, title: 'Solver', tooltip: 'Find the best value of a formula by changing other cells, within constraints' }),
        },
      },
    },
  })

  // Handle for automated tests and console use in development builds (and production builds opened
  // with ?perf, for scripts/packed-smoke.mjs), next to `window.__sheet`.
  if (testHooks()) {
    (window as unknown as { __analysis?: unknown }).__analysis = new Proxy({}, {
      get: (_target, name: string) => async (...args: unknown[]) => {
        const loaded = await load()
        if (!loaded) throw new Error('The spreadsheet has been closed.')
        const member = (loaded.api as unknown as Record<string, unknown>)[name]
        if (typeof member !== 'function') throw new Error(`window.__analysis has no "${name}". Try: ${Object.keys(loaded.api).join(', ')}`)
        return (member as (...a: unknown[]) => unknown)(...args)
      },
    })
  }

  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
    store.dispose()
  }
}
