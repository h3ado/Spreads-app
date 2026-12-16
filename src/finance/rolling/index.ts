/**
 * Rolling forecast (Finance › Rolling Forecast ▾): roll a timeline model forward one period
 * (actuals in, forecasts archived, A/F split moved, horizon kept), the Forecast vs Actual report,
 * and growth-driver re-forecast proposals. README.md in this folder.
 *
 * Eager (small): the `SHEET_FIN_ROLLING_PLUGIN` store, the commands and the ribbon. The service and
 * the dialogs are a lazy chunk.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { testHooks } from '../../app/test-hooks'
import { createRollingStore } from './store'

type Controller = import('./ui/RollingDialogs').RollingController

export const ROLLING_COMMANDS = {
  menu: 'finance.rolling.menu',
  roll: 'finance.rolling.roll',
  report: 'finance.rolling.report',
  drivers: 'finance.rolling.drivers',
} as const

export function installRollingForecast(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = createRollingStore(injector)
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null
  const load = (): Promise<Controller | null> => {
    loading ??= import('./ui/RollingDialogs').then((module) => {
      if (!disposed) controller = new module.RollingController(univerAPI, store)
      return controller
    })
    return loading
  }
  const say = (error: unknown) => univerAPI.showMessage({ content: error instanceof Error ? error.message : String(error), type: 'error' as never, duration: 6000 })
  const commands = injector.get(ICommandService)
  disposables.push(
    commands.registerCommand({ id: ROLLING_COMMANDS.roll, type: CommandType.COMMAND, handler: () => (void load().then((c) => c?.open('roll')).catch(say), true) }),
    commands.registerCommand({ id: ROLLING_COMMANDS.drivers, type: CommandType.COMMAND, handler: () => (void load().then((c) => c?.open('drivers')).catch(say), true) }),
    commands.registerCommand({ id: ROLLING_COMMANDS.report, type: CommandType.COMMAND, handler: () => (void load().then((c) => c?.report()).catch(say), true) }),
  )

  disposables.push(injector.get(IconManager).register('rolling-icon', () => createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    // Columns sliding left: a window moving forward one period.
    createElement('path', { key: 'a', d: 'M2 13.5h12' }),
    createElement('path', { key: 'b', d: 'M3 12V7h2v5M6.5 12V5h2v7', fill: 'currentColor', stroke: 'none', opacity: 0.45 }),
    createElement('path', { key: 'c', d: 'M10 12V6h2v6' }),
    createElement('path', { key: 'd', d: 'M9 3h4.5M12 1.6L13.5 3 12 4.4' }),
  )))
  const button = (id: string, order: number, title: string, tooltip: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.finance': {
        'ribbon.finance.planning': {
          order: 2.8,
          title: 'Planning',
          [ROLLING_COMMANDS.menu]: {
            order: 1,
            menuItemFactory: () => ({ id: ROLLING_COMMANDS.menu, type: MenuItemType.SUBITEMS, title: 'Rolling Forecast', tooltip: 'Roll a timeline model forward one period: actuals in, forecasts archived, the forecast horizon kept; compare forecasts with actuals', icon: 'rolling-icon' }),
            ...button(ROLLING_COMMANDS.roll, 0, 'Roll Forward One Period…', 'Replace the first forecast period with its actuals (from a range or pasted), keep the forecast in a hidden archive, mark the period Actual and add one at the end: one undo step'),
            ...button(ROLLING_COMMANDS.report, 1, 'Forecast vs Actual Report', 'Per line and closed period: what was forecast and when, the actual, the error, and MAPE per line'),
            ...button(ROLLING_COMMANDS.drivers, 2, 'Re-forecast Drivers…', 'Propose the trailing actual growth as the next value of growth-rate drivers; you choose which to apply'),
          },
        },
      },
    },
  })

  if (testHooks()) {
    ;(window as unknown as { __rolling?: unknown }).__rolling = {
      controller: load,
      service: async () => (await load())?.service,
    }
  }

  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
    store.dispose()
    if (testHooks()) delete (window as unknown as { __rolling?: unknown }).__rolling
  }
}
