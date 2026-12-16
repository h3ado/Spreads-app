/**
 * Circularity on the Finance tab (group "Circularity"): the Circularity panel (loops, how they
 * calculated, the circuit breaker, iteration settings) and Interest on Average Balance… (the
 * helper that writes breaker-wrapped interest formulas and turns iteration on, asking first).
 * The file-bar chip shows how the last calculation of the loops went and opens the panel.
 *
 * Eager: the status (./status.ts) behind the chip, commands and ribbon. The panel and the
 * dialog are a lazy chunk (./runtime.tsx). The engine side is ./hook.ts (installed with the
 * formula extensions on the calculating thread).
 *
 * `window.__circularity` (dev builds): `state()`, `open()`, `close()`, `openInterest()`,
 * `addBreaker()`, `setBreaker(0|1)`, `setIteration(on)`, `applyInterest(plan, options)`.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { setCircularityChipAction } from './current'
import { CircularityStatus } from './status'
import { testHooks } from '../../app/test-hooks'

type Controller = import('./runtime').CircularityController

export const CIRCULARITY_COMMANDS = {
  panel: 'finance.circularity.panel',
  interest: 'finance.circularity.interest',
  toggle: 'finance.circularity.toggle-breaker',
} as const

const svg = (...children: ReturnType<typeof createElement>[]) =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)

export function installCircularityTools(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const status = new CircularityStatus(engine)
  disposables.push({ dispose: () => status.dispose() })
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null
  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      if (!disposed) controller = runtime.startCircularity(engine, status)
      return controller
    })
    return loading
  }
  setCircularityChipAction(() => void load().then((c) => c?.guard(() => c.open())))
  disposables.push({ dispose: () => setCircularityChipAction(null) })

  const icons = injector.get(IconManager)
  disposables.push(
    icons.register('finance-icon-circularity', () => svg(
      createElement('path', { key: 'a', d: 'M12.5 5.5A5 5 0 1 0 13 9' }),
      createElement('path', { key: 'b', d: 'M13 2.5v3h-3' }),
      createElement('path', { key: 'c', d: 'M6.5 8h3', strokeWidth: 1.6 }),
    )),
    icons.register('finance-icon-avg-interest', () => svg(
      createElement('path', { key: 'a', d: 'M2.5 12.5l4-7 3 4 4-6' }),
      createElement('path', { key: 'b', d: 'M2 9h12', strokeDasharray: '1.5 1.5' }),
    )),
  )

  const commands = injector.get(ICommandService)
  const register = (id: string, run: (c: Controller) => unknown) => {
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then((loaded) => loaded && loaded.guard(() => run(loaded)))
        return true
      },
    }))
  }
  register(CIRCULARITY_COMMANDS.panel, (c) => c.open())
  register(CIRCULARITY_COMMANDS.interest, (c) => c.openInterest())
  register(CIRCULARITY_COMMANDS.toggle, (c) => c.toggleBreaker())

  const button = (id: string, order: number, title: string, tooltip: string, icon: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, icon }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.finance': {
        'ribbon.finance.circularity': {
          order: 1.2,
          title: 'Circularity',
          ...button(CIRCULARITY_COMMANDS.panel, 0, 'Circularity', 'Circular references: each loop, how many iterations it took and whether it converged; the circuit breaker; iterative calculation settings', 'finance-icon-circularity'),
          ...button(CIRCULARITY_COMMANDS.interest, 1, 'Interest on Average Balance…', 'Write interest = rate × (opening + closing) / 2 for each period, wrapped in a circuit breaker, and turn on iterative calculation (asks first)', 'finance-icon-avg-interest'),
          ...button(CIRCULARITY_COMMANDS.toggle, 2, 'Toggle Circuit Breaker', 'Set the circuit breaker (CircBreaker) to 0 to break the loop, or back to 1 (one undo step)', 'finance-icon-circularity'),
        },
      },
    },
  })

  if (testHooks()) {
    (window as unknown as { __circularity?: unknown }).__circularity = new Proxy({}, {
      get: (_target, name: string) => async (...args: unknown[]) => {
        if (name === 'state') return status.refresh()
        const loaded = await load()
        if (!loaded) throw new Error('The spreadsheet has been closed.')
        const member = (loaded.api as unknown as Record<string, unknown>)[name]
        if (typeof member !== 'function') throw new Error(`window.__circularity has no "${name}". Try: state, ${Object.keys(loaded.api).join(', ')}`)
        return (member as (...a: unknown[]) => unknown)(...args)
      },
    })
  }

  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
    if (testHooks()) delete (window as unknown as { __circularity?: unknown }).__circularity
  }
}
