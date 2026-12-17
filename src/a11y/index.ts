/**
 * Accessibility: Review > Check Accessibility (an Excel-style checker panel with
 * quick fixes), the "Accessibility: Good to go / Investigate" status-bar button,
 * screen-reader support for the grid (a live region saying the active cell, the
 * grid's role and name, names for unlabelled Univer controls) and keyboard
 * movement between the app's areas (F6 / Shift+F6, focus return after dialogs), and text set into
 * the cell editor or formula bar from outside the page by assistive tools (external-input.ts).
 *
 * Eager here: the ribbon button and command, the status-bar button, the live
 * region, labels and F6. The rules (src/a11y/rules/), the runner, the quick fixes
 * and the panel are one lazy chunk (runtime.ts), loaded when the panel opens or,
 * for the status bar, once the app is idle after start-up.
 *
 * No workbook state of its own: alt text is the drawing's own `description`
 * (written through Univer's drawing command, so undo, save and collaboration
 * already handle it); the two settings are per browser (settings.ts).
 *
 * `window.__a11y` (dev builds): `open()`, `close()`, `run()`, `result()`,
 * `status()`, `announced()`, `settings()`, `setSettings(patch)`, `cycle(back?)`.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, LifecycleService, LifecycleStages } from '@univerjs/presets'
import { createElement } from 'react'
import { installExternalInput } from './external-input'
import { installLabels } from './labels'
import { cycleLandmark, installLandmarks } from './landmarks'
import { installLiveRegion } from './live'
import { statusText } from './model'
import { onSettings, readSettings, writeSettings } from './settings'
import { StatusButton } from './status'
import './ui/a11y.css'

type Runtime = import('./runtime').AccessibilityRuntime

export const A11Y_COMMAND = 'a11y.check-accessibility'
const ICON = 'a11y-check-icon'

function AccessibilityIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('circle', { key: 'a', cx: 8, cy: 2.8, r: 1.3 }),
    createElement('path', { key: 'b', d: 'M2.5 5.5l5.5 1 5.5-1M8 6.5v3.5M8 10l-2.5 4.5M8 10l2.5 4.5' }),
  )
}

export function installAccessibility(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  let runtime: Runtime | null = null
  let loading: Promise<Runtime | null> | null = null

  const live = installLiveRegion(univerAPI)
  const stopLabels = installLabels()
  const stopLandmarks = installLandmarks()
  const stopExternalInput = installExternalInput(engine)

  const load = (): Promise<Runtime | null> => {
    loading ??= import('./runtime').then((module) => {
      if (!disposed) runtime = module.startAccessibility(engine, { say: live.say, onResult: () => status.update(runtime?.result() ?? null) })
      return runtime
    })
    return loading
  }
  const open = () => void load().then((r) => r?.show())

  const status = new StatusButton(univerAPI, open)
  status.setVisible(readSettings().statusBar)
  disposables.push({ dispose: () => status.dispose() })
  const applySettings = () => {
    const settings = readSettings()
    status.setVisible(settings.statusBar)
    if (settings.statusBar) void load().then((r) => r?.schedule('background'))
  }
  disposables.push({ dispose: onSettings(applySettings) })

  disposables.push(injector.get(IconManager).register(ICON, AccessibilityIcon))
  disposables.push(injector.get(ICommandService).registerCommand({
    id: A11Y_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      open()
      return true
    },
  }))
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.review': {
        'ribbon.review.accessibility': {
          order: -1,
          title: 'Accessibility',
          [A11Y_COMMAND]: {
            order: 0,
            menuItemFactory: () => ({ id: A11Y_COMMAND, type: MenuItemType.BUTTON, icon: ICON, title: 'Check Accessibility', tooltip: 'Check Accessibility: find what makes this workbook hard to use with a screen reader or keyboard, with fixes' }),
          },
        },
      },
    },
  })

  // The status-bar check starts once the app has settled, when the page is idle, so it never slows start-up.
  void injector.get(LifecycleService).onStage(LifecycleStages.Steady).then(() => {
    if (disposed || !readSettings().statusBar) return
    const start = () => !disposed && applySettings()
    if (typeof requestIdleCallback === 'function') requestIdleCallback(start, { timeout: 4000 })
    else setTimeout(start, 1000)
  })

  if (import.meta.env.DEV) {
    ;(window as unknown as { __a11y?: unknown }).__a11y = {
      open: async () => (await load())?.show(),
      close: () => runtime?.close(),
      run: async () => (await load())?.runNow(),
      result: () => runtime?.result() ?? null,
      status: () => status.text(),
      statusText,
      announced: () => live.last(),
      settings: () => readSettings(),
      setSettings: (patch: Parameters<typeof writeSettings>[0]) => writeSettings(patch),
      cycle: (back = false) => cycleLandmark(back),
      runtime: () => runtime,
    }
  }

  return () => {
    disposed = true
    runtime?.dispose()
    disposables.forEach((d) => d.dispose())
    stopExternalInput()
    stopLandmarks()
    stopLabels()
    live.dispose()
  }
}
