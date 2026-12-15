/**
 * Spreadsheet tests (Review > Spreadsheet Tests). Called once on the UI thread
 * after the grid starts.
 *
 * Eager: the rule store (its resource must be in place when a workbook loads),
 * the runner (tests run after every recalculation), the marks on failing cells
 * and the status-bar badge. The panel is a separate chunk.
 *
 * `window.__checks` (dev builds): `results()`, `runAll()`, `rules()`,
 * `setRules(rules)`, `addRule(rule)`, `open()`, `badge()`. Scripts and the AI
 * read the results through current.ts.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { setChecksApi, setChecksStore } from './current'
import { CheckMarkers } from './markers'
import { type CheckRule, readChecks } from './model'
import { ChecksRunner } from './runner'
import { ChecksStore } from './store'
import './ui/checks.css'

type Panel = import('./panel').ChecksPanelController

export const CHECKS_COMMAND = 'checks.open-panel'
const ICON = 'checks-tests-icon'

function TestsIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('path', { key: 'a', d: 'M2 2.5h12v11H2z' }),
    createElement('path', { key: 'b', d: 'M4.5 6l1.2 1.2L8 5M4.5 10.5l1.2 1.2L8 9.5', strokeWidth: 1 }),
    createElement('path', { key: 'c', d: 'M9.5 6.2h3M9.5 10.7h3', strokeWidth: 1 }),
  )
}

export function installChecks(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = new ChecksStore(injector)
  const runner = new ChecksRunner(univerAPI, store)
  let disposed = false
  let panel: Panel | null = null
  let loading: Promise<Panel | null> | null = null
  const load = (): Promise<Panel | null> => {
    loading ??= import('./panel').then((module) => {
      if (!disposed) panel = module.startPanel(univerAPI, store, runner)
      return panel
    })
    return loading
  }
  const markers = new CheckMarkers(univerAPI, runner, () => void load().then((p) => p?.show()))
  setChecksStore(store)
  setChecksApi({ results: () => runner.results(), runAll: () => runner.runAll(), subscribe: (listener) => runner.subscribe(listener), rules: (unitId) => store.get(unitId).rules.map((rule) => ({ id: rule.id, name: rule.name })) })

  disposables.push(injector.get(IconManager).register(ICON, TestsIcon))
  disposables.push(injector.get(ICommandService).registerCommand({
    id: CHECKS_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      void load().then((loaded) => loaded?.show())
      return true
    },
  }))
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.review': {
        'ribbon.review.tests': {
          order: 3,
          title: 'Tests',
          [CHECKS_COMMAND]: {
            order: 0,
            menuItemFactory: () => ({ id: CHECKS_COMMAND, type: MenuItemType.BUTTON, icon: ICON, title: 'Spreadsheet Tests', tooltip: 'Rules the workbook should keep satisfying, checked on every recalculation' }),
          },
        },
      },
    },
  })

  if (import.meta.env.DEV) {
    const unitId = () => univerAPI.getActiveWorkbook()?.getId() ?? ''
    const sheetId = () => univerAPI.getActiveWorkbook()?.getActiveSheet().getSheetId() ?? ''
    ;(window as unknown as { __checks?: unknown }).__checks = {
      results: () => runner.results(),
      runAll: () => runner.runAll(),
      rules: () => store.get(unitId()).rules,
      setRules: (rules: Array<Partial<CheckRule>>) => store.set(unitId(), readChecks({ rules: rules.map((rule) => ({ sheetId: sheetId(), ...rule })) })),
      addRule: (rule: Partial<CheckRule>) => {
        const state = store.get(unitId())
        return store.set(unitId(), readChecks({ rules: [...state.rules, { id: `check-${Date.now().toString(36)}`, sheetId: sheetId(), ...rule }] }))
      },
      open: async () => (await load())?.show(),
      badge: () => markers.badgeText(),
      repaint: () => markers.repaint(),
      runner,
      store,
    }
  }

  return () => {
    disposed = true
    setChecksApi(null)
    setChecksStore(null)
    panel?.dispose()
    markers.dispose()
    runner.dispose()
    disposables.forEach((d) => d.dispose())
    store.dispose()
  }
}
