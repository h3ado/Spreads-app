import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { BehaviorSubject } from 'rxjs'
import { rangeOfRefersTo } from '../../audit/names/logic'
import { BLOCK_NAMES } from './model'
import { ScenarioStore } from './store'
import { testHooks } from '../../app/test-hooks'

type Controller = import('./runtime').ScenarioController
export type ScenarioDialogKind = 'manager' | 'compare' | 'tornado' | 'grid'

export const SCENARIO_COMMANDS = {
  select: 'finance.scenarios.select',
  manager: 'finance.scenarios.manager',
  compare: 'finance.scenarios.compare',
  tornado: 'finance.scenarios.tornado',
  grid: 'finance.scenarios.grid',
} as const

let registrar: ((names: string[], unitId: string) => Promise<number>) | null = null
let gridRunner: ((request: import('./service').GridRequest, unitId: string) => Promise<import('./service').GridResult>) | null = null

/**
 * Computes a two-way sensitivity grid (output for every pair of values of two inputs) with the
 * what-if scratch evaluator, changing nothing in the workbook. Used by the valuation builders
 * (src/finance/templates) to write their grids as values inside their own undo step.
 */
export async function computeSensitivityGrid(request: import('./service').GridRequest, unitId: string): Promise<import('./service').GridResult> {
  if (!gridRunner) throw new Error('Scenarios are not available.')
  return gridRunner(request, unitId)
}

/**
 * Adds defined names (each one typed-in cell) as inputs of the workbook's scenario set, creating
 * the set (Base, Bull, Bear) when there is none: one undo step. Used by the model builders
 * (src/finance/templates) to offer their key drivers. Returns how many inputs the set has after.
 */
export async function registerScenarioInputs(names: string[], unitId: string): Promise<number> {
  if (!registrar) throw new Error('Scenarios are not available.')
  return registrar(names, unitId)
}

/**
 * Live scenarios and sensitivity analysis on the Finance tab (group "Scenarios"): the
 * scenario drop-down (mirrors the Scenario_Active selector cell; choosing one is one undo
 * step), Scenarios… (manager), Compare, Tornado… and Sensitivity Grid…. The ribbon entries
 * are also in the command palette, which lists ribbon commands.
 *
 * Eager: the store (its resource must be in place before a workbook loads) and the ribbon
 * with the drop-down's state. The service, the dialogs and the what-if evaluator they use
 * are a separate chunk (runtime.tsx), loaded on first use.
 */
export function installScenarios(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = new ScenarioStore(injector)
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null

  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      if (!disposed) controller = runtime.startScenarios(engine, store)
      return controller
    })
    return loading
  }

  registrar = async (names, unitId) => {
    const loaded = await load()
    if (!loaded) throw new Error('The spreadsheet has been closed.')
    const service = await loaded.service()
    const set = service.current(unitId) ? await service.addInputs(names, unitId) : await service.createSet(names, {}, unitId)
    return set.inputs.length
  }
  gridRunner = async (request, unitId) => {
    const loaded = await load()
    if (!loaded) throw new Error('The spreadsheet has been closed.')
    const service = await loaded.service()
    return service.computeGrid(request, {}, unitId)
  }
  disposables.push({ dispose: () => { registrar = null; gridRunner = null } })

  // ---- the drop-down: scenario names, and the one the selector cell holds
  const options = new BehaviorSubject<Array<{ label: string; value: string }>>([])
  const active = new BehaviorSubject<string | undefined>(undefined)
  const disabled = new BehaviorSubject<boolean>(true)
  const refresh = () => {
    const fWorkbook = univerAPI.getActiveWorkbook()
    const set = fWorkbook ? store.primary(fWorkbook.getId()) : null
    const names = set?.scenarios.map((s) => ({ label: s.name, value: s.name })) ?? []
    let current: string | undefined = set?.scenarios.find((s) => s.id === set.active)?.name
    if (set?.block && fWorkbook) {
      const target = rangeOfRefersTo(fWorkbook.getDefinedName(BLOCK_NAMES.active)?.getFormulaOrRefString() ?? '')
      const sheet = target && (target.sheet ? fWorkbook.getSheetByName(target.sheet) : fWorkbook.getSheets()[0])
      const value = sheet ? sheet.getRange(target!.range.startRow, target!.range.startColumn).getValue() : null
      if (value !== null && value !== undefined && value !== '') current = String(value)
    }
    if (JSON.stringify(names) !== JSON.stringify(options.getValue())) options.next(names)
    if (current !== active.getValue()) active.next(current)
    const off = !set?.block
    if (off !== disabled.getValue()) disabled.next(off)
  }
  let timer = 0
  const later = () => {
    clearTimeout(timer)
    timer = window.setTimeout(refresh, 30)
  }
  disposables.push({ dispose: store.subscribe(later) }, { dispose: () => clearTimeout(timer) })
  disposables.push(univerAPI.addEvent(univerAPI.Event.CommandExecuted, ({ id }) => {
    if (id === 'sheet.mutation.set-range-values' || id.includes('defined-name') || id === 'sheet.operation.set-worksheet-active') later()
  }))
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookCreated, later))

  // The drop-down's face: the active scenario's name before the title ("Bull Scenario").
  const LABEL = 'finance-scenario-label'
  const Label = (props: { value?: unknown }) => (typeof props.value === 'string' && props.value ? createElement('span', { className: 'scn-ribbon-label' }, props.value) : null)
  disposables.push(univerAPI.registerComponent(LABEL, Label as never))

  // ---- icons
  const icons = injector.get(IconManager)
  const svg = (...children: ReturnType<typeof createElement>[]) =>
    createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
  const icon = (key: string, draw: () => ReturnType<typeof createElement>) => disposables.push(icons.register(key, draw))
  icon('finance-icon-scenarios', () => svg(
    createElement('path', { key: 'a', d: 'M2.5 3h11v10h-11z' }),
    createElement('path', { key: 'b', d: 'M6.5 3v10M10 3v10M2.5 6h11' }),
  ))
  icon('finance-icon-scenario-pick', () => svg(createElement('path', { key: 'a', d: 'M2.5 4.5h7M2.5 8h7M2.5 11.5h7' }), createElement('path', { key: 'b', d: 'M11.5 7l1.5 1.5L14.5 7' })))
  icon('finance-icon-compare', () => svg(createElement('path', { key: 'a', d: 'M3 13V7M6.5 13V4M10 13V8M13.5 13V5' })))
  icon('finance-icon-tornado', () => svg(
    createElement('path', { key: 'axis', d: 'M8 2v12' }),
    createElement('path', { key: 'bars', d: 'M3 4h10M4.5 7h7M5.5 10h5M6.5 13h3', strokeWidth: 1.6 }),
  ))
  icon('finance-icon-grid', () => svg(
    createElement('path', { key: 'a', d: 'M2.5 2.5h11v11h-11zM2.5 6.2h11M2.5 9.8h11M6.2 2.5v11M9.8 2.5v11' }),
    createElement('path', { key: 'b', d: 'M9.8 9.8h3.7v3.7H9.8z', fill: 'currentColor', stroke: 'none', opacity: 0.45 }),
  ))

  // ---- commands
  const commands = injector.get(ICommandService)
  const register = (id: string, run: (c: Controller, params?: unknown) => unknown) => {
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: (_accessor, params?: unknown) => {
        void load().then((loaded) => loaded && loaded.guard(() => run(loaded, params)))
        return true
      },
    }))
    return id
  }
  register(SCENARIO_COMMANDS.select, (c, params) => {
    const value = (params as { value?: unknown } | undefined)?.value
    // The palette runs the drop-down without a value: open the manager, where scenarios are chosen too.
    return typeof value === 'string' && value ? c.switchTo(value) : c.open('manager')
  })
  register(SCENARIO_COMMANDS.manager, (c) => c.open('manager'))
  register(SCENARIO_COMMANDS.compare, (c) => c.open('compare'))
  register(SCENARIO_COMMANDS.tornado, (c) => c.open('tornado'))
  register(SCENARIO_COMMANDS.grid, (c) => c.open('grid'))

  const button = (id: string, order: number, title: string, tooltip: string, iconKey: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, icon: iconKey }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.finance': {
        'ribbon.finance.scenarios': {
          order: 1.5,
          title: 'Scenarios',
          [SCENARIO_COMMANDS.select]: {
            order: 0,
            menuItemFactory: () => ({
              id: SCENARIO_COMMANDS.select,
              type: MenuItemType.SELECTOR,
              icon: 'finance-icon-scenario-pick',
              title: 'Scenario',
              label: { name: LABEL },
              tooltip: 'Switch the live scenario (sets the Scenario_Active cell; one undo step)',
              selections: options.asObservable(),
              value$: active.asObservable(),
              disabled$: disabled.asObservable(),
            }),
          },
          ...button(SCENARIO_COMMANDS.manager, 1, 'Scenarios…', 'Scenario sets: inputs, Base/Bull/Bear values, the inputs block, linking the model\'s inputs', 'finance-icon-scenarios'),
          ...button(SCENARIO_COMMANDS.compare, 2, 'Compare', 'Report chosen outputs under every scenario, with differences from Base (nothing is switched)', 'finance-icon-compare'),
          ...button(SCENARIO_COMMANDS.tornado, 3, 'Tornado…', 'Rank inputs by how far each one moves an output: a tornado chart and its table', 'finance-icon-tornado'),
          ...button(SCENARIO_COMMANDS.grid, 4, 'Sensitivity Grid…', 'An output for every pair of values of two inputs, as values or a live data table', 'finance-icon-grid'),
        },
      },
    },
  })

  if (testHooks()) {
    (window as unknown as { __scenarios?: unknown }).__scenarios = new Proxy({}, {
      get: (_target, name: string) => async (...args: unknown[]) => {
        const loaded = await load()
        if (!loaded) throw new Error('The spreadsheet has been closed.')
        const member = (loaded.api as unknown as Record<string, unknown>)[name]
        if (typeof member !== 'function') throw new Error(`window.__scenarios has no "${name}". Try: ${Object.keys(loaded.api).join(', ')}`)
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
    if (testHooks()) delete (window as unknown as { __scenarios?: unknown }).__scenarios
  }
}
