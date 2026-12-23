import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { type ComponentType, createElement, lazy, Suspense } from 'react'
import { installChartAltText } from './alt-text'
import { CHART_COMPONENT_KEY, CHART_LABELS, CHART_TYPES, type ChartType } from './catalog'
import { setChartsLoader } from './current'
import { installSparklines } from './sparklines/install'

type Runtime = typeof import('./runtime')
type Controller = import('./runtime').ChartController

const ICON_KEY = 'sheet-chart-icon'
const STOCK_MENU: Array<[string, string]> = [
  ['hlc', 'Stock: High-Low-Close'], ['ohlc', 'Stock: Open-High-Low-Close'], ['vhlc', 'Stock: Volume-High-Low-Close'], ['vohlc', 'Stock: Volume-Open-High-Low-Close'],
]
/** Name of Univer's drawing resource in a workbook snapshot; charts are stored there as floating DOM drawings. */
const DRAWING_RESOURCE = 'SHEET_DRAWING_PLUGIN'

function ChartIcon() {
  const bar = (x: number, y: number, height: number) => createElement('rect', { x, y, width: 2.6, height, rx: 0.6, fill: 'currentColor' })
  return createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true },
    createElement('path', { d: 'M2 2v11.5h12', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round' }),
    bar(4.2, 8, 4),
    bar(7.9, 5, 7),
    bar(11.6, 6.8, 5.2),
  )
}

/**
 * Extension point for charts. Called once on the UI thread after the grid starts.
 * Workbooks are replaced when the user opens a file or starts a new one, so
 * anything installed here must follow the active workbook rather than capture it.
 *
 * Only the menu entries and a thin placeholder component are set up eagerly.
 * The chart implementation (controller, editor, ECharts) is a separate chunk,
 * loaded the first time the user inserts a chart or opens a workbook that
 * contains one, so the initial bundle does not grow with it.
 *
 * @returns a function that removes everything this installed.
 */
export function installCharts(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const disposables: IDisposable[] = []
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Runtime> | null = null

  const load = (): Promise<Runtime> => {
    loading ??= import('./runtime').then((runtime) => {
      // The grid may have been torn down while the chunk was downloading.
      if (!disposed) controller = runtime.startCharts(engine)
      return runtime
    })
    return loading
  }
  setChartsLoader(() => load().then(() => controller))

  // Univer mounts this for every chart drawing. It shows an empty frame until the chunk arrives.
  const Frame = lazy(() => load().then((runtime) => ({ default: runtime.ChartFrame as ComponentType<Record<string, unknown>> })))
  const placeholder = createElement('div', {
    style: { width: '100%', height: '100%', boxSizing: 'border-box', background: '#fff', border: '1px solid #d9dce1', borderRadius: 4 },
  })
  const ChartHost = (props: Record<string, unknown>) => createElement(Suspense, { fallback: placeholder }, createElement(Frame, props))
  disposables.push(univerAPI.registerComponent(CHART_COMPONENT_KEY, ChartHost))
  const injector = engine.univer.__getInjector()
  // Menu icons are looked up in the icon registry, not among the registered components.
  disposables.push(injector.get(IconManager).register(ICON_KEY, ChartIcon))

  const insert = (type?: ChartType, subtype?: string) => {
    void load().then(() => controller?.insertChart(type ? { type, subtype } : undefined))
  }

  /**
   * One dropdown: "Recommended chart" and then every chart family. It is built
   * as a plain menu schema because the facade's submenu builder wraps children
   * in groups, which the ribbon does not render. Each entry is a command whose
   * id is the menu id, which is what dropdown entries execute.
   */
  const commands = injector.get(ICommandService)
  // Charts the app builds carry their alt text into the insert (src/charts/alt-text.ts).
  disposables.push(installChartAltText(commands))
  // Insert › Charts on the ribbon: one dropdown per chart family passes the type and subtype (src/xl).
  disposables.push(commands.registerCommand({
    id: 'sheet-chart.insert',
    type: CommandType.COMMAND,
    handler: (_accessor, params?: { type?: string; subtype?: string }) => {
      const type = CHART_TYPES.find((known) => known === params?.type)
      if (!type) return false
      insert(type, typeof params?.subtype === 'string' ? params.subtype : undefined)
      return true
    },
  }))
  const dropdown = (prefix: string, title: string) => {
    const children: Record<string, unknown> = {}
    const add = (key: string, label: string, order: number, type?: ChartType, subtype?: string) => {
      const id = `${prefix}.${key}`
      disposables.push(commands.registerCommand({
        id,
        type: CommandType.COMMAND,
        handler: () => {
          insert(type, subtype)
          return true
        },
      }))
      children[id] = { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title: label }) }
    }
    add('recommended', 'Recommended chart', 0)
    CHART_TYPES.forEach((type, i) => {
      add(type, CHART_LABELS[type], i + 1, type)
      // Excel's four stock charts, each needing its columns in Excel's order (Stock alone picks one from the headers).
      if (type === 'stock') STOCK_MENU.forEach(([subtype, label], k) => add(`stock-${subtype}`, label, i + 1 + (k + 1) / 10, type, subtype))
    })
    return {
      [prefix]: {
        order: 20,
        menuItemFactory: () => ({
          id: prefix,
          type: MenuItemType.SUBITEMS,
          icon: ICON_KEY,
          title,
          tooltip: 'Insert a chart of the selected cells',
        }),
        ...children,
      },
    }
  }
  const menus = injector.get(IMenuManagerService)
  // Insert › Charts (with Sparklines), as in Excel; the group is created by whichever of the two loads first.
  menus.mergeMenu({ 'ribbon.insert': { 'ribbon.insert.charts': { order: 0.7, title: 'Charts', ...dropdown('sheet-chart.ribbon', 'Chart') } } })
  menus.mergeMenu({ 'contextMenu.mainArea': { 'contextMenu.others': dropdown('sheet-chart.context', 'Insert chart') } })

  // A workbook opened from a file may already contain charts: load the implementation for it straight away.
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookCreated, ({ workbook }) => {
    const resources = workbook.getWorkbook().getSnapshot().resources ?? []
    const drawings = resources.find((resource) => resource.name === DRAWING_RESOURCE)?.data ?? ''
    if (drawings.includes(`"componentKey":"${CHART_COMPONENT_KEY}"`)) void load()
  }))

  // Sparklines are cell content, not drawings: their store and painter start with the grid.
  const stopSparklines = installSparklines(engine)

  return () => {
    setChartsLoader(null)
    stopSparklines()
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
  }
}
