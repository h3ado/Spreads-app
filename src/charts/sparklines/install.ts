/**
 * Starts sparklines with the grid: the resource and mutation (a workbook opened
 * from a file must find them in place), the cell painter, the Insert and
 * context-menu entries, and the side panel (a lazy chunk).
 */
import { IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { type ComponentType, createElement, lazy, Suspense } from 'react'
import { SPARKLINE_TYPE_LABELS, type SparklineType } from './model'
import { paintStats, registerSparklineExtension, setSparklineService } from './render'
import { SparklineService } from './service'

const PANEL_KEY = 'sheet-sparkline-panel'
const SIDEBAR_ID = 'sheet-sparkline-sidebar'

export function installSparklines(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univer, univerAPI } = engine
  const service = new SparklineService(univer, univerAPI)
  setSparklineService(service)
  registerSparklineExtension()
  const disposables: IDisposable[] = []
  let sidebar: IDisposable | null = null
  let panel: typeof import('./panel') | null = null

  const Panel = lazy(() => import('./panel').then((module) => {
    panel = module
    return { default: module.SparklinePanel as ComponentType<Record<string, unknown>> }
  }))
  disposables.push(univerAPI.registerComponent(PANEL_KEY, () => createElement(Suspense, { fallback: null }, createElement(Panel))))

  const openPanel = (type?: SparklineType) => {
    const start = () => {
      if (type && panel) {
        panel.insertDefaults.type = type
        panel.insertDefaults.nonce += 1
      }
      if (sidebar) return
      sidebar = univerAPI.openSidebar({
        id: SIDEBAR_ID,
        header: { title: 'Sparklines' },
        children: { label: PANEL_KEY },
        width: 340,
        onClose: () => {
          sidebar = null
        },
      })
    }
    // The panel module holds the type the insert form starts with, so load it first.
    if (panel) start()
    else void import('./panel').then((module) => {
      panel = module
      start()
    })
  }

  const injector = univer.__getInjector()
  const commands = injector.get(ICommandService)
  const actions: Array<[string, string, () => void]> = [
    ['line', `${SPARKLINE_TYPE_LABELS.line} sparklines`, () => openPanel('line')],
    ['column', `${SPARKLINE_TYPE_LABELS.column} sparklines`, () => openPanel('column')],
    ['winloss', `${SPARKLINE_TYPE_LABELS.winloss} sparklines`, () => openPanel('winloss')],
  ]
  const selection = () => service.activeContext()
  const editActions: Array<[string, string, () => void]> = [
    ['edit', 'Edit sparklines…', () => openPanel()],
    ['group', 'Group sparklines', () => { const c = selection(); if (c) service.group(c.unitId, c.sheetId, c.range) }],
    ['ungroup', 'Ungroup sparklines', () => { const c = selection(); if (c) service.ungroup(c.unitId, c.sheetId, c.range) }],
    ['clear', 'Clear selected sparklines', () => { const c = selection(); if (c) service.clear(c.unitId, c.sheetId, c.range) }],
    ['clear-groups', 'Clear selected sparkline groups', () => { const c = selection(); if (c) service.clearGroups(c.unitId, c.sheetId, c.range) }],
  ]
  const dropdown = (prefix: string, title: string, entries: Array<[string, string, () => void]>, order: number) => {
    const children: Record<string, unknown> = {}
    entries.forEach(([key, label, run], i) => {
      const id = `${prefix}.${key}`
      disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => { run(); return true } }))
      children[id] = { order: i, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title: label }) }
    })
    return {
      [prefix]: {
        order,
        menuItemFactory: () => ({ id: prefix, type: MenuItemType.SUBITEMS, icon: 'sheet-chart-icon', title, tooltip: 'Small charts inside cells' }),
        ...children,
      },
    }
  }
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({ 'ribbon.insert': { 'ribbon.insert.charts': { order: 0.7, title: 'Charts', ...dropdown('sheet-sparkline.ribbon', 'Sparklines', [...actions, ...editActions], 21) } } })
  menus.mergeMenu({ 'contextMenu.mainArea': { 'contextMenu.others': dropdown('sheet-sparkline.context', 'Sparklines', [...actions, ...editActions], 21) } })

  // Handle for automated tests and console probes in development builds, next to `window.__charts`.
  if (import.meta.env.DEV) (window as unknown as { __sparklines?: unknown }).__sparklines = { service, paintStats, openPanel }

  return () => {
    sidebar?.dispose()
    sidebar = null
    disposables.forEach((d) => d.dispose())
    setSparklineService(null)
    service.dispose()
  }
}
