/**
 * Dashboards. Called once on the UI thread after the grid starts.
 *
 * Eager: the controller (slicer runtime, dashboard mode and its guard, the
 * settings resource), commands and ribbon buttons. The dialogs and the floating
 * dashboard bar are a separate chunk, loaded the first time one is needed; the
 * slicer frame itself is mounted by the data feature's component registration.
 *
 * `window.__dashboard` (dev builds): the controller plus shortcuts, see the end.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { DashboardController } from './controller'
import { setDashboard } from './current'
import type { LayoutAction } from './layout'
import './ui/dashboard.css'

const svgIcon = (...children: ReturnType<typeof createElement>[]) => () =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
const p = (d: string, key: string) => createElement('path', { d, key })

const ICONS: Record<string, () => ReturnType<typeof createElement>> = {
  'dashboard-slicer-icon': svgIcon(p('M2 2.5h12v11H2z', 'a'), p('M4 5h8M4 8h8M4 11h5', 'b'), p('M12.5 2.5v3', 'c')),
  'dashboard-timeline-icon': svgIcon(p('M1.5 5.5h13v5h-13z', 'a'), p('M4.5 5.5v5M7.5 5.5v5M10.5 5.5v5', 'b'), p('M2 3h4M2 13h6', 'c')),
  'dashboard-mode-icon': svgIcon(p('M1.5 2.5h13v11h-13z', 'a'), p('M3.5 10.5l2.5-3 2 2 3.5-4.5', 'b'), p('M3.5 5h3', 'c')),
  'dashboard-input-icon': svgIcon(p('M2 4.5h12v7H2z', 'a'), p('M5 8h4', 'b'), p('M11 6v4', 'c')),
  'dashboard-share-icon': svgIcon(createElement('circle', { cx: 4, cy: 8, r: 2, key: 'a' }), createElement('circle', { cx: 12, cy: 4, r: 2, key: 'b' }), createElement('circle', { cx: 12, cy: 12, r: 2, key: 'c' }), p('M5.8 7.1l4.4-2.2M5.8 8.9l4.4 2.2', 'd')),
  'dashboard-arrange-icon': svgIcon(p('M2 2v12', 'a'), p('M4 4h8v3H4zM4 9h5v3H4z', 'b')),
  'dashboard-settings-icon': svgIcon(createElement('circle', { cx: 8, cy: 8, r: 2.2, key: 'a' }), p('M8 1.5v2M8 12.5v2M1.5 8h2M12.5 8h2M3.4 3.4l1.4 1.4M11.2 11.2l1.4 1.4M3.4 12.6l1.4-1.4M11.2 4.8l1.4-1.4', 'b')),
}

type Host = typeof import('./ui/host')

export function installDashboard(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = engine.univer.__getInjector()
  const controller = new DashboardController(engine)
  setDashboard(controller)
  const disposables: IDisposable[] = []
  let disposed = false
  let unmount: (() => void) | null = null
  let loading: Promise<Host> | null = null
  const loadHost = (): Promise<Host> => {
    loading ??= import('./ui/host').then((host) => {
      if (!disposed && !unmount) unmount = host.mountDashboardHost(controller)
      return host
    })
    return loading
  }
  // The floating bar must appear whenever dashboard mode or a dialog starts.
  disposables.push({
    dispose: controller.subscribe(() => {
      if (!unmount && (controller.mode.state.active || controller.dialog || controller.notice)) void loadHost()
    }),
  })

  const icons = injector.get(IconManager)
  for (const [key, icon] of Object.entries(ICONS)) disposables.push(icons.register(key, icon))

  const commands = injector.get(ICommandService)
  const register = (id: string, run: () => unknown) => {
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: () => {
        void Promise.resolve(run()).catch((error) => console.error('Dashboard', error))
        return true
      },
    }))
    return id
  }
  const slicer = register('dashboard.insert-slicer', () => controller.insertFromSelection('list'))
  const timeline = register('dashboard.insert-timeline', () => controller.insertFromSelection('timeline'))
  const mode = register('dashboard.toggle-mode', () => controller.toggleMode())
  const settings = register('dashboard.settings', () => controller.open({ kind: 'settings' }))
  const markInput = register('dashboard.mark-input', () => controller.markInputCells(false))
  const unmarkInput = register('dashboard.unmark-input', () => controller.markInputCells(true))
  const share = register('dashboard.share', () => controller.shareDashboard())
  const layouts: Array<[string, string, LayoutAction]> = [
    ['dashboard.layout.snap', 'Snap to Grid', { kind: 'snap', grid: 0 }],
    ['dashboard.layout.align-left', 'Align Left', { kind: 'align', edge: 'left' }],
    ['dashboard.layout.align-center', 'Align Center', { kind: 'align', edge: 'center' }],
    ['dashboard.layout.align-right', 'Align Right', { kind: 'align', edge: 'right' }],
    ['dashboard.layout.align-top', 'Align Top', { kind: 'align', edge: 'top' }],
    ['dashboard.layout.align-middle', 'Align Middle', { kind: 'align', edge: 'middle' }],
    ['dashboard.layout.align-bottom', 'Align Bottom', { kind: 'align', edge: 'bottom' }],
    ['dashboard.layout.distribute-h', 'Distribute Horizontally', { kind: 'distribute', axis: 'horizontal' }],
    ['dashboard.layout.distribute-v', 'Distribute Vertically', { kind: 'distribute', axis: 'vertical' }],
    ['dashboard.layout.same-width', 'Same Width', { kind: 'size', dimension: 'width' }],
    ['dashboard.layout.same-height', 'Same Height', { kind: 'size', dimension: 'height' }],
    ['dashboard.layout.same-size', 'Same Size', { kind: 'size', dimension: 'both' }],
  ]
  for (const [id, , action] of layouts) {
    register(id, () => controller.layout(action.kind === 'snap' ? { kind: 'snap', grid: controller.settings().grid } : action))
  }

  // ------------------------------------------------------------------ menus

  const button = (id: string, title: string, order: number, icon?: string, tooltip?: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, icon, tooltip }) },
  })
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    'ribbon.insert': {
      'ribbon.insert.filters': {
        order: 0.8,
        title: 'Filters',
        ...button(slicer, 'Slicer', 22, 'dashboard-slicer-icon', 'Filter the selected table or range (and charts, pivots, data tables) with buttons'),
        ...button(timeline, 'Timeline', 23, 'dashboard-timeline-icon', 'Filter the selected table or range by a span of dates'),
      },
    },
  })
  const arrange: Record<string, unknown> = {}
  layouts.forEach(([id, title], i) => Object.assign(arrange, button(id, title, i)))
  menus.mergeMenu({
    ribbon: {
      'ribbon.view': {
        'ribbon.view.dashboard': {
          order: 70,
          title: 'Dashboard',
          ...button(mode, 'Dashboard Mode', 0, 'dashboard-mode-icon', 'Show the dashboard sheets without ribbon, grid lines or headers (Esc leaves)'),
          ...button(settings, 'Dashboard Settings', 1, 'dashboard-settings-icon', 'Which sheets form the dashboard, open in dashboard mode, snap grid'),
          ...button(markInput, 'Mark Input Cells', 2, 'dashboard-input-icon', 'The selected cells stay editable in dashboard mode'),
          ...button(unmarkInput, 'Unmark Input Cells', 3, 'dashboard-unmark-icon', 'The selected cells become read-only in dashboard mode'),
          ...button(share, 'Share Dashboard', 4, 'dashboard-share-icon', 'A view link that opens straight into dashboard mode on this sheet'),
          'dashboard.menu.arrange': {
            order: 5,
            menuItemFactory: () => ({ id: 'dashboard.menu.arrange', type: MenuItemType.SUBITEMS, icon: 'dashboard-arrange-icon', title: 'Arrange', tooltip: 'Snap objects to the grid, align, distribute, make the same size' }),
            ...arrange,
          },
        },
      },
    },
  })

  if (import.meta.env.DEV) {
    ;(window as unknown as { __dashboard?: unknown }).__dashboard = {
      controller,
      runtime: controller.runtime,
      mode: controller.mode,
      slicers: () => controller.runtime.slicers().map((ref) => ({ id: ref.id, sheetId: ref.sheetId, spec: ref.spec, local: controller.runtime.isLocal(ref.id) })),
      items: (id: string) => controller.runtime.items(id),
      select: (id: string, selected: unknown[] | null) => controller.runtime.setSelection(id, { selected: selected as never }),
      span: (id: string, from: string | null, to: string | null) => controller.runtime.setSelection(id, { from, to }),
      clear: (id: string) => {
        const ref = controller.runtime.slicer(id)
        return controller.runtime.setSelection(id, ref?.spec.kind === 'timeline' ? { from: null, to: null } : { selected: null })
      },
      insert: (columns: string[], kind: 'list' | 'timeline' = 'list') => {
        controller.insertFromSelection(kind)
        const dialog = controller.dialog
        if (dialog?.kind !== 'insert') return []
        controller.close()
        return controller.insertSlicers(columns, kind, dialog.source)
      },
      candidates: (id: string) => controller.runtime.candidates(id),
      connect: (id: string, keys: string[]) => controller.runtime.setConnections(id, keys),
      update: (id: string, change: Record<string, unknown>) => controller.runtime.update(id, change),
      enter: (options?: { sheets?: string[]; sheetId?: string }) => controller.enterMode(options),
      exit: () => controller.exitMode(),
      state: () => controller.mode.state,
      settings: () => controller.settings(),
      setSettings: (change: Record<string, unknown>) => controller.setSettings(change),
      markInput: () => controller.markInputCells(false),
      layout: (action: LayoutAction, ids?: string[]) => controller.layout(action, ids),
      share: (sheetId?: string) => controller.shareDashboard(sheetId),
      isViewer: () => controller.isViewer(controller.activeUnitId() ?? ''),
      resetLocal: () => controller.runtime.resetOverlay(),
    }
  }

  return () => {
    disposed = true
    unmount?.()
    setDashboard(null)
    controller.dispose()
    disposables.forEach((d) => d.dispose())
  }
}
