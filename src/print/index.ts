/**
 * Print and PDF. Called once on the UI thread after the grid starts.
 *
 * Loaded at startup (small): the print-settings store (a workbook opened from
 * a file must find it in place), the ribbon's Page Layout tab and its
 * commands, Ctrl/Cmd+P, and which view each sheet is in (views.ts). Separate
 * chunks, fetched the first time one is used: the page-break lines on the grid
 * (breaks.ts), Page Layout view (pagelayout/), and the preview dialog, page
 * renderer, browser printing and PDF writer (runtime.ts, with pdf-lib).
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { Observable } from 'rxjs'
import { areaRef, MARGIN_PRESETS, PAPER_SIZES, type PrintSettings } from './model'
import { type PageSetupTab, type PrintScope, setPrintActions } from './current'
import { liveMetrics } from './metrics'
import { StatusViews } from './status-views'
import { paginate } from './paginate'
import { fitTo, insertBreak, removeBreak } from './edits'
import { PrintStore } from './store'
import { type SheetView, SheetViews } from './views'

type Runtime = typeof import('./runtime')
type Controller = import('./runtime').PrintController

const icon = (...children: ReturnType<typeof createElement>[]) => () =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
const path = (d: string, extra: Record<string, unknown> = {}) => createElement('path', { d, ...extra })

const ICONS: Record<string, () => ReturnType<typeof createElement>> = {
  'print-icon': icon(path('M4.5 6V2.5h7V6'), path('M4.5 11.5h-2v-5h11v5h-2'), path('M4.5 9.5h7v4h-7z')),
  'print-margins-icon': icon(path('M3 1.5h10v13H3z'), path('M3 4h10M3 12h10M5.5 1.5v13M10.5 1.5v13', { strokeDasharray: '1.2 1.2', strokeWidth: 0.8 })),
  'print-orientation-icon': icon(path('M2.5 4.5h7v10h-7z'), path('M6.5 1.5h7v7', { strokeDasharray: '1.5 1.2' }), path('M11 10.5l2 2 1.5-3', { strokeWidth: 1 })),
  'print-size-icon': icon(path('M3.5 1.5h6l3 3v10h-9z'), path('M9.5 1.5v3h3'), path('M5.5 9h5M5.5 11.5h5', { strokeWidth: 0.9 })),
  'print-area-icon': icon(path('M2 2h12v12H2z', { strokeDasharray: '1.6 1.2' }), path('M4.5 4.5h7v7h-7z')),
  'print-breaks-icon': icon(path('M3.5 1.5h9v5h-9zM3.5 9.5h9v5h-9z'), path('M1 8h14', { strokeDasharray: '2 1.5' })),
  'print-titles-icon': icon(path('M2 2h12v12H2z'), path('M2 5h12M5 2v12'), path('M2.6 2.6h10.8v1.8H2.6z', { fill: 'currentColor', stroke: 'none', opacity: 0.35 })),
  'print-scale-icon': icon(path('M2 2.5h7v7H2z'), path('M11 6.5v7H4'), path('M9.5 9.5l4 4M11 13.5h2.5V11', { strokeWidth: 1 })),
  'print-breakview-icon': icon(path('M2 2h12v12H2z'), path('M8 2v12M2 8h12', { strokeDasharray: '1.6 1.2' }), path('M4 4.5h2M10 4.5h2', { strokeWidth: 0.9 })),
  'print-grid-icon': icon(path('M2 2h12v12H2zM2 6h12M2 10h12M6 2v12M10 2v12', { strokeWidth: 0.9 })),
  'print-headings-icon': icon(path('M2 2h12v12H2zM2 5h12M5 2v12'), path('M8 3.5h3', { strokeWidth: 0.9 })),
}

export function installPrint(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univer, univerAPI } = engine
  const injector = univer.__getInjector()
  const store = new PrintStore(injector)
  const views = new SheetViews(univerAPI)
  const disposables: IDisposable[] = []
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Runtime> | null = null

  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      if (!disposed) controller = runtime.startPrint(engine, store, views)
      return runtime
    })
    return loading.then(() => controller)
  }

  const open = (mode: 'print' | 'pdf' = 'print', tab?: PageSetupTab) => {
    void load().then((loaded) => loaded?.openDialog(mode, tab))
  }
  setPrintActions({ open, settings: (unitId, sheetId) => store.settings(unitId, sheetId), views })

  // What draws a view is loaded when a sheet is first shown in it.
  let breaks: Promise<import('./breaks').PageBreakLayer> | null = null
  let pages: Promise<{ dispose(): void }> | null = null
  const breakLayer = () => (breaks ??= import('./breaks').then(({ PageBreakLayer }) => new PageBreakLayer(univerAPI, injector, store, views)))
  const drawView = () => {
    if (disposed) return
    const view = views.view()
    if (view === 'preview' || views.shown.size) void breakLayer()
    if (view === 'layout') {
      pages ??= import('./pagelayout').then(({ startPageLayout }) => startPageLayout(engine, store, views))
      pages.catch((error: unknown) => {
        console.error(error)
        pages = null
        views.setView('normal')
      })
    }
  }
  disposables.push(
    { dispose: views.subscribe(drawView) },
    univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, drawView),
    univerAPI.addEvent(univerAPI.Event.WorkbookCreated, () => queueMicrotask(drawView)),
    { dispose: () => { void breaks?.then((layer) => layer.dispose()); void pages?.then((view) => view.dispose(), () => undefined) } },
  )
  // Normal / Page Layout / Page Break Preview beside the zoom slider, as in Excel.
  const statusViews = new StatusViews(univerAPI, views)
  disposables.push({ dispose: () => statusViews.dispose() })

  /** The active workbook and sheet, or null. */
  const active = () => {
    const fWorkbook = univerAPI.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    return fWorkbook && fSheet ? { fWorkbook, fSheet, unitId: fWorkbook.getId(), sheetId: fSheet.getSheetId() } : null
  }
  const change = (patch: Partial<PrintSettings> | ((current: PrintSettings) => PrintSettings)) => {
    const a = active()
    if (a) store.update(a.unitId, a.sheetId, patch)
  }
  const selectionRanges = () => {
    const a = active()
    const list = a?.fSheet.getSelection()?.getActiveRangeList() ?? []
    const ranges = list.map((range) => range.getRange())
    if (!ranges.length) {
      const one = a?.fWorkbook.getActiveRange()?.getRange()
      if (one) ranges.push(one)
    }
    return ranges.map((r) => ({ startRow: r.startRow, endRow: r.endRow, startColumn: r.startColumn, endColumn: r.endColumn }))
  }
  const activeCell = () => {
    const range = active()?.fWorkbook.getActiveRange()?.getRange()
    return range ? { row: range.startRow, column: range.startColumn } : null
  }

  // ------------------------------------------------------------------ commands

  const commands = injector.get(ICommandService)
  const iconManager = injector.get(IconManager)
  for (const [key, component] of Object.entries(ICONS)) disposables.push(iconManager.register(key, component))

  const actions: Record<string, () => void> = {
    'print.open-preview': () => open('print'),
    'print.export-pdf': () => open('pdf'),
    'print.page-setup': () => open('print', 'page'),
    'print.margins.custom': () => open('print', 'margins'),
    'print.titles': () => open('print', 'sheet'),
    'print.header-footer': () => open('print', 'headerFooter'),
    'print.orientation.portrait': () => change({ orientation: 'portrait' }),
    'print.orientation.landscape': () => change({ orientation: 'landscape' }),
    'print.area.set': () => change({ printArea: selectionRanges().map(areaRef) }),
    'print.area.add': () => change((current) => ({ ...current, printArea: [...(current.printArea ?? []), ...selectionRanges().map(areaRef)] })),
    'print.area.clear': () => change((current) => ({ ...current, printArea: undefined })),
    'print.breaks.insert': () => {
      const cell = activeCell()
      if (!cell) return
      change((current) => insertBreak(current, cell.row, cell.column))
    },
    'print.breaks.remove': () => {
      const cell = activeCell()
      if (!cell) return
      change((current) => removeBreak(current, cell.row, cell.column))
    },
    'print.breaks.reset': () => change((current) => ({ ...current, rowBreaks: undefined, colBreaks: undefined })),
    'print.gridlines': () => change((current) => ({ ...current, gridLines: !current.gridLines })),
    'print.headings': () => change((current) => ({ ...current, headings: !current.headings })),
    'print.view.break-preview': () => {
      views.setView(views.view() === 'preview' ? 'normal' : 'preview')
    },
    'print.view.normal': () => views.setView('normal'),
  }
  for (const [key, preset] of Object.entries(MARGIN_PRESETS)) actions[`print.margins.${key}`] = () => change({ margins: preset.margins })
  for (const paper of PAPER_SIZES) actions[`print.size.${paper.code}`] = () => change({ paperSize: paper.code })
  const fitChoices = [0, 1, 2, 3, 4, 5, 6, 8, 10]
  for (const pages of fitChoices) {
    actions[`print.fit-width.${pages}`] = () => change((current) => fitTo(current, 'fitToWidth', pages))
    actions[`print.fit-height.${pages}`] = () => change((current) => fitTo(current, 'fitToHeight', pages))
  }
  const scales = [25, 50, 75, 85, 100, 115, 125, 150, 200, 400]
  for (const percent of scales) actions[`print.scale.${percent}`] = () => change((current) => ({ ...current, fitToPage: false, fitToWidth: undefined, fitToHeight: undefined, scale: percent }))
  for (const [id, run] of Object.entries(actions)) {
    disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => { run(); return true } }))
  }

  // ------------------------------------------------------------------ ribbon: Page Layout tab

  /** Re-evaluates whenever print settings, the active sheet or the view mode change. */
  const watch = <T,>(read: () => T) => new Observable<T>((subscriber) => {
    const emit = () => subscriber.next(read())
    emit()
    const offStore = store.subscribe(emit)
    const offLayer = views.subscribe(emit)
    const offSheet = univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, emit)
    return () => {
      offStore()
      offLayer()
      offSheet.dispose()
    }
  })
  const current = () => {
    const a = active()
    return a ? store.settings(a.unitId, a.sheetId) : {}
  }
  const button = (id: string, title: string, order: number, extra: Record<string, unknown> = {}) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, ...extra }) },
  })
  const dropdown = (id: string, title: string, iconKey: string, tooltip: string, order: number, entries: Array<[string, string]>) => {
    const children: Record<string, unknown> = {}
    entries.forEach(([commandId, label], i) => Object.assign(children, button(commandId, label, i)))
    return { [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.SUBITEMS, icon: iconKey, title, tooltip }), ...children } }
  }
  const pagesLabel = (n: number) => (n === 0 ? 'Automatic' : `${n} page${n === 1 ? '' : 's'}`)
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    ribbon: {
      'ribbon.pageLayout': {
        order: 1.5,
        title: 'Page Layout',
        'ribbon.pageLayout.setup': {
          order: 0,
          title: 'Page Setup',
          ...dropdown('print.menu.margins', 'Margins', 'print-margins-icon', 'Page margins', 0, [
            ...Object.entries(MARGIN_PRESETS).map(([key, preset]) => [`print.margins.${key}`, preset.label] as [string, string]),
            ['print.margins.custom', 'Custom Margins…'],
          ]),
          ...dropdown('print.menu.orientation', 'Orientation', 'print-orientation-icon', 'Portrait or landscape pages', 1, [
            ['print.orientation.portrait', 'Portrait'],
            ['print.orientation.landscape', 'Landscape'],
          ]),
          ...dropdown('print.menu.size', 'Size', 'print-size-icon', 'Paper size', 2, PAPER_SIZES.map((paper) => [`print.size.${paper.code}`, paper.name])),
          ...dropdown('print.menu.area', 'Print Area', 'print-area-icon', 'Choose the cells to print', 3, [
            ['print.area.set', 'Set Print Area'],
            ['print.area.add', 'Add to Print Area'],
            ['print.area.clear', 'Clear Print Area'],
          ]),
          ...dropdown('print.menu.breaks', 'Breaks', 'print-breaks-icon', 'Page breaks', 4, [
            ['print.breaks.insert', 'Insert Page Break'],
            ['print.breaks.remove', 'Remove Page Break'],
            ['print.breaks.reset', 'Reset All Page Breaks'],
          ]),
          ...button('print.titles', 'Print Titles', 5, { icon: 'print-titles-icon', tooltip: 'Rows and columns to repeat on every page' }),
          ...button('print.page-setup', 'Page Setup', 6, { icon: 'print-size-icon', tooltip: 'Page Setup and Print Preview' }),
        },
        'ribbon.pageLayout.scale': {
          order: 1,
          title: 'Scale to Fit',
          ...dropdown('print.menu.width', 'Width', 'print-scale-icon', 'Fit the printout to this many pages wide', 0, fitChoices.map((n) => [`print.fit-width.${n}`, pagesLabel(n)])),
          ...dropdown('print.menu.height', 'Height', 'print-scale-icon', 'Fit the printout to this many pages tall', 1, fitChoices.map((n) => [`print.fit-height.${n}`, pagesLabel(n)])),
          ...dropdown('print.menu.scale', 'Scale', 'print-scale-icon', 'Print larger or smaller', 2, scales.map((p) => [`print.scale.${p}`, `${p}%`])),
        },
        'ribbon.pageLayout.options': {
          order: 2,
          title: 'Sheet Options',
          ...button('print.gridlines', 'Print Gridlines', 0, { icon: 'print-grid-icon', tooltip: 'Print the gridlines', activated$: watch(() => !!current().gridLines) }),
          ...button('print.headings', 'Print Headings', 1, { icon: 'print-headings-icon', tooltip: 'Print row numbers and column letters', activated$: watch(() => !!current().headings) }),
        },
        'ribbon.pageLayout.view': {
          order: 3,
          title: 'View',
          ...button('print.view.break-preview', 'Page Break Preview', 0, {
            icon: 'print-breakview-icon',
            tooltip: 'Show where pages break; drag a break to move it',
            activated$: watch(() => views.view() === 'preview'),
          }),
          ...button('print.open-preview', 'Print…', 1, { icon: 'print-icon', tooltip: 'Print Preview (Ctrl+P)' }),
          ...button('print.export-pdf', 'Export PDF…', 2, { icon: 'print-pdf-icon', tooltip: 'Save as a PDF file' }),
        },
      },
    },
  })
  // The View tab gets the view switches too, as in Excel (Workbook Views: Normal, Page Break Preview).
  const viewIs = (view: SheetView) => watch(() => views.view() === view)
  menus.mergeMenu({
    'ribbon.view': {
      'ribbon.view.workbook-views': {
        ...button('print.view.normal', 'Normal', -2, { icon: 'print-normalview-icon', tooltip: 'The ordinary sheet view, without page breaks', activated$: viewIs('normal') }),
        'print.view.break-preview.view-tab': {
          order: -1,
          menuItemFactory: () => ({
            id: 'print.view.break-preview',
            type: MenuItemType.BUTTON,
            icon: 'print-breakview-icon',
            title: 'Page Break Preview',
            tooltip: 'Show where pages break; drag a break to move it',
            activated$: viewIs('preview'),
          }),
        },
      },
    },
  })
  // Insert › Text › Header & Footer, as in Excel (the Print dialog's Header/Footer page).
  menus.mergeMenu({
    'ribbon.insert': {
      'ribbon.insert.text': {
        order: 0.95,
        title: 'Text',
        ...button('print.header-footer', 'Header & Footer', 1, { icon: 'print-header-footer-icon', tooltip: 'Text at the top and bottom of every printed page' }),
      },
    },
  })

  // ------------------------------------------------------------------ Ctrl/Cmd+P

  const onKeyDown = (event: KeyboardEvent) => {
    if (!(event.metaKey || event.ctrlKey) || event.altKey || event.shiftKey || event.key.toLowerCase() !== 'p') return
    if (!gridHasFocus(univerAPI)) return
    event.preventDefault()
    event.stopPropagation()
    open('print')
  }
  window.addEventListener('keydown', onKeyDown, true)
  disposables.push({ dispose: () => window.removeEventListener('keydown', onKeyDown, true) })

  // Handle for automated tests and console use in development builds, next to `window.__sheet`.
  if (import.meta.env.DEV) {
    const api = {
      store,
      views,
      /** Pages of the active sheet (or `sheetId`) with its current settings, or with `settings` given. */
      paginate: (settings?: PrintSettings, sheetId?: string) => {
        const a = active()
        const worksheet = a && (sheetId ? a.fWorkbook.getWorkbook().getSheetBySheetId(sheetId) : a.fSheet.getSheet())
        if (!a || !worksheet) return null
        return paginate(liveMetrics(injector, worksheet), settings ?? store.settings(a.unitId, worksheet.getSheetId()))
      },
      settings: () => current(),
      update: (patch: Partial<PrintSettings>) => change(patch),
      open: (mode?: 'print' | 'pdf', tab?: PageSetupTab) => open(mode, tab),
      setView: (view: SheetView) => views.setView(view),
      breaks: async () => (await breakLayer()).flush(),
      locateBreak: async (axis: 'row' | 'column', index: number) => (await breakLayer()).locate(axis, index),
      renderPage: async (index = 0, scope: PrintScope = 'sheet') => (await load())?.renderPageHtml(scope, index) ?? null,
      layouts: async (scope: PrintScope = 'sheet') => (await load())?.layouts(scope) ?? null,
      exportPdf: async (scope: PrintScope = 'sheet') => (await load())?.pdfBytes(scope) ?? null,
      print: async (scope: PrintScope = 'sheet') => (await load())?.print(scope),
      load,
    }
    ;(window as unknown as { __print?: unknown }).__print = api
  }

  return () => {
    disposed = true
    setPrintActions(null)
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
    store.dispose()
  }
}

/**
 * True when keyboard focus is in the spreadsheet (the grid or Univer's cell
 * editor), not in a form field, a dialog or another app panel.
 */
function gridHasFocus(api: FUniver): boolean {
  const fWorkbook = api.getActiveWorkbook()
  const canvas = fWorkbook ? document.getElementById(`univer-sheet-main-canvas_${fWorkbook.getId()}`) : null
  const focused = document.activeElement as HTMLElement | null
  if (!canvas || !focused) return false
  if (focused === document.body) return true
  if (focused.matches('input, textarea, select') || focused.closest('[role="dialog"]')) return false
  // Univer's container is the element the grid was mounted in: the parent of the outermost
  // "univer-" element above the canvas. The cell editor lives there too, beside the workbench.
  let root: HTMLElement = canvas
  for (let node = canvas.parentElement; node && node !== document.body; node = node.parentElement) {
    if ([...node.classList].some((name) => name.startsWith('univer-'))) root = node
  }
  const container = root.parentElement
  return !!container && container !== document.body && container.contains(focused)
}
