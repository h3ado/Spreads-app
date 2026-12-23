/**
 * The menu items of Excel's buttons on Insert, Page Layout, Formulas, Data, Review and View (Home's
 * are in ./index.ts, with the commands and the state the items show). A chunk of its own, fetched
 * while the grid starts, so the lists here (chart families, equations, …) stay out of start-up.
 */
import { MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, ICommandService, IDisposable, Injector } from '@univerjs/presets'
import { map, Observable } from 'rxjs'
import { CHART_FAMILY_IDS } from '../univer/ribbon-layout'
import { INSERT_FUNCTION } from './consts'
import { CHART_FAMILIES, EQUATIONS, MORE_CATEGORIES, WORDART } from './data'
import type { Entry, RibbonNodes } from './nodes'
import { slicersApply } from '../dashboard/applies'
import { getPrintActions } from '../print/current'

export interface OtherTabsDeps extends RibbonNodes {
  api: FUniver
  injector: Injector
  commands: ICommandService
  disposables: IDisposable[]
  menus: { mergeMenu(source: object): void }
  /** A greyed button for something Excel has and this app does not yet. */
  missing(id: string, icon: string, order: number): Record<string, unknown>
  watch<T>(read: () => T): Observable<T>
  headings$: Observable<boolean>
  recentOptions$: Observable<Array<{ label: string; value: string }>>
  readOnly$: Observable<boolean>
  comments(): unknown[]
  hasCommentHere(): boolean
}

/**
 * The current value beside Width, Height and Zoom, as Excel's lists show it. A Univer menu's name is
 * fixed, so the value is a custom property on <html> that ribbon-excel.css writes after the name.
 */
function showValues({ api, commands, disposables, watch }: OtherTabsDeps): void {
  const root = document.documentElement
  const set = (name: string, value: string) => root.style.setProperty(name, `"${value}"`)
  const pages = (n: number | undefined) => (!n ? 'Automatic' : `${n} page${n === 1 ? '' : 's'}`)
  const fit = watch(() => {
    const workbook = api.getActiveWorkbook()
    const settings = workbook ? getPrintActions()?.settings?.(workbook.getId(), workbook.getActiveSheet().getSheetId()) : null
    return settings?.fitToPage ? [pages(settings.fitToWidth ?? 1), pages(settings.fitToHeight ?? 1)] : [pages(0), pages(0)]
  }).subscribe(([width, height]) => {
    set('--sa-value-width', width)
    set('--sa-value-height', height)
  })
  const zoom = () => set('--sa-value-zoom', `${Math.round((api.getActiveWorkbook()?.getActiveSheet()?.getZoom() ?? 1) * 100)}%`)
  zoom()
  disposables.push(
    { dispose: () => fit.unsubscribe() },
    api.addEvent(api.Event.ActiveSheetChanged, zoom),
    commands.onCommandExecuted(({ id }) => { if (id === 'sheet.operation.set-zoom-ratio') zoom() }),
  )
}

export function installOtherTabs(deps: OtherTabsDeps): void {
  const { api, injector, menus, button, menu, missing, watch, headings$, recentOptions$, readOnly$, comments, hasCommentHere } = deps
  showValues(deps)
  const applies$ = watch(() => {
    const workbook = api.getActiveWorkbook()
    const range = workbook?.getActiveRange()?.getRange()
    return workbook && range ? slicersApply(injector, workbook.getId(), workbook.getActiveSheet().getSheetId(), range) : { slicer: false, timeline: false }
  })
  const options = (id: string, title: string, icon: string, tooltip: string, order: number, commandId: string, choices: Array<[value: string, label: string]>) =>
    menu(id, title, icon, tooltip, order, choices.map(([value, label]): Entry => [value, label, commandId, { value }]))
  const chartFamilies = Object.assign({}, ...CHART_FAMILY_IDS.flat().map((id, i) => {
    const family = CHART_FAMILIES[id]
    return menu(id, family.title, family.icon, family.tooltip, 11 + i / 10, family.entries.map(([type, subtype, label]): Entry => [`${type}-${subtype}`, label, 'sheet-chart.insert', { type, subtype }]))
  }))

  // The sheet's view and its ruler (src/print/views.ts).
  const views$ = new Observable<{ layout: boolean; ruler: boolean }>((subscriber) => {
    const views = getPrintActions()?.views
    const emit = () => subscriber.next({ layout: views?.view() === 'layout', ruler: !!views?.ruler })
    emit()
    const stops = [views?.subscribe(emit), ...[api.Event.ActiveSheetChanged, api.Event.WorkbookCreated].map((event) => api.addEvent(event, () => queueMicrotask(emit)))]
    return () => stops.forEach((stop) => (typeof stop === 'function' ? stop() : stop?.dispose()))
  })

  menus.mergeMenu({
    'ribbon.insert': {
      'ribbon.insert.tables': button('xl.recommended-pivots', 'Recommended PivotTables', 'xl-recommended-pivots-icon', 'PivotTables that suit the selected data, to choose from', 'xl.recommended-pivots', 10),
      'ribbon.insert.forms': { order: 0.1, title: 'Forms', ...missing('xl.forms', 'xl-forms-icon', 0) },
      'ribbon.insert.illustrations': {
        ...missing('xl.smartart', 'xl-smartart-icon', 40),
        ...button('xl.screenshot', 'Screenshot', 'xl-screenshot-icon', 'Insert a picture of the selected cells (of the whole sheet when one cell is selected)', 'xl.screenshot', 41),
      },
      'ribbon.insert.charts': chartFamilies,
      'ribbon.insert.filters': {
        order: 0.8,
        title: 'Filters',
        ...button('dashboard.insert-slicer', 'Slicer', 'dashboard-slicer-icon', 'Filter the selected table or range (and charts, pivots, data tables) with buttons', 'dashboard.insert-slicer', 22, { disabled$: applies$.pipe(map((on) => !on.slicer)) }),
        ...button('dashboard.insert-timeline', 'Timeline', 'dashboard-timeline-icon', 'Filter the selected table or range by a span of dates', 'dashboard.insert-timeline', 23, { disabled$: applies$.pipe(map((on) => !on.timeline)) }),
      },
      'ribbon.insert.text': {
        order: 0.95,
        title: 'Text',
        ...options('xl.wordart', 'WordArt', 'xl-wordart-icon', 'Insert large decorative text', 40, 'xl.wordart', WORDART.map((style) => [style.key, style.label])),
        ...missing('xl.object', 'xl-object-icon', 41),
      },
      'ribbon.insert.symbols': {
        order: 1,
        title: 'Symbols',
        ...options('xl.equation', 'Equation', 'xl-equation-icon', 'Insert a common equation as text in a box', 0, 'xl.equation', EQUATIONS.map(([key, label]) => [key, label])),
        ...button('xl.symbol', 'Symbol', 'xl-symbol-icon', 'Add a symbol that is not on the keyboard to the cell', 'xl.symbol', 1),
      },
    },
    'ribbon.pageLayout': {
      'ribbon.pageLayout.headings': button('xl.headings-view', 'View Headings', 'xl-tick-on-icon', 'Show or hide the row numbers and column letters on screen', 'xl.toggle-headings', 0, { activated$: headings$ }),
    },
    'ribbon.formulas': {
      'ribbon.formulas.basic': {
        'xl.fx.recent': {
          order: -0.5,
          menuItemFactory: () => ({ id: 'xl.fx.recent', type: MenuItemType.SELECTOR, icon: 'xl-fx-recent-icon', title: 'Recently Used', tooltip: 'The last ten functions you inserted', selections: recentOptions$, selectionsCommandId: INSERT_FUNCTION }),
        },
        ...options('xl.fx.more', 'More Functions', 'xl-fx-more-icon', 'Statistical, engineering, information, database, compatibility, web and cube functions', 50, 'xl.fx.category', MORE_CATEGORIES.map(([key, label]) => [key, `${label}…`])),
      },
    },
    'ribbon.data': {
      'ribbon.data.queries': {
        ...button('xl.refresh-all', 'Refresh All', 'connections-icon-refresh', 'Refresh every connection, query, linked data type and PivotTable of this workbook', 'xl.refresh-all', -5),
        ...menu('xl.queries-connections', 'Queries & Connections', 'query-icon-panel', 'The queries and the data connections of this workbook', -4, [
          ['queries', 'Queries', 'query.open-panel'],
          ['connections', 'Connections', 'connections.open-panel'],
        ]),
        ...button('xl.connection-properties', 'Properties', 'xl-properties-icon', 'How the connection behind the selected cells fetches and refreshes its data', 'xl.connection-properties', -3),
      },
      'ribbon.data.linked': missing('xl.data-type.currencies', 'xl-currencies-icon', 0.5),
    },
    'ribbon.review': {
      'ribbon.review.proofing': {
        order: -1,
        title: 'Proofing',
        ...missing('xl.spelling', 'xl-spelling-icon', 0),
        ...missing('xl.thesaurus', 'xl-thesaurus-icon', 1),
        ...button('xl.workbook-statistics', 'Workbook Statistics', 'xl-statistics-icon', 'Count the sheets, cells with data, formulas, tables, charts and comments', 'xl.workbook-statistics', 2),
      },
      'ribbon.review.comments': {
        // Greyed until they apply, as in Excel: a comment in the selected cell, or any on the sheet.
        ...button('xl.comment.delete', 'Delete Comment', 'xl-comment-delete-icon', 'Delete the comment of the selected cell', 'xl.comment.delete', 2, { disabled$: watch(() => !hasCommentHere()) }),
        ...button('xl.comment.previous', 'Previous Comment', 'xl-comment-previous-icon', 'Go to the comment before this cell', 'xl.comment.previous', 3, { disabled$: watch(() => comments().length === 0) }),
        ...button('xl.comment.next', 'Next Comment', 'xl-comment-next-icon', 'Go to the comment after this cell', 'xl.comment.next', 4, { disabled$: watch(() => comments().length === 0) }),
        ...button('xl.comment.show-hide', 'Show/Hide Comment', 'xl-comment-show-icon', 'Show the comment of the selected cell, or hide it again', 'xl.comment.show-hide', 5, { disabled$: watch(() => !hasCommentHere()) }),
      },
      'ribbon.review.read-only': {
        order: 3,
        title: 'Read-Only',
        ...button('xl.read-only', 'Always Open Read-Only', 'xl-read-only-icon', 'Ask everyone who opens this workbook to open it read-only (saved in the file)', 'xl.read-only', 0, { activated$: readOnly$ }),
      },
      'ribbon.review.ink': { order: 4, title: 'Ink', ...missing('xl.hide-ink', 'xl-hide-ink-icon', 0) },
    },
    'ribbon.view': {
      'ribbon.view.workbook-views': button('xl.view.page-layout', 'Page Layout', 'xl-page-layout-icon', 'Page Layout: work on the sheet page by page, with margins, headers and footers', 'xl.view.page-layout', -0.5, { activated$: views$.pipe(map((v) => v.layout)) }),
      'ribbon.view.Visibility': {
        // As in Excel, the ruler is there in Page Layout view only.
        ...button('xl.show.ruler', 'Ruler', 'xl-tick-on-icon', 'Show or hide the rulers of Page Layout view', 'xl.show.ruler', 0, { disabled$: views$.pipe(map((v) => !v.layout)), activated$: views$.pipe(map((v) => v.layout && v.ruler)) }),
        ...button('xl.show.headings', 'Headings', 'xl-tick-on-icon', 'Show or hide the row numbers and column letters', 'xl.toggle-headings', 6, { activated$: headings$ }),
      },
      'ribbon.view.zoom': button('xl.zoom-selection', 'Zoom to Selection', 'xl-zoom-selection-icon', 'Zoom so the selected cells fill the window', 'xl.zoom-selection', 2),
      'ribbon.view.display': {
        ...button('xl.new-window', 'New Window', 'xl-new-window-icon', 'Open this workbook as it is now in a new window (a copy: the two windows do not share later changes)', 'xl.new-window', -5),
        ...missing('xl.arrange-all', 'xl-arrange-all-icon', -4),
        ...missing('xl.split', 'xl-split-icon', 20),
        ...missing('xl.window-hide', 'xl-window-hide-icon', 21),
        ...missing('xl.window-unhide', 'xl-window-unhide-icon', 22),
        ...missing('xl.switch-windows', 'xl-switch-windows-icon', 23),
      },
    },
  })
}
