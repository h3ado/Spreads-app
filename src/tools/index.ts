import { IconManager, IMenuManagerService, IShortcutService, KeyCode, MenuItemType, MetaKeys, whenSheetEditorFocused } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { SortRangeAscCommand, SortRangeAscInCtxMenuCommand, SortRangeDescCommand, SortRangeDescInCtxMenuCommand } from '@univerjs/sheets-sort-ui'
import { createElement } from 'react'
import { onSuggestionsSetting, suggestionsEnabled } from '../suggest/settings'
import { registerGhostExtension } from './flash-fill/ghost'
import { ToolState } from './shared/state'

type Runtime = typeof import('./runtime')
type DataTools = import('./runtime').DataTools
type DialogName = import('./runtime').DialogName

/** Menu icons: 16-unit line drawings in the current text colour, one per tool. */
const ICONS: Record<string, string[]> = {
  'sheet-tools-icon-duplicates': ['M2.5 3.5h11M2.5 6.5h11M2.5 9.5h6', 'M10.5 10.5l3 3M13.5 10.5l-3 3'],
  'sheet-tools-icon-split': ['M2.5 3h4.5v10H2.5zM9 3h4.5v10H9z', 'M7 8h2'],
  'sheet-tools-icon-flash': ['M9 1.5L4 9h3.5L6.5 14.5 12 6.5H8.5z'],
  'sheet-tools-icon-consolidate': ['M2 2.5h4v3H2zM10 2.5h4v3h-4zM5.5 10.5h5v3h-5z', 'M4 5.5v2.5h8V5.5M8 8v2.5'],
  'sheet-tools-icon-sort': ['M4.5 2.5v11M2.5 11.5l2 2 2-2', 'M9 4h5M9 7.5h3.5M9 11h2'],
  'sheet-tools-icon-filter': ['M2 3h12l-4.5 5.5v4L6.5 14V8.5z', 'M11.5 11.5h3M13 10v3'],
  'sheet-tools-icon-group': ['M5.5 2.5h-2v11h2', 'M8 4.5h6M8 8h6M8 11.5h6'],
  'sheet-tools-icon-ungroup': ['M5.5 2.5h-2v4M3.5 9.5v4h2', 'M8 4.5h6M8 8h6M8 11.5h6'],
  'sheet-tools-icon-subtotal': ['M2.5 3h11M2.5 6h11M2.5 9h11', 'M2.5 12.5h11', 'M9.5 11.5h4v2h-4z'],
}

function icon(paths: string[]) {
  return () => createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true, fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round' },
    ...paths.map((d, i) => createElement('path', { key: i, d })),
  )
}

type Action = (tools: DataTools) => unknown

interface Entry {
  id: string
  title: string
  tooltip?: string
  icon?: string
  run: Action
}

const dialog = (name: DialogName): Action => (tools) => tools.openDialog(name)

/**
 * Data tools: Remove Duplicates, Text to Columns, Flash Fill, grouping and outline, Subtotals, Advanced Filter, Consolidate, extra sorting.
 * Called once on the UI thread after the grid starts. Workbooks are replaced when the
 * user opens a file or starts a new one, so anything installed here must follow the
 * active workbook rather than capture it.
 *
 * Installed eagerly: the menus, the shortcuts and the tools' saved state (it must be
 * registered before a workbook loads, or its outline would be dropped on open). The
 * commands, dialogs and outline gutter are a separate chunk, loaded on first use or
 * when an opened workbook has an outline to draw.
 *
 * @returns a function that removes everything this installed.
 */
export function installDataTools(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const disposables: IDisposable[] = []
  const injector = engine.univer.__getInjector()
  const state = new ToolState(engine)
  let disposed = false
  let tools: DataTools | null = null
  let loading: Promise<Runtime> | null = null

  const load = (): Promise<DataTools | null> => {
    loading ??= import('./runtime').then((runtime) => {
      // The grid may have been torn down while the chunk was downloading.
      if (!disposed) tools = runtime.startDataTools(engine, state)
      return runtime
    })
    return loading.then(() => tools)
  }
  // Sort A to Z and Z to A, with Excel's handling of one cell, one column and a header row (sort/excel-sort.ts).
  // Their handlers only pass the click on to Univer's sort service, which is what ours is handed.
  for (const command of [SortRangeAscCommand, SortRangeDescCommand, SortRangeAscInCtxMenuCommand, SortRangeDescInCtxMenuCommand]) {
    const original = command.handler
    command.handler = (accessor, params) => original({
      get: (id: never) => {
        const service = accessor.get(id) as never
        return { triggerSortDirectly: (ascending: boolean) => import('./runtime').then((runtime) => runtime.sortAsExcel(engine, service, ascending)) }
      },
    } as never, params)
    disposables.push({ dispose: () => { command.handler = original } })
  }

  // The gutter lives in the lazy chunk; an outline in a freshly opened workbook needs it straight away.
  disposables.push({ dispose: state.subscribe(() => { if (!tools && state.hasOutline()) void load() }) })

  // ---- Flash Fill's preview while typing: the ghost painter starts with the grid, the rest loads on demand.
  registerGhostExtension()
  let previewTimer: ReturnType<typeof setTimeout> | null = null
  disposables.push(engine.univerAPI.addEvent(engine.univerAPI.Event.CommandExecuted, ({ id, params, options }) => {
    if (id !== 'sheet.mutation.set-range-values' || options?.onlyLocal || (options as { fromCollab?: boolean } | undefined)?.fromCollab) return
    if (!suggestionsEnabled()) return
    const { unitId, subUnitId, cellValue } = (params ?? {}) as { unitId?: string; subUnitId?: string; cellValue?: Record<string, Record<string, { v?: unknown; f?: unknown } | null>> }
    if (!unitId || !subUnitId || !cellValue) return
    const rows = Object.keys(cellValue)
    if (rows.length !== 1) return
    const columns = Object.keys(cellValue[rows[0]] ?? {})
    if (columns.length !== 1) return
    const cell = cellValue[rows[0]][columns[0]]
    if (!cell || cell.f || cell.v === undefined || cell.v === null || cell.v === '') return
    const row = Number(rows[0])
    const column = Number(columns[0])
    // Cheap gate before loading anything: the next row has data beside this column but none in it.
    const sheet = engine.univerAPI.getWorkbook(unitId)?.getSheetBySheetId(subUnitId)?.getSheet()
    if (!sheet) return
    const has = (r: number, c: number) => c >= 0 && sheet.getCellRaw(r, c)?.v !== undefined && sheet.getCellRaw(r, c)?.v !== null && sheet.getCellRaw(r, c)?.v !== ''
    if (has(row + 1, column) || !(has(row + 1, column - 1) || has(row + 1, column + 1))) return
    if (previewTimer) clearTimeout(previewTimer)
    previewTimer = setTimeout(() => {
      previewTimer = null
      void load().then((loaded) => loaded?.flashFillAutoPreview(unitId, subUnitId, row, column))
    }, 200)
  }))
  disposables.push({ dispose: onSuggestionsSetting(() => { if (!suggestionsEnabled()) tools?.flashFillDismiss() }) })
  disposables.push({ dispose: () => { if (previewTimer) clearTimeout(previewTimer) } })

  const icons = injector.get(IconManager)
  for (const [key, paths] of Object.entries(ICONS)) disposables.push(icons.register(key, icon(paths)))

  const commands = injector.get(ICommandService)
  const register = (entry: Entry) => {
    disposables.push(commands.registerCommand({
      id: entry.id,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then((loaded) => loaded && loaded.guard(async () => entry.run(loaded)))
        return true
      },
    }))
    return entry
  }
  const button = (entry: Entry, order: number) => ({
    [entry.id]: { order, menuItemFactory: () => ({ id: entry.id, type: MenuItemType.BUTTON, title: entry.title, tooltip: entry.tooltip ?? entry.title, icon: entry.icon }) },
  })
  /** A dropdown whose entries are commands named after their menu ids (see the chart menu for why it is a plain schema). */
  const dropdown = (id: string, title: string, iconKey: string, tooltip: string, order: number, entries: Entry[]) => ({
    [id]: {
      order,
      menuItemFactory: () => ({ id, type: MenuItemType.SUBITEMS, icon: iconKey, title, tooltip }),
      ...Object.assign({}, ...entries.map((entry, i) => ({ [entry.id]: { order: i, menuItemFactory: () => ({ id: entry.id, type: MenuItemType.BUTTON, title: entry.title }) } }))),
    },
  })

  const P = 'sheet-tools'
  const duplicates = register({ id: `${P}.remove-duplicates`, title: 'Remove Duplicates', icon: 'sheet-tools-icon-duplicates', tooltip: 'Delete rows that repeat an earlier row', run: dialog('removeDuplicates') })
  const split = register({ id: `${P}.text-to-columns`, title: 'Text to Columns', icon: 'sheet-tools-icon-split', tooltip: 'Split one column of text into several', run: dialog('textToColumns') })
  const flash = register({ id: `${P}.flash-fill`, title: 'Flash Fill', icon: 'sheet-tools-icon-flash', tooltip: 'Fill this column from the examples typed in it (Ctrl/Cmd+E)', run: (t) => t.flashFillWithMessage() })
  const flashPreview = register({
    id: `${P}.flash-fill-preview`,
    title: 'Flash Fill Preview',
    tooltip: 'Show what Flash Fill would write, and the other patterns that fit, before filling',
    run: (t) => {
      const message = t.flashFillPreview()
      if (message) engine.univerAPI.showMessage({ content: message, type: 'warning' as never, duration: 4000 })
    },
  })
  const consolidate = register({ id: `${P}.consolidate`, title: 'Consolidate', icon: 'sheet-tools-icon-consolidate', tooltip: 'Combine several ranges into one', run: dialog('consolidate') })
  const sort = register({ id: `${P}.custom-sort`, title: 'Advanced Sort', icon: 'sheet-tools-icon-sort', tooltip: 'Sort by colour, custom list, case or left to right', run: dialog('sort') })
  const subtotal = register({ id: `${P}.subtotal`, title: 'Subtotal', icon: 'sheet-tools-icon-subtotal', tooltip: 'Insert subtotals and a grand total', run: dialog('subtotal') })
  const filter = [
    register({ id: `${P}.advanced-filter`, title: 'Advanced Filter…', run: dialog('advancedFilter') }),
    register({ id: `${P}.clear-advanced-filter`, title: 'Clear Advanced Filter', run: (t) => t.clearAdvancedFilter() }),
  ]
  const groupRows = register({ id: `${P}.group-rows`, title: 'Group Rows', run: (t) => t.group({ axis: 'rows' }) })
  const groupColumns = register({ id: `${P}.group-columns`, title: 'Group Columns', run: (t) => t.group({ axis: 'columns' }) })
  const auto = register({ id: `${P}.auto-outline`, title: 'Auto Outline', run: (t) => t.autoOutline() })
  const ungroupRows = register({ id: `${P}.ungroup-rows`, title: 'Ungroup Rows', run: (t) => t.ungroup({ axis: 'rows' }) })
  const ungroupColumns = register({ id: `${P}.ungroup-columns`, title: 'Ungroup Columns', run: (t) => t.ungroup({ axis: 'columns' }) })
  const clear = register({ id: `${P}.clear-outline`, title: 'Clear Outline', run: (t) => t.clearOutline() })
  const showDetail = register({ id: `${P}.show-detail`, title: 'Show Detail', icon: 'sheet-tools-icon-show-detail', tooltip: 'Expand the collapsed group at the selected cells', run: (t) => t.detail(true) })
  const hideDetail = register({ id: `${P}.hide-detail`, title: 'Hide Detail', icon: 'sheet-tools-icon-hide-detail', tooltip: 'Collapse the group the selected cells are in', run: (t) => t.detail(false) })
  // Shortcuts and the context menu group whatever is selected: rows, or columns when whole columns are selected.
  const group = register({ id: `${P}.group`, title: 'Group', run: (t) => t.group() })
  const ungroup = register({ id: `${P}.ungroup`, title: 'Ungroup', run: (t) => t.ungroup() })

  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    'ribbon.data': {
      'ribbon.data.organization': {
        ...button(sort, 30),
        ...dropdown(`${P}.menu.filter`, 'Advanced Filter', 'sheet-tools-icon-filter', 'Filter with a criteria range', 31, filter),
      },
      // Two groups of this feature's own: tools that reshape data, and the outline.
      'ribbon.data.tools': {
        order: 40,
        ...button(duplicates, 0),
        ...button(split, 1),
        ...button(flash, 2),
        ...button({ ...flashPreview, icon: 'sheet-tools-icon-flash-preview' }, 2.5),
        ...button(consolidate, 3),
      },
      'ribbon.data.outline': {
        order: 41,
        ...dropdown(`${P}.menu.group`, 'Group', 'sheet-tools-icon-group', 'Group rows or columns (Shift+Alt+Right)', 0, [groupRows, groupColumns, auto]),
        ...dropdown(`${P}.menu.ungroup`, 'Ungroup', 'sheet-tools-icon-ungroup', 'Ungroup rows or columns (Shift+Alt+Left)', 1, [ungroupRows, ungroupColumns, clear]),
        ...button(subtotal, 2),
        ...button(showDetail, 3),
        ...button(hideDetail, 4),
      },
    },
  })
  menus.mergeMenu({
    'contextMenu.mainArea': {
      'contextMenu.data': {
        ...button(flash, 20),
        ...button({ ...flashPreview, icon: 'sheet-tools-icon-flash-preview' }, 20.5),
        ...button({ ...duplicates, title: 'Remove Duplicates…' }, 21),
        ...button({ ...split, title: 'Text to Columns…' }, 22),
        ...button({ ...group, icon: 'sheet-tools-icon-group' }, 23),
        ...button({ ...ungroup, icon: 'sheet-tools-icon-ungroup' }, 24),
      },
    },
    'contextMenu.rowHeader': { 'contextMenu.layout': { ...button({ ...groupRows, icon: 'sheet-tools-icon-group' }, 30), ...button({ ...ungroupRows, icon: 'sheet-tools-icon-ungroup' }, 31) } },
    'contextMenu.colHeader': { 'contextMenu.layout': { ...button({ ...groupColumns, icon: 'sheet-tools-icon-group' }, 30), ...button({ ...ungroupColumns, icon: 'sheet-tools-icon-ungroup' }, 31) } },
  })

  const shortcuts = injector.get(IShortcutService)
  disposables.push(
    shortcuts.registerShortcut({ id: flash.id, binding: KeyCode.E | MetaKeys.CTRL_COMMAND, preconditions: whenSheetEditorFocused }),
    shortcuts.registerShortcut({ id: group.id, binding: KeyCode.ARROW_RIGHT | MetaKeys.SHIFT | MetaKeys.ALT, preconditions: whenSheetEditorFocused }),
    shortcuts.registerShortcut({ id: ungroup.id, binding: KeyCode.ARROW_LEFT | MetaKeys.SHIFT | MetaKeys.ALT, preconditions: whenSheetEditorFocused }),
  )

  // Handle for automated tests and console use in development builds only, next to `window.__sheet`:
  // every property is an async function that loads the tools and calls the method of that name.
  if (import.meta.env.DEV) {
    (window as unknown as { __tools?: unknown }).__tools = new Proxy({}, {
      get: (_target, name: string) => async (...args: unknown[]) => {
        const loaded = await load()
        const method = loaded && (loaded as unknown as Record<string, unknown>)[name]
        if (typeof method !== 'function') throw new Error(`window.__tools has no method "${name}"`)
        return (method as (...a: unknown[]) => unknown).apply(loaded, args)
      },
    })
  }

  return () => {
    disposed = true
    tools?.dispose()
    tools = null
    disposables.forEach((d) => d.dispose())
    state.dispose()
    if (import.meta.env.DEV) delete (window as unknown as { __tools?: unknown }).__tools
  }
}
