/**
 * Excel's ribbon arrangement: which tab and group each button lives in, and the buttons and menus
 * Excel has that are only another way to an existing command (Cut, the six align buttons, Home ›
 * Cells and Editing, Sort A to Z, Freeze Top Row, …).
 *
 * Univer and the app's features each put their buttons in a group of their own choosing. This
 * module, installed last, re-homes them: `RIBBON_MOVES` (in ./ribbon-layout.ts) takes a menu node
 * out of one group and merges it into another (same id, so it keeps its state, name and tests),
 * `RIBBON_DROPS` takes out the ones a new button or menu replaces. Univer has no call for removing
 * a node, so the nodes are taken from its menu tree directly (`IMenuManagerService._menu`, Univer
 * 1.6.3: re-check when upgrading); a plugin that adds its buttons later is caught on the next menu
 * change. This applies to every ribbon style (Excel, Classic, Compact).
 *
 * One menu id can be in one place with one look. A command shown a second time gets a menu id of
 * its own (`xl.…`) with `commandId` pointing at the command; `alias` also carries over the
 * original's state (pressed, disabled).
 *
 * Sizes, short names and captions are in ./ribbon-layout.ts (EXCEL_RIBBON); icons in src/icons.
 */
import { IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IContextService } from '@univerjs/presets'
import { map, Observable } from 'rxjs'
import { getUiSettings, onUiSettings, setUiSettings } from '../app/ui-settings'
import { loadAllArt } from '../icons'
import { type Entry, ribbonNodes } from '../xl/nodes'
import { RIBBON_DROPS, RIBBON_GROUP_MOVES, RIBBON_MOVES, TICK_BOXES, type RibbonMove } from './ribbon-layout'

const COMMA_STYLE = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'

type Node = Record<string, unknown>
type Item = Record<string, unknown>
type Factory = (accessor: unknown) => Item

const START = 'ribbon.start'
const INSERT = 'ribbon.insert'
const LAYOUT = 'ribbon.pageLayout'
const DATA = 'ribbon.data'
const VIEW = 'ribbon.view'
const AUTOMATE = 'ribbon.automate'
const COLLABORATE = 'ribbon.collaborate'
const SPREADS = 'ribbon.spreads'

/** A tick box's drawing: the box with or without its tick (src/icons). */
export const tickIcon = (on$: Observable<boolean>): Observable<string> => on$.pipe(map((on) => (on ? 'xl-tick-on-icon' : 'xl-tick-off-icon')))

const isNode = (value: unknown): value is Node => !!value && typeof value === 'object'

/** The node stored under `key`, anywhere below `tree`. */
function find(tree: Node, key: string): Node | null {
  for (const [k, value] of Object.entries(tree)) {
    if (!isNode(value)) continue
    if (k === key) return value
    const hit = find(value, key)
    if (hit) return hit
  }
  return null
}

/** Excel's alignment values (Univer's HorizontalAlign and VerticalAlign: 1, 2, 3). */
const ALIGN: ReadonlyArray<[key: string, command: string, value: number, icon: string, title: string]> = [
  ['top', 'sheet.command.set-vertical-text-align', 1, 'AlignTopIcon', 'Top Align'],
  ['middle', 'sheet.command.set-vertical-text-align', 2, 'VerticalCenterIcon', 'Middle Align'],
  ['bottom', 'sheet.command.set-vertical-text-align', 3, 'AlignBottomIcon', 'Bottom Align'],
  ['left', 'sheet.command.set-horizontal-text-align', 1, 'LeftJustifyingIcon', 'Align Left'],
  ['center', 'sheet.command.set-horizontal-text-align', 2, 'HorizontallyIcon', 'Center'],
  ['right', 'sheet.command.set-horizontal-text-align', 3, 'RightJustifyingIcon', 'Align Right'],
]

const FN = 'formula-ui.operation.insert-function'
const AUTOSUM: Entry[] = [
  ['sum', 'Sum', FN, { value: 'SUM' }],
  ['average', 'Average', FN, { value: 'AVERAGE' }],
  ['count', 'Count Numbers', FN, { value: 'COUNT' }],
  ['max', 'Max', FN, { value: 'MAX' }],
  ['min', 'Min', FN, { value: 'MIN' }],
  ['more', 'More Functions…', 'formula-ui.operation.more-functions'],
]

export function installRibbonArrangement({ univer, univerAPI }: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = univer.__getInjector()
  const menus = injector.get(IMenuManagerService)
  const commands = injector.get(ICommandService)
  const contexts = injector.get(IContextService)
  const disposables: IDisposable[] = []

  // ------------------------------------------------------------------ the few commands of its own

  const sheet = () => univerAPI.getActiveWorkbook()?.getActiveSheet() ?? null
  const own: Record<string, () => void> = {
    // Comma style: Excel's accounting format without a symbol ((3.00) for -3, a dash for 0).
    'xl.comma': () => {
      const fSheet = sheet()
      for (const range of fSheet?.getSelection()?.getActiveRangeList() ?? []) range.setNumberFormat(COMMA_STYLE)
    },
    'xl.zoom-100': () => {
      const workbook = univerAPI.getActiveWorkbook()
      const fSheet = sheet()
      if (workbook && fSheet) void commands.executeCommand('sheet.command.set-zoom-ratio', { unitId: workbook.getId(), subUnitId: fSheet.getSheetId(), zoomRatio: 1 })
    },
    'xl.formula-bar': () => setUiSettings({ formulaBar: !getUiSettings().formulaBar }),
    // Excel asks which hidden sheet; here the first one comes back, and the message says how many are left.
    'xl.unhide-sheet': () => {
      const hidden = univerAPI.getActiveWorkbook()?.getSheets().filter((s) => s.isSheetHidden()) ?? []
      if (hidden[0]) hidden[0].showSheet()
      const rest = hidden.length - 1
      univerAPI.showMessage({ content: hidden[0] ? `${hidden[0].getSheetName()} is shown again${rest > 0 ? `; ${rest} more hidden sheet${rest === 1 ? '' : 's'}` : ''}.` : 'No sheet is hidden.', type: 'info' as never, duration: 3000 })
    },
  }
  // What Univer's commands are told when they come from a menu here: the sheet in view, and for
  // rows and columns those of the selected cells (its own menus pass whole selected rows only).
  const target = () => ({ unitId: univerAPI.getActiveWorkbook()?.getId(), subUnitId: sheet()?.getSheetId() })
  const selected = () => (sheet()?.getSelection()?.getActiveRangeList() ?? []).map((range) => range.getRange())
  const rowCount = () => ({ ...target(), value: ((r) => (r ? r.endRow - r.startRow + 1 : 1))(selected()[0]) })
  const columnCount = () => ({ ...target(), value: ((r) => (r ? r.endColumn - r.startColumn + 1 : 1))(selected()[0]) })
  const rows = () => ({ ...target(), ranges: selected().map((r) => ({ startRow: r.startRow, endRow: r.endRow, startColumn: 0, endColumn: (sheet()?.getMaxColumns() ?? 1) - 1, rangeType: 1 })) })
  const columns = () => ({ ...target(), ranges: selected().map((r) => ({ startRow: 0, endRow: (sheet()?.getMaxRows() ?? 1) - 1, startColumn: r.startColumn, endColumn: r.endColumn, rangeType: 2 })) })
  for (const [id, run] of Object.entries(own)) disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => (run(), true) }))

  // ------------------------------------------------------------------ menu nodes

  const root = (): Node | null => {
    const ribbon = (menus as unknown as { _menu?: Node })._menu?.ribbon
    return isNode(ribbon) ? ribbon : null
  }
  /** Nodes taken out of the tree, by key (the align selectors still give the align buttons their state). */
  const taken = new Map<string, Node>()
  /** What the menu item registered under `key` is made of, wherever it is now. */
  const original = (key: string, accessor: unknown): Item => {
    const tree = root()
    const node = taken.get(key) ?? (tree ? find(tree, key) : null)
    return typeof node?.menuItemFactory === 'function' ? (node.menuItemFactory as Factory)(accessor) : {}
  }

  const { button, menu } = ribbonNodes({ commands, contexts, disposables, target })
  /** A second button for the item registered as `of`, with that item's state. */
  const alias = (id: string, of: string, order: number, look: Item) => ({
    [id]: {
      order,
      menuItemFactory: (accessor: unknown) => {
        const base = original(of, accessor)
        return { type: MenuItemType.BUTTON, ...base, id, commandId: (base.commandId as string | undefined) ?? of, ...look }
      },
    },
  })
  const alignButtons = Object.assign({}, ...ALIGN.map(([key, command, value, icon, title], i) => ({
    [`xl.align.${key}`]: {
      order: -10 + i,
      menuItemFactory: (accessor: unknown) => {
        const base = original(command, accessor)
        const value$ = base.value$ as Observable<unknown> | undefined
        return {
          id: `xl.align.${key}`, commandId: command, params: { value }, type: MenuItemType.BUTTON, icon, title, tooltip: title,
          ...(base.hidden$ ? { hidden$: base.hidden$ } : {}),
          ...(base.disabled$ ? { disabled$: base.disabled$ } : {}),
          ...(value$ ? { activated$: value$.pipe(map((current) => current === value)) } : {}),
        }
      },
    },
  })))
  const formulaBar$ = new Observable<boolean>((subscriber) => {
    subscriber.next(getUiSettings().formulaBar)
    return onUiSettings((settings) => subscriber.next(settings.formulaBar))
  })

  // The app's own tabs, after Excel's seven and Finance: what Excel's tabs have no place for.
  // (A new tab is merged under the ribbon's root; the rest below merges into tabs that exist.)
  menus.mergeMenu({
    ribbon: {
      [AUTOMATE]: {
        order: 4.6,
        title: 'Automate',
        'ribbon.automate.queries': { order: 0, title: 'Queries' },
        'ribbon.data.model': { order: 1, title: 'Data Model' },
        'ribbon.automate.types': { order: 3, title: 'Data Types' },
        'ribbon.automate.tools': { order: 4, title: 'Data Tools' },
      },
      [COLLABORATE]: {
        order: 4.7,
        title: 'Collaborate',
        'ribbon.collaborate.protect': { order: 1, title: 'Protect' },
      },
      [SPREADS]: {
        order: 4.8,
        title: 'Spreads',
        'ribbon.spreads.edit': { order: 0, title: 'Edit' },
        'ribbon.spreads.assistant': { order: 1, title: 'Assistant' },
        'ribbon.spreads.audit': { order: 3, title: 'Formula Tools' },
        'ribbon.view.appearance': { order: 6, title: 'Appearance' },
      },
    },
  })

  menus.mergeMenu({
    [START]: {
      'ribbon.start.history': button('xl.cut', 'Cut', 'CutIcon', 'Cut the selection (Ctrl/Cmd+X)', 'univer.command.cut', 1.2),
      'ribbon.start.layout': alignButtons,
      'ribbon.start.number': button('xl.comma', 'Comma Style', 'xl-comma-icon', 'Thousands separator, two decimals, negatives in brackets', 'xl.comma', 20),
      'ribbon.start.styles': alias('xl.format-as-table', 'sheet.operation.open-table-selector', -1, { title: 'Format as Table', tooltip: 'Turn the selected cells into a table', icon: 'xl-format-table-icon' }),
      'ribbon.start.cells': {
        order: 91,
        title: 'Cells',
        ...menu('xl.cells.insert', 'Insert', 'xl-insert-cells-icon', 'Insert cells, rows, columns or a sheet', 0, [
          ['right', 'Insert Cells, Shift Right', 'sheet.command.insert-range-move-right-confirm'],
          ['down', 'Insert Cells, Shift Down', 'sheet.command.insert-range-move-down-confirm'],
          ['rows', 'Insert Sheet Rows', 'sheet.command.insert-row-before', rowCount],
          ['columns', 'Insert Sheet Columns', 'sheet.command.insert-col-before', columnCount],
          ['sheet', 'Insert Sheet', 'sheet.command.insert-sheet'],
        ]),
        ...menu('xl.cells.delete', 'Delete', 'xl-delete-cells-icon', 'Delete cells, rows, columns or the sheet', 1, [
          ['left', 'Delete Cells, Shift Left', 'sheet.command.delete-range-move-left-confirm'],
          ['up', 'Delete Cells, Shift Up', 'sheet.command.delete-range-move-up-confirm'],
          ['rows', 'Delete Sheet Rows', 'sheet.command.remove-row-confirm'],
          ['columns', 'Delete Sheet Columns', 'sheet.command.remove-col-confirm'],
          ['sheet', 'Delete Sheet', 'sheet.command.remove-sheet-confirm'],
        ]),
        ...menu('xl.cells.format', 'Format', 'xl-format-cells-icon', 'Row height, column width, hiding, and the sheet: rename, protect, lock cells', 2, [
          ['row-height-ask', 'Row Height…', 'xl.row-height'],
          ['row-height', 'AutoFit Row Height', 'sheet.command.set-row-is-auto-height'],
          ['column-width-ask', 'Column Width…', 'xl.column-width'],
          ['column-width', 'AutoFit Column Width', 'sheet.command.set-col-auto-width'],
          ['hide-rows', 'Hide Rows', 'sheet.command.set-rows-hidden', rows],
          ['hide-columns', 'Hide Columns', 'sheet.command.set-col-hidden', columns],
          ['hide-sheet', 'Hide Sheet', 'sheet.command.set-worksheet-hidden'],
          ['unhide-rows', 'Unhide Rows', 'sheet.command.set-specific-rows-visible', rows],
          ['unhide-columns', 'Unhide Columns', 'sheet.command.set-col-visible-on-cols', columns],
          ['unhide-sheet', 'Unhide Sheet', 'xl.unhide-sheet'],
          ['rename', 'Rename Sheet…', 'xl.rename-sheet'],
          ['move-copy', 'Move or Copy Sheet…', 'xl.move-copy-sheet'],
          ['tab-colour', 'Tab Colour…', 'xl.tab-colour'],
          ['protect', 'Protect Sheet', 'workbook.protect-sheet'],
          ['lock', 'Lock Cell', 'workbook.lock-cell'],
        ]),
      },
      'ribbon.start.editing': {
        order: 92,
        title: 'Editing',
        ...menu('xl.autosum', 'AutoSum', 'xl-autosum-icon', 'Add up the cells above or beside, or use another function', 0, AUTOSUM),
        ...menu('xl.fill', 'Fill', 'xl-fill-icon', 'Copy the first cell of the selection into the rest, or continue a series', 1, [
          ['down', 'Down', 'sheet.command.copy-down'],
          ['right', 'Right', 'sheet.command.copy-right'],
          ['up', 'Up', 'xl.fill-up'],
          ['left', 'Left', 'xl.fill-left'],
          ['series', 'Series…', 'xl.fill-series'],
          ['flash', 'Flash Fill', 'sheet-tools.flash-fill'],
        ]),
        ...menu('xl.clear', 'Clear', 'xl-clear-icon', 'Clear everything, or only the formats, contents, comments or hyperlinks', 2, [
          ['all', 'Clear All', 'sheet.command.clear-selection-all'],
          ['formats', 'Clear Formats', 'sheet.command.clear-selection-format'],
          ['contents', 'Clear Contents', 'sheet.command.clear-selection-content'],
          ['comments', 'Clear Comments and Notes', 'xl.clear-comments'],
          ['hyperlinks', 'Clear Hyperlinks', 'xl.clear-hyperlinks'],
        ]),
        ...menu('xl.sort-filter', 'Sort & Filter', 'xl-sort-filter-icon', 'Sort the selection, or filter it', 3, [
          ['asc', 'Sort A to Z', 'sheet.command.sort-range-asc'],
          ['desc', 'Sort Z to A', 'sheet.command.sort-range-desc'],
          ['custom', 'Custom Sort', 'sheet.command.sort-range-custom'],
          ['filter', 'Filter', 'sheet.command.smart-toggle-filter'],
          ['clear', 'Clear', 'sheet.command.clear-filter-criteria'],
          ['reapply', 'Reapply', 'sheet.command.re-calc-filter'],
        ]),
        ...menu('xl.find-select', 'Find & Select', 'xl-find-select-icon', 'Find and replace, go to a cell, or select cells of one kind', 4, [
          ['find', 'Find…', 'ui.operation.open-find-dialog'],
          ['replace', 'Replace…', 'ui.operation.open-replace-dialog'],
          ['go-to', 'Go To…', 'workbook.go-to'],
          ['special', 'Go To Special…', 'sheet-audit.go-to-special'],
          ...(['Formulas', 'Constants', 'Conditional Formatting', 'Data Validation'] as const).map((label, i): Entry =>
            [`pick${i}`, label, 'sheet-audit.select-special', { kind: ['formulas', 'constants', 'conditionalFormats', 'dataValidation'][i] }]),
        ]),
      },
      'ribbon.start.addins': {
        order: 93,
        title: 'Add-ins',
        ...menu('xl.addins', 'Add-ins', 'plugins-manager-icon', 'Plugins: browse the directory, or manage the installed ones', 0, [
          ['browse', 'Browse Plugins…', 'plugins.browse'],
          ['manage', 'Manage Plugins…', 'plugins.open-manager'],
        ]),
      },
    },
    [INSERT]: {
      'ribbon.insert.charts': button('xl.recommended-charts', 'Recommended Charts', 'xl-recommended-charts-icon', 'Insert the chart that suits the selected cells', 'sheet-chart.ribbon.recommended', 10),
      'ribbon.insert.sparklines': { order: 0.75, title: 'Sparklines' },
      'ribbon.insert.comments': { order: 0.9, title: 'Comments' },
    },
    [LAYOUT]: {
      'ribbon.pageLayout.options': { title: 'Gridlines', ...alias('xl.gridlines-view', 'sheet.command.toggle-gridlines', -1, { title: 'View Gridlines', tooltip: 'Show or hide the gridlines on screen' }) },
      'ribbon.pageLayout.headings': { order: 3.5, title: 'Headings' },
    },
    'ribbon.formulas': {
      'ribbon.formulas.basic': {
        ...button('xl.insert-function', 'Insert Function', 'xl-insert-function-icon', 'Search every function and build the formula step by step', 'formula-ui.operation.more-functions', -2),
        ...menu('xl.fx.autosum', 'AutoSum', 'xl-autosum-icon', 'Add up the cells above or beside, or use another function', -1, AUTOSUM),
      },
    },
    [DATA]: {
      'ribbon.data.organization': {
        ...button('xl.sort-asc', 'Sort A to Z', 'AscendingIcon', 'Sort the selection, smallest first', 'sheet.command.sort-range-asc', -2),
        ...button('xl.sort-desc', 'Sort Z to A', 'DescendingIcon', 'Sort the selection, largest first', 'sheet.command.sort-range-desc', -1),
        ...alias('xl.filter-clear', 'sheet.command.clear-filter-criteria', 40, { title: 'Clear', tooltip: 'Clear the filter: show every row again', icon: 'xl-filter-clear-icon' }),
        ...alias('xl.filter-reapply', 'sheet.command.re-calc-filter', 41, { title: 'Reapply', tooltip: 'Filter again, after the data changed', icon: 'xl-filter-reapply-icon' }),
      },
    },
    'ribbon.developer': { 'ribbon.developer.data': { order: 0.5, title: 'Data Sheets' } },
    [VIEW]: {
      'ribbon.view.Visibility': button('xl.formula-bar', 'Formula Bar', 'xl-tick-on-icon', 'Show or hide the formula bar', 'xl.formula-bar', 5, { activated$: formulaBar$, icon: tickIcon(formulaBar$) }),
      'ribbon.view.zoom': {
        order: 1.5,
        title: 'Zoom',
        ...button('xl.zoom-100', 'Zoom to 100%', 'xl-zoom-100-icon', 'Show the sheet at its normal size', 'xl.zoom-100', 1),
      },
      'ribbon.view.display': {
        ...button('xl.freeze-top-row', 'Freeze Top Row', 'FreezeRowIcon', 'Keep the first row in view while scrolling', 'sheet.command.set-first-row-frozen', 10),
        ...button('xl.freeze-first-column', 'Freeze First Column', 'FreezeColumnIcon', 'Keep the first column in view while scrolling', 'sheet.command.set-first-column-frozen', 11),
      },
      // The Developer tab's script commands, where Excel users look for macros.
      'ribbon.view.macros': {
        order: 2.5,
        title: 'Macros',
        ...alias('xl.macros.view', 'scripts.open-editor', 0, { title: 'View Macros', tooltip: 'Scripts and recorded macros of this workbook' }),
        ...alias('xl.macros.record', 'scripts.record-macro', 1, {}),
        ...alias('xl.macros.relative', 'scripts.toggle-relative-references', 2, {}),
      },
    },
  })

  // ------------------------------------------------------------------ moves and drops

  const redraw = () => (menus.menuChanged$ as unknown as { next(): void }).next()
  const pending = new Set<RibbonMove | readonly [string, string]>([...RIBBON_MOVES, ...RIBBON_DROPS])
  /** Tick boxes not yet given their box drawing (the button's own code may register late). */
  const pendingTicks = new Set<string>(TICK_BOXES)
  // Univer gives Filter a ▾ with nothing in it: it is a plain on/off button.
  const pendingPlain = new Set<string>(['sheet.command.smart-toggle-filter'])
  let busy = false
  const arrange = () => {
    if (busy) return
    busy = true
    try {
      let changed = false
      for (const op of [...pending]) {
        const [key, from, tab, group, order] = op as RibbonMove
        const tree = root()
        const source = tree && find(tree, from)
        const node = source?.[key]
        if (!source || !isNode(node)) continue
        delete source[key]
        taken.set(key, node)
        pending.delete(op)
        changed = true
        if (tab) menus.mergeMenu({ [tab]: { [group]: { [key]: { ...node, order } } } })
      }
      // Whole groups that go to one of the app's own tabs (the buttons a feature adds to the
      // group later are caught too: the group is taken again whenever it reappears on its old tab).
      for (const [group, from, tab, order] of RIBBON_GROUP_MOVES) {
        const source = root()?.[from]
        const node = isNode(source) ? source[group] : null
        if (!isNode(source) || !isNode(node)) continue
        delete source[group]
        changed = true
        menus.mergeMenu({ [tab]: { [group]: { ...node, order } } })
      }
      for (const id of [...pendingPlain]) {
        const tree = root()
        const node = tree && find(tree, id)
        if (!node || typeof node.menuItemFactory !== 'function') continue
        pendingPlain.delete(id)
        const factory = node.menuItemFactory as Factory
        node.menuItemFactory = (accessor: unknown) => ({ ...factory(accessor), type: MenuItemType.BUTTON })
        changed = true
      }
      for (const id of [...pendingTicks]) {
        const tree = root()
        const node = tree && find(tree, id)
        if (!node || typeof node.menuItemFactory !== 'function') continue
        pendingTicks.delete(id)
        const factory = node.menuItemFactory as Factory
        node.menuItemFactory = (accessor: unknown) => {
          const base = factory(accessor)
          return base.activated$ && typeof base.icon === 'string' ? { ...base, icon: tickIcon(base.activated$ as Observable<boolean>) } : base
        }
        changed = true
      }
      if (changed) redraw()
    } finally {
      busy = false
    }
  }
  arrange()
  const subscription = menus.menuChanged$.subscribe(arrange)
  disposables.push({ dispose: () => subscription.unsubscribe() })

  // The new buttons' drawings are in the icon kit's lazy chunk: draw the ribbon again when it arrives.
  void loadAllArt().then(redraw).catch(() => undefined)

  return () => disposables.forEach((d) => d.dispose())
}
