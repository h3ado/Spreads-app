import { IconManager, IMenuManagerService, IShortcutService, KeyCode, MenuItemType, MetaKeys, whenSheetEditorFocused } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { BehaviorSubject } from 'rxjs'
import { AuditStore } from './store'

type Runtime = typeof import('./runtime')
type Controller = import('./runtime').AuditController

/** View state the ribbon shows as pressed buttons and ticks. Owned here so the menu works before the tools load. */
export interface AuditFlags {
  showFormulas: BehaviorSubject<boolean>
  watchWindow: BehaviorSubject<boolean>
  manual: BehaviorSubject<boolean>
  /** Defined names of the active workbook, for the Use in Formula list. */
  names: BehaviorSubject<Array<{ label: string; value: string }>>
}

/** Menu icons: 16-unit line drawings in the current text colour. */
const ICONS: Record<string, string[]> = {
  'sheet-audit-icon-precedents': ['M2.5 2.5h4v3h-4zM2.5 10.5h4v3h-4z', 'M6.5 4h3l3 3.5M6.5 12h3l3-3.5', 'M11 6.2l1.6 1.4-2 .5'],
  'sheet-audit-icon-dependents': ['M9.5 2.5h4v3h-4zM9.5 10.5h4v3h-4z', 'M3.5 8h3l3-3.5M6.5 8l3 3.5', 'M8 3.6l1.6 .9-1.9 .8'],
  'sheet-audit-icon-remove': ['M2.5 12.5l7-7M8 4.5l1.8.2.2 1.8', 'M10 10l4 4M14 10l-4 4'],
  'sheet-audit-icon-show': ['M2 3h12v10H2z', 'M4.5 9.5c.6-3 1.6-3 2.2 0M4.8 8.4h1.6M8.5 7h2.5M8.5 9.5h2.5'],
  'sheet-audit-icon-errors': ['M8 2l6.5 11.5h-13z', 'M8 6.5v3.2M8 11.4v.2'],
  'sheet-audit-icon-evaluate': ['M2 3h12v10H2z', 'M4.5 6.2l2 1.8-2 1.8M8.5 10h3'],
  'sheet-audit-icon-watch': ['M1.5 8s2.4-4 6.5-4 6.5 4 6.5 4-2.4 4-6.5 4-6.5-4-6.5-4z', 'M8 6.2a1.8 1.8 0 1 0 0 3.6 1.8 1.8 0 0 0 0-3.6z'],
  'sheet-audit-icon-names': ['M2 3.5h7.5l4.5 4.5-4.5 4.5H2z', 'M4.5 8h4'],
  'sheet-audit-icon-create-names': ['M2 2.5h12v11H2z', 'M2 6h12M6 2.5v11', 'M9 9.8h3M10.5 8.3v3'],
  'sheet-audit-icon-apply-names': ['M2 3.5h7.5l4.5 4.5-4.5 4.5H2z', 'M4.2 8.2l1.6 1.6 3-3.4'],
  'sheet-audit-icon-use-name': ['M2 3.5h7.5l4.5 4.5-4.5 4.5H2z', 'M4.5 10l1.6-4 1.6 4M5 8.8h2.2'],
  'sheet-audit-icon-calc': ['M3 1.5h10v13H3z', 'M5 4h6v2H5z', 'M5.5 8.5h.01M8 8.5h.01M10.5 8.5h.01M5.5 11.5h.01M8 11.5h.01M10.5 11.5h.01'],
  'sheet-audit-icon-calc-now': ['M3 1.5h10v13H3z', 'M5 4h6v2H5z', 'M6 8.5l4 2-4 2z'],
  'sheet-audit-icon-calc-sheet': ['M2 2.5h12v11H2z', 'M2 6h12', 'M6.5 8l3.5 1.8-3.5 1.8z'],
  'sheet-audit-icon-goto': ['M2 2.5h5v4H2zM9 9.5h5v4H9z', 'M7 4.5h3.5v5M9 8l1.5 1.5L12 8'],
}

function icon(paths: string[]) {
  return () => createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true, fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round' },
    ...paths.map((d, i) => createElement('path', { key: i, d })),
  )
}

type Action = (controller: Controller, params?: unknown) => unknown

interface Entry {
  id: string
  title: string
  tooltip?: string
  icon?: string
  run: Action
  activated?: BehaviorSubject<boolean>
}

/** Key codes Univer's `KeyCode` enum has no name for. */
const KEY_BRACKET_LEFT = 219
const KEY_BRACKET_RIGHT = 221
const KEY_BACK_QUOTE = 192

/**
 * Formula auditing: trace precedents and dependents, Evaluate Formula, Watch Window,
 * error checking, Show Formulas, Name Manager, calculation options and Go To Special.
 * Called once on the UI thread after the grid starts. Workbooks are replaced when the
 * user opens a file or starts a new one, so anything installed here must follow the
 * active workbook rather than capture it.
 *
 * Installed eagerly: the menus, the shortcuts and the saved state (watch list, ignored
 * errors, options: the resource must be registered before a workbook loads). The tools
 * themselves are a separate chunk, loaded on first use, or shortly after start-up so the
 * error indicators, a saved watch list and manual calculation mode take effect without one.
 *
 * @returns a function that removes everything this installed.
 */
export function installAudit(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = new AuditStore(injector)
  const flags: AuditFlags = {
    showFormulas: new BehaviorSubject(false),
    watchWindow: new BehaviorSubject(false),
    manual: new BehaviorSubject(false),
    names: new BehaviorSubject<Array<{ label: string; value: string }>>([]),
  }
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Runtime> | null = null

  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      // The grid may have been torn down while the chunk was downloading.
      if (!disposed) controller = runtime.startAudit(engine, store, flags)
      return runtime
    })
    return loading.then(() => controller)
  }

  // Manual mode must hold calculation back from the first edit, and the indicators should appear
  // without the user opening a tool; neither is worth delaying the first paint for.
  const idle = window.setTimeout(() => void load(), 1200)
  disposables.push(
    { dispose: () => clearTimeout(idle) },
    { dispose: store.subscribe((event) => {
      if (event.type === 'loaded' && store.has(event.unitId)) void load()
      const unitId = engine.univerAPI.getActiveWorkbook()?.getId()
      if (unitId) flags.manual.next(store.get(unitId).calculation === 'manual')
    }) },
  )

  const icons = injector.get(IconManager)
  for (const [key, paths] of Object.entries(ICONS)) disposables.push(icons.register(key, icon(paths)))

  const commands = injector.get(ICommandService)
  const register = (entry: Entry) => {
    disposables.push(commands.registerCommand({
      id: entry.id,
      type: CommandType.COMMAND,
      handler: (_accessor, params?: unknown) => {
        void load().then((loaded) => loaded && loaded.guard(async () => entry.run(loaded, params)))
        return true
      },
    }))
    return entry
  }
  const button = (entry: Entry, order: number) => ({
    [entry.id]: {
      order,
      menuItemFactory: () => ({
        id: entry.id, type: MenuItemType.BUTTON, title: entry.title, tooltip: entry.tooltip ?? entry.title, icon: entry.icon,
        ...(entry.activated ? { activated$: entry.activated.asObservable() } : {}),
      }),
    },
  })
  /** A dropdown whose entries are commands named after their menu ids. */
  const dropdown = (id: string, title: string, iconKey: string, tooltip: string, order: number, entries: Entry[]) => ({
    [id]: {
      order,
      menuItemFactory: () => ({ id, type: MenuItemType.SUBITEMS, icon: iconKey, title, tooltip }),
      ...Object.assign({}, ...entries.map((entry, i) => ({
        [entry.id]: {
          order: i,
          menuItemFactory: () => ({
            id: entry.id, type: MenuItemType.BUTTON, title: entry.title,
            ...(entry.activated ? { activated$: entry.activated.asObservable() } : {}),
          }),
        },
      }))),
    },
  })

  const P = 'sheet-audit'
  const precedents = register({ id: `${P}.trace-precedents`, title: 'Trace Precedents', icon: 'sheet-audit-icon-precedents', tooltip: 'Show arrows from the cells this formula reads (press again for the next level)', run: (c) => c.trace.trace('precedents') })
  const dependents = register({ id: `${P}.trace-dependents`, title: 'Trace Dependents', icon: 'sheet-audit-icon-dependents', tooltip: 'Show arrows to the formulas that read this cell (press again for the next level)', run: (c) => c.trace.trace('dependents') })
  const removeArrows = [
    register({ id: `${P}.remove-arrows`, title: 'Remove Arrows', run: (c) => c.trace.remove() }),
    register({ id: `${P}.remove-precedent-arrows`, title: 'Remove Precedent Arrows', run: (c) => c.trace.remove('precedents') }),
    register({ id: `${P}.remove-dependent-arrows`, title: 'Remove Dependent Arrows', run: (c) => c.trace.remove('dependents') }),
  ]
  const showFormulas = register({ id: `${P}.show-formulas`, title: 'Show Formulas', icon: 'sheet-audit-icon-show', tooltip: 'Show formulas instead of their results (Ctrl+`)', run: (c) => c.showFormulas.toggle(), activated: flags.showFormulas })
  const errorChecking = [
    register({ id: `${P}.error-checking`, title: 'Error Checking…', run: (c) => c.errors.open() }),
    register({ id: `${P}.trace-error`, title: 'Trace Error', run: (c) => c.trace.traceError() }),
    register({ id: `${P}.circular-references`, title: 'Circular References…', run: (c) => c.calc.openCircular() }),
    register({ id: `${P}.error-options`, title: 'Error Checking Options…', run: (c) => c.errors.openOptions() }),
  ]
  const evaluate = register({ id: `${P}.evaluate-formula`, title: 'Evaluate Formula', icon: 'sheet-audit-icon-evaluate', tooltip: 'Step through the calculation of the formula in the active cell', run: (c) => c.evaluate.open() })
  const watch = register({ id: `${P}.watch-window`, title: 'Watch Window', icon: 'sheet-audit-icon-watch', tooltip: 'Keep an eye on cells while working elsewhere', run: (c) => c.watch.toggle(), activated: flags.watchWindow })
  const nameManager = register({ id: `${P}.name-manager`, title: 'Name Manager', icon: 'sheet-audit-icon-names', tooltip: 'Create, edit and delete names (Ctrl+F3)', run: (c) => c.names.openManager() })
  const createNames = register({ id: `${P}.create-names`, title: 'Create from Selection', icon: 'sheet-audit-icon-create-names', tooltip: 'Name the selected cells after the labels in their first or last row or column', run: (c) => c.names.openCreate() })
  const defineName = register({ id: `${P}.define-name`, title: 'Define Name', icon: 'sheet-audit-icon-define-name', tooltip: 'Name the selected cells', run: (c) => c.names.openEdit() })
  const applyNames = register({ id: `${P}.apply-names`, title: 'Apply Names…', run: (c) => c.names.openApply() })
  const useName = register({ id: `${P}.use-in-formula`, title: 'Use in Formula', icon: 'sheet-audit-icon-use-name', tooltip: 'Insert a name into the formula being typed', run: (c, params) => c.names.useInFormula((params as { value?: string } | undefined)?.value) })
  const calcOptions = [
    register({ id: `${P}.calc-automatic`, title: 'Automatic', run: (c) => c.calc.setMode('auto') }),
    register({ id: `${P}.calc-manual`, title: 'Manual', run: (c) => c.calc.setMode('manual'), activated: flags.manual }),
    register({ id: `${P}.calc-iterative`, title: 'Iterative Calculation…', run: (c) => c.calc.openOptions() }),
  ]
  const calcNow = register({ id: `${P}.calculate-now`, title: 'Calculate Now', icon: 'sheet-audit-icon-calc-now', tooltip: 'Calculate the whole workbook (F9)', run: (c) => c.calc.calculateNow() })
  const calcSheet = register({ id: `${P}.calculate-sheet`, title: 'Calculate Sheet', icon: 'sheet-audit-icon-calc-sheet', tooltip: 'Calculate the active sheet (Shift+F9)', run: (c) => c.calc.calculateSheet() })
  const goToSpecial = register({ id: `${P}.go-to-special`, title: 'Go To Special', icon: 'sheet-audit-icon-goto', tooltip: 'Select formulas, constants, blanks, precedents, differences…', run: (c) => c.goToSpecial.open() })
  // Home › Find & Select's quick picks: Go To Special without the dialog (`{ kind }`, e.g. formulas, constants).
  register({ id: `${P}.select-special`, title: 'Select special cells', run: (c, params) => c.goToSpecial.go({ kind: (params as { kind?: string } | undefined)?.kind ?? 'formulas' } as never) })
  // Shortcut-only commands.
  const select = {
    precedents: register({ id: `${P}.select-precedents`, title: 'Select direct precedents', run: (c) => c.trace.select('precedents', false) }),
    dependents: register({ id: `${P}.select-dependents`, title: 'Select direct dependents', run: (c) => c.trace.select('dependents', false) }),
    allPrecedents: register({ id: `${P}.select-all-precedents`, title: 'Select all precedents', run: (c) => c.trace.select('precedents', true) }),
    allDependents: register({ id: `${P}.select-all-dependents`, title: 'Select all dependents', run: (c) => c.trace.select('dependents', true) }),
  }

  // Univer's function-library dropdowns fill the ribbon on their own (about 1500 px), and whatever
  // comes after them lands in the overflow menu at any normal window width. These three groups go
  // before the library, in Excel's order (Defined Names, Formula Auditing, Calculation), so that
  // they are in view; the library keeps the rest of the row and overflows as it already did.
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    'ribbon.formulas': {
      'ribbon.formulas.names': {
        order: -3,
        ...button(nameManager, 0),
        ...button(createNames, 1),
        ...button(defineName, 0.5),
        [useName.id]: {
          order: 2,
          menuItemFactory: () => ({
            id: useName.id, type: MenuItemType.SELECTOR, icon: useName.icon, title: useName.title, tooltip: useName.tooltip,
            selections: flags.names.asObservable(),
          }),
        },
        ...button({ ...applyNames, icon: 'sheet-audit-icon-apply-names', title: 'Apply Names', tooltip: 'Replace references in the selected formulas with the names that refer to the same cells' }, 3),
      },
      'ribbon.formulas.auditing': {
        order: -2,
        ...button(precedents, 0),
        ...button(dependents, 1),
        ...dropdown(`${P}.menu.remove-arrows`, 'Remove Arrows', 'sheet-audit-icon-remove', 'Remove tracer arrows', 2, removeArrows),
        ...button(showFormulas, 3),
        ...dropdown(`${P}.menu.error-checking`, 'Error Checking', 'sheet-audit-icon-errors', 'Check the sheet for common formula problems', 4, errorChecking),
        ...button(evaluate, 5),
        ...button(watch, 6),
        ...button(goToSpecial, 7),
      },
      'ribbon.formulas.calculation': {
        order: -1,
        ...dropdown(`${P}.menu.calculation`, 'Calculation Options', 'sheet-audit-icon-calc', 'Choose when formulas calculate', 0, calcOptions),
        ...button(calcNow, 1),
        ...button(calcSheet, 2),
      },
    },
  })
  // The tools people reach for from a cell, in its context menu.
  const addWatch = register({ id: `${P}.add-watch`, title: 'Add Watch', run: (c) => { c.watch.add(); c.watch.open() } })
  menus.mergeMenu({
    'contextMenu.mainArea': {
      'contextMenu.data': {
        ...button({ ...precedents, icon: undefined }, 40),
        ...button({ ...dependents, icon: undefined }, 41),
        ...button({ ...removeArrows[0], icon: undefined }, 42),
        ...button({ ...evaluate, icon: undefined, title: 'Evaluate Formula…' }, 43),
        ...button(addWatch, 44),
      },
    },
  })

  // Excel's keys. On a Mac these use the Control key, as Excel for Mac does: Command+[ and Command+`
  // belong to the browser (Back) and the system (next window).
  const shortcuts = injector.get(IShortcutService)
  const bind = (entry: Entry, key: number, shift = false, plain = false) => shortcuts.registerShortcut({
    id: entry.id,
    binding: key | (plain ? 0 : MetaKeys.CTRL_COMMAND) | (shift ? MetaKeys.SHIFT : 0),
    mac: key | (plain ? 0 : MetaKeys.MAC_CTRL) | (shift ? MetaKeys.SHIFT : 0),
    preconditions: whenSheetEditorFocused,
  })
  disposables.push(
    bind(select.precedents, KEY_BRACKET_LEFT),
    bind(select.dependents, KEY_BRACKET_RIGHT),
    bind(select.allPrecedents, KEY_BRACKET_LEFT, true),
    bind(select.allDependents, KEY_BRACKET_RIGHT, true),
    bind(showFormulas, KEY_BACK_QUOTE),
    bind(nameManager, KeyCode.F3),
    bind(calcNow, KeyCode.F9, false, true),
    bind(calcSheet, KeyCode.F9, true, true),
  )

  // Handle for automated tests and console use in development builds, next to `window.__sheet`:
  // every property is an async function that loads the tools and calls the entry of that name.
  if (import.meta.env.DEV) {
    (window as unknown as { __audit?: unknown }).__audit = new Proxy({}, {
      get: (_target, name: string) => async (...args: unknown[]) => {
        const loaded = await load()
        if (!loaded) throw new Error('The spreadsheet has been closed.')
        const member = (loaded.api as unknown as Record<string, unknown>)[name]
        if (typeof member !== 'function') throw new Error(`window.__audit has no "${name}". Try: ${Object.keys(loaded.api).join(', ')}`)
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
    Object.values(flags).forEach((flag) => flag.complete())
    if (import.meta.env.DEV) delete (window as unknown as { __audit?: unknown }).__audit
  }
}
