import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IConfigService } from '@univerjs/presets'
import { createElement } from 'react'
import { FINANCE_FORMATS, FORMAT_PRESETS } from './format'
import { attachMarketWorker, type MarketWorkerLink, setLocalMarketHost } from './market/functions'
import { MarketDataHost } from './market/host'
import { FinanceStore } from './store'
import { BUILD_CONSOLIDATION_COMMAND, BUILD_DEBT_COMMAND, BUILD_THREE_STATEMENT_COMMAND, SCHEDULE_COMMANDS, SCHEDULES_MENU_COMMAND, BUILD_WATERFALL_COMMAND, BUILDER_TEMPLATES, setModelBuilderLauncher, TEMPLATE_CATALOG, templateCommandId, BUILD_COMPS_COMMAND, BUILD_DCF_COMMAND, BUILD_LBO_COMMAND, BUILD_PORTFOLIO_COMMAND } from './templates/catalog'
import { installScenarios } from './scenarios'
import { installCircularityTools } from './circularity'
import { installVariance } from './variance'
import { installBudgets } from './budgets'
import { installRollingForecast } from './rolling'
import { installRecognise } from './recognise'
import { INTEGRITY_STATUS_COMMAND, IntegrityChip } from './integrity/chip'
import { IntegrityStatus, setIntegrityStatus } from './integrity/status'
import { IntegrityStore } from './integrity/store'
import { testHooks } from '../app/test-hooks'

type Controller = import('./runtime').FinanceController

/** Finance › Market Data…: the providers dialog. */
export const MARKET_DATA_COMMAND = 'finance.market-data'
/** Finance › Number Format › Presentation Style. */
export const PRESENTATION_STYLE_COMMAND = 'finance.presentation-style'
/** Data › Get Data › Company Financials (SEC)…: statements from SEC EDGAR (src/finance/edgar). */
export const EDGAR_IMPORT_COMMAND = 'finance.edgar-import'

/**
 * Finance: market data (STOCKHISTORY, STOCKQUOTE), the model check, templates,
 * finance number formats and colour by type, on a Finance ribbon tab.
 * Called once on the UI thread after the grid starts. Workbooks are replaced when the
 * user opens a file or starts a new one, so everything here follows the active
 * workbook rather than capture it.
 *
 * Eager: the store (its resource must be in place before a workbook loads), the
 * market-data host (formulas calculate without any tool being opened) and the ribbon.
 * The panel, the templates and the formatting commands are a separate chunk
 * (`runtime.tsx`), loaded on first use.
 *
 * @returns a function that removes everything this installed.
 */
export function installFinance(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = new FinanceStore(injector)
  const integrityStore = new IntegrityStore(injector)
  // The background integrity check behind the Check Model chip (the check itself loads on first run).
  const integrityStatus = new IntegrityStatus(engine, integrityStore)
  setIntegrityStatus(integrityStatus)
  disposables.push({ dispose: () => {
    integrityStatus.dispose()
    setIntegrityStatus(null)
    integrityStore.dispose()
  } })
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null

  // ---- market data: answers the formula worker, keeps answers with the workbook
  let recalcTimer = 0
  const recalculate = () => {
    clearTimeout(recalcTimer)
    // Answers arrive one by one; one recalculation shows a burst of them.
    recalcTimer = window.setTimeout(() => univerAPI.getFormula().executeCalculation(), 250)
  }
  disposables.push({ dispose: () => clearTimeout(recalcTimer) })
  const host = new MarketDataHost({
    store,
    onProblem: (message) => univerAPI.showMessage({ content: message, type: 'warning' as never, duration: 8000 }),
  })
  const worker = (injector.get(IConfigService).getConfig('rpc.main-thread.config') as { workerURL?: unknown } | undefined)?.workerURL
  const link: MarketWorkerLink = typeof Worker !== 'undefined' && worker instanceof Worker
    ? attachMarketWorker(worker, host, recalculate)
    : setLocalMarketHost(host, recalculate)
  host.connect(link)
  disposables.push({ dispose: () => host.dispose() })
  // A workbook opened from a file brings its saved market data: hand it to the worker before it asks.
  disposables.push({ dispose: store.subscribe((event) => {
    if (event.type === 'loaded') host.prime(event.unitId)
  }) })
  // Selecting a cell whose market data failed says why (a cell can only hold #N/A).
  let lastProblem = ''
  disposables.push(univerAPI.addEvent(univerAPI.Event.SelectionChanged, () => {
    const fWorkbook = univerAPI.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const cell = fSheet?.getSelection()?.getCurrentCell()
    if (!fWorkbook || !fSheet || !cell) return
    const problem = host.problemAt(fWorkbook.getId(), fSheet.getSheetId(), cell.actualRow, cell.actualColumn)
    const id = problem ? `${fSheet.getSheetId()}|${cell.actualRow}|${cell.actualColumn}|${problem}` : ''
    if (problem && id !== lastProblem) univerAPI.showMessage({ content: problem, type: 'warning' as never, duration: 6000 })
    lastProblem = id
  }))

  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      if (!disposed) controller = runtime.startFinance(engine, store, host, { status: integrityStatus, store: integrityStore })
      return controller
    })
    return loading
  }

  // ---- ribbon
  const icons = injector.get(IconManager)
  const icon = (key: string, draw: () => ReturnType<typeof createElement>) => disposables.push(icons.register(key, draw))
  const svg = (...children: ReturnType<typeof createElement>[]) =>
    createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
  const glyph = (text: string) => () => svg(createElement('text', { x: 8, y: 11.5, fontSize: text.length > 2 ? 7 : 11, textAnchor: 'middle', fill: 'currentColor', stroke: 'none', fontFamily: 'system-ui, sans-serif', fontWeight: 600 }, text))
  icon('finance-icon-refresh', () => svg(createElement('path', { d: 'M13 8a5 5 0 1 1-1.5-3.6M13 2.5v2.5h-2.5' }), createElement('path', { d: 'M5 10l2-2.5 1.5 1.5L11 6', strokeWidth: 1 })))
  icon('finance-icon-check', () => svg(createElement('path', { d: 'M2.5 2.5h11v11h-11z' }), createElement('path', { d: 'M5 8l2 2 4-4.5' })))
  icon('finance-icon-template', () => svg(createElement('path', { d: 'M3 1.5h7l3 3v10H3z' }), createElement('path', { d: 'M5 7h6M5 9.5h6M5 12h4' })))
  icon('finance-icon-colour', () => svg(
    createElement('path', { key: 'a', d: 'M3 12.5h3', stroke: '#0000FF', strokeWidth: 2.4 }),
    createElement('path', { key: 'b', d: 'M6.5 12.5h3', stroke: 'currentColor', strokeWidth: 2.4 }),
    createElement('path', { key: 'c', d: 'M10 12.5h3', stroke: '#008000', strokeWidth: 2.4 }),
    createElement('path', { key: 'd', d: 'M5 9.5l3-7 3 7M6.2 7h3.6' }),
  ))
  // The chip: an "icon" that draws the background check's counts.
  disposables.push(icons.register('finance-icon-integrity', () => createElement(IntegrityChip, { status: integrityStatus })))
  const formatGlyphs: Record<string, string> = { accounting: '$', 'accounting-plain': '#.0', thousands: 'K', millions: 'M', multiple: 'x', percent: '%', 'negative-parens': '(1)' }
  for (const format of FINANCE_FORMATS) icon(`finance-icon-format-${format.id}`, glyph(formatGlyphs[format.id] ?? '#'))

  const commands = injector.get(ICommandService)
  const register = (id: string, run: (c: Controller) => unknown) => {
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then((loaded) => loaded && loaded.guard(() => run(loaded)))
        return true
      },
    }))
    return id
  }
  const button = (id: string, order: number, title: string, tooltip: string, iconKey?: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, icon: iconKey }) },
  })

  const refreshAll = register('finance.refresh-market-data', (c) => c.refreshMarketData())
  const refreshSelection = register('finance.refresh-selected-market-data', (c) => c.refreshSelection())
  const modelCheck = register('finance.model-check', (c) => c.openModelCheck())
  const integrityChip = register(INTEGRITY_STATUS_COMMAND, (c) => c.openModelCheck())
  const colour = register('finance.colour-by-type', (c) => c.colourByType())
  const formats = FINANCE_FORMATS.map((format) => register(`finance.format.${format.id}`, (c) => c.applyFormat(format.id)))
  // More Formats: presentation presets (scaled K/M/B, parentheses, multiples, bps, signed %, ISO currency).
  const presets = FORMAT_PRESETS.map((format) => register(`finance.format.${format.id}`, (c) => c.applyFormat(format.id)))
  const presentation = register(PRESENTATION_STYLE_COMMAND, (c) => c.presentationStyle())
  icon('finance-icon-presets', glyph('K M'))
  icon('finance-icon-presentation', () => svg(
    createElement('path', { key: 'a', d: 'M2 2.5h12v11H2z' }),
    createElement('path', { key: 'b', d: 'M2.6 3.1h10.8v2.2H2.6z', fill: 'currentColor', stroke: 'none', opacity: 0.35 }),
    createElement('path', { key: 'c', d: 'M4 8h8M4 10.5h8', strokeWidth: 0.9 }),
    createElement('path', { key: 'd', d: 'M8.5 12.2h3.5M8.5 13h3.5', strokeWidth: 0.6 }),
  ))
  // Guided model builders (Finance › Build Model): a dialog that writes into the open workbook (lazy chunk).
  type BuilderHost = import('./templates/ui/host').ModelBuilderHost
  let builder: BuilderHost | null = null
  let builderLoading: Promise<BuilderHost | null> | null = null
  const openBuilder = (id: string) => {
    builderLoading ??= import('./templates/ui/host').then((module) => {
      if (!disposed) builder = new module.ModelBuilderHost(univerAPI)
      return builder
    })
    void builderLoading.then((host) => host?.show(id))
  }
  setModelBuilderLauncher(openBuilder)
  disposables.push({ dispose: () => {
    setModelBuilderLauncher(null)
    builder?.dispose()
  } })
  // Finance › Market Data…: providers, status, Test connection (lazy chunk).
  type MarketDialogHost = import('./market/ui/MarketDataDialog').MarketDataDialogHost
  let marketDialog: MarketDialogHost | null = null
  let marketDialogLoading: Promise<MarketDialogHost | null> | null = null
  const openMarketDialog = () => {
    marketDialogLoading ??= import('./market/ui/MarketDataDialog').then((module) => {
      if (!disposed) marketDialog = new module.MarketDataDialogHost()
      return marketDialog
    })
    void marketDialogLoading.then((dialog) => dialog?.show())
  }
  disposables.push({ dispose: () => marketDialog?.dispose() })
  disposables.push(commands.registerCommand({ id: MARKET_DATA_COMMAND, type: CommandType.COMMAND, handler: () => (openMarketDialog(), true) }))
  // Data › Get Data › Company Financials (SEC)…: the EDGAR import dialog (lazy chunk).
  type EdgarHost = import('./edgar/ui/EdgarDialog').EdgarDialogHost
  let edgarDialog: EdgarHost | null = null
  let edgarLoading: Promise<EdgarHost | null> | null = null
  const openEdgar = () => {
    edgarLoading ??= import('./edgar/ui/EdgarDialog').then((module) => {
      if (!disposed) edgarDialog = new module.EdgarDialogHost(univerAPI)
      return edgarDialog
    })
    void edgarLoading.then((dialog) => dialog?.show())
  }
  disposables.push({ dispose: () => edgarDialog?.dispose() })
  disposables.push(commands.registerCommand({ id: EDGAR_IMPORT_COMMAND, type: CommandType.COMMAND, handler: () => (openEdgar(), true) }))
  icon('finance-icon-market', () => svg(
    createElement('path', { key: 'a', d: 'M2 13.5h12' }),
    createElement('path', { key: 'b', d: 'M3 11l3-3.5 2.5 2L13 4' }),
    createElement('circle', { key: 'c', cx: 13, cy: 4, r: 1.2 }),
  ))
  disposables.push(commands.registerCommand({ id: BUILD_THREE_STATEMENT_COMMAND, type: CommandType.COMMAND, handler: () => (openBuilder('three-statement'), true) }))
  disposables.push(commands.registerCommand({ id: BUILD_DEBT_COMMAND, type: CommandType.COMMAND, handler: () => (openBuilder('debt'), true) }))
  disposables.push(commands.registerCommand({ id: BUILD_WATERFALL_COMMAND, type: CommandType.COMMAND, handler: () => (openBuilder('waterfall'), true) }))
  for (const [id, builderId] of [[BUILD_DCF_COMMAND, 'dcf'], [BUILD_COMPS_COMMAND, 'comps'], [BUILD_PORTFOLIO_COMMAND, 'portfolio'], [BUILD_LBO_COMMAND, 'lbo'], [BUILD_CONSOLIDATION_COMMAND, 'consolidation'], [SCHEDULES_MENU_COMMAND, 'schedules'], ...SCHEDULE_COMMANDS.map(([cmd, b]) => [cmd, b] as const)] as const) {
    disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => (openBuilder(builderId), true) }))
  }
  icon('finance-icon-build', () => svg(
    createElement('path', { key: 'a', d: 'M1.5 2.5h13v11h-13z' }),
    createElement('path', { key: 'b', d: 'M1.5 5.5h13M5.5 5.5v8M1.5 9.5h13', strokeWidth: 1 }),
  ))
  // The Three-statement entry of Templates opens the builder too (it is a guided builder now).
  const templates = TEMPLATE_CATALOG.map((template) => BUILDER_TEMPLATES.has(template.id)
    ? register(templateCommandId(template.id), () => openBuilder(template.id))
    : register(templateCommandId(template.id), (c) => c.openTemplate(template.id)))

  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    ribbon: {
      'ribbon.finance': {
        order: 4.5,
        title: 'Finance',
        'ribbon.finance.market': {
          order: 0,
          title: 'Market data',
          'finance.menu.refresh': {
            order: 0,
            menuItemFactory: () => ({ id: 'finance.menu.refresh', type: MenuItemType.SUBITEMS, title: 'Refresh Market Data', tooltip: 'Fetch STOCKHISTORY, STOCKQUOTE, FXRATE and FUNDAMENTAL results again (results are kept with the workbook until you refresh)', icon: 'finance-icon-refresh' }),
            ...button(refreshAll, 0, 'Refresh All', 'Refresh every market-data formula in this workbook'),
            ...button(refreshSelection, 1, 'Refresh Selected Cells', 'Refresh the market-data formulas in the selection'),
          },
          ...button(MARKET_DATA_COMMAND, 1, 'Market Data…', 'Market-data providers and their status, Test connection, and how to add a key (Settings in the desktop app, .env.local on the web)', 'finance-icon-market'),
        },
        'ribbon.finance.audit': {
          order: 1,
          title: 'Model',
          ...button(modelCheck, 0, 'Model Check', 'List hard-coded numbers, inconsistent formulas, omitted cells, circular references, numbers stored as text, references to empty cells, and integrity problems (units, signs, totals that don\'t tie, forecast hard-codes, circularity without a breaker, period mix-ups)', 'finance-icon-check'),
          ...button(integrityChip, 0.5, 'Check Model', 'Check Model: errors and warnings the background model check found (units, signs, totals, forecast hard-codes, circularity, periods). Click to open Model Check.', 'finance-icon-integrity'),
          ...button(colour, 1, 'Colour by Type', 'Colour typed-in numbers blue, formulas black and links to other sheets green (the selection, or the whole sheet when one cell is selected)', 'finance-icon-colour'),
        },
        'ribbon.finance.templates': {
          order: 2,
          title: 'Templates',
          'finance.menu.build': {
            order: -1,
            menuItemFactory: () => ({ id: 'finance.menu.build', type: MenuItemType.SUBITEMS, title: 'Build Model', tooltip: 'Build a linked financial model in this workbook, on a timeline, as formulas you own', icon: 'finance-icon-build' }),
            ...button(BUILD_THREE_STATEMENT_COMMAND, 0, 'Three-Statement Model…', 'Income statement, balance sheet and cash flow (indirect), fully linked, on a timeline, with balance and cash checks'),
            ...button(BUILD_DEBT_COMMAND, 1, 'Debt Schedule…', 'Term loans, bullets and a revolver on a timeline: interest, PIK, fees, mandatory repayments and a cash sweep; standalone or linked into a three-statement model'),
            ...button(BUILD_WATERFALL_COMMAND, 2, 'Distribution Waterfall…', 'LP/GP distribution waterfall: return of capital, preferred return, GP catch-up and carried interest, European or American, with LP and GP IRR and MOIC'),
            ...button(BUILD_DCF_COMMAND, 3, 'DCF…', 'Discounted cash flow valuation: free cash flow (own drivers or a three-statement model), WACC, Gordon and exit-multiple terminal values, value per share, sensitivity grids'),
            ...button(BUILD_COMPS_COMMAND, 4, 'Trading Comps…', 'Trading comparables: peer multiples (EV/Revenue, EV/EBITDA, P/E), their statistics without n.m. values, and a target’s implied value range'),
            ...button(BUILD_LBO_COMMAND, 5, 'LBO…', 'Leveraged buyout: sources and uses, debt with amortisation and cash sweep, exit, IRR (XIRR) and MOIC, credit statistics, entry × exit sensitivity'),
            // In the menu rather than a button of its own: the Finance tab only just fits 2200 px (smoke test).
            ...button(BUILD_PORTFOLIO_COMMAND, 5.5, 'Portfolio Tracker…', 'Buy and sell lots, FIFO cost basis, live or manual prices, P&L, weights, optional 12-month performance'),
            ...button(BUILD_CONSOLIDATION_COMMAND, 6, 'Consolidation…', 'Group consolidation of 2–10 entities on the same periods: lines mapped to a group chart of accounts, currency translation (closing, average and historical rates, translation reserve), intercompany and investment eliminations, non-controlling interests'),
            // Univer 1.6.3 does not open a submenu inside a ribbon dropdown: "Schedules ▸" opens the app's own menu of the four.
            ...button(SCHEDULES_MENU_COMMAND, 7, 'Schedules ▸', 'Supporting schedules on a timeline: depreciation, leases, deferred revenue, cap table'),
          },
          'finance.menu.templates': {
            order: 0,
            menuItemFactory: () => ({ id: 'finance.menu.templates', type: MenuItemType.SUBITEMS, title: 'Templates', tooltip: 'Start a new workbook from a finance template', icon: 'finance-icon-template' }),
            ...Object.assign({}, ...templates.map((id, i) => button(id, i, TEMPLATE_CATALOG[i].title, TEMPLATE_CATALOG[i].title))),
          },
        },
        'ribbon.finance.number': {
          order: 3,
          title: 'Number format',
          ...Object.assign({}, ...formats.map((id, i) => button(id, i, FINANCE_FORMATS[i].label, FINANCE_FORMATS[i].tooltip, `finance-icon-format-${FINANCE_FORMATS[i].id}`))),
          'finance.menu.format-presets': {
            order: 20,
            menuItemFactory: () => ({ id: 'finance.menu.format-presets', type: MenuItemType.SUBITEMS, title: 'More Formats', tooltip: 'Presentation number formats: thousands and millions, negatives in parentheses (red or black), multiples, basis points, signed percentages, currency with its ISO code', icon: 'finance-icon-presets' }),
            ...Object.assign({}, ...presets.map((id, i) => button(id, i, `${FORMAT_PRESETS[i].group}: ${FORMAT_PRESETS[i].label}`, FORMAT_PRESETS[i].tooltip))),
          },
          ...button(presentation, 21, 'Presentation Style', 'Board-ready look for the selection in one step: one font, shaded header, totals underlined, numbers with parentheses, no gridlines, print area set', 'finance-icon-presentation'),
        },
      },
    },
  })
  // Data › Get Data: company statements from SEC EDGAR, next to the other sources.
  menus.mergeMenu({
    'ribbon.data': {
      'ribbon.data.connections': {
        'connections.menu.get-data': {
          ...button(EDGAR_IMPORT_COMMAND, 10, 'Company Financials (SEC)…', 'Income statement, balance sheet and cash flow of a US-listed company from SEC EDGAR (needs your contact e-mail: Settings in the desktop app, SEC_USER_AGENT in .env.local on the web), into a new sheet, a three-statement model\'s actuals or a data table'),
        },
      },
    },
  })
  // Next to Excel's own auditing tools too.
  menus.mergeMenu({
    'ribbon.formulas': {
      'ribbon.formulas.auditing': {
        ...button(modelCheck, 8, 'Model Check', 'Check the workbook for common modelling mistakes', 'finance-icon-check'),
      },
    },
  })

  // Live scenarios and sensitivity analysis: the "Scenarios" group (src/finance/scenarios).
  const removeScenarios = installScenarios(engine)
  disposables.push({ dispose: removeScenarios })
  // Circularity: the file-bar chip, the Circularity panel and Interest on Average Balance… (src/finance/circularity).
  const removeCircularity = installCircularityTools(engine)
  disposables.push({ dispose: removeCircularity })
  // Variance analysis: Finance › Analysis (src/finance/variance).
  const removeVariance = installVariance(engine)
  disposables.push({ dispose: removeVariance })
  // Planning: budget collection and the rolling forecast (src/finance/budgets, src/finance/rolling).
  disposables.push({ dispose: installBudgets(engine) }, { dispose: installRollingForecast(engine) })
  // Recognise Model Structure: Finance › Model › Model ▾ (src/finance/recognise).
  disposables.push({ dispose: installRecognise(engine) })

  // Handle for automated tests and console use in development builds, next to `window.__sheet`.
  if (testHooks()) {
    (window as unknown as { __finance?: unknown }).__finance = new Proxy({}, {
      get: (_target, name: string) => async (...args: unknown[]) => {
        const loaded = await load()
        if (!loaded) throw new Error('The spreadsheet has been closed.')
        const member = (loaded.api as unknown as Record<string, unknown>)[name]
        if (typeof member !== 'function') throw new Error(`window.__finance has no "${name}". Try: ${Object.keys(loaded.api).join(', ')}`)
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
    if (testHooks()) delete (window as unknown as { __finance?: unknown }).__finance
  }
}
