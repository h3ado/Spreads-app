import { installCellCursor } from './cell-cursor'
import { installAccountingUnderline } from './accounting-underline'
import { installFreezeOverflow } from './freeze-overflow'
import { installSelectionGlide } from './selection-glide'
import { installEscapeGuard } from './escape-guard'
import { installInsertRowHeight } from './insert-row-height'
import { installSmoothZoom } from './smooth-zoom'
import { installHeaderHighlight } from './header-highlight'
import { installRibbonCollapse } from './ribbon-collapse'
import { UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting'
import conditionalFormattingEnUS from '@univerjs/preset-sheets-conditional-formatting/locales/en-US'
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core'
import coreEnUS from '@univerjs/preset-sheets-core/locales/en-US'
import { UniverSheetsDataValidationPreset } from '@univerjs/preset-sheets-data-validation'
import dataValidationEnUS from '@univerjs/preset-sheets-data-validation/locales/en-US'
import { UniverSheetsDrawingPreset } from '@univerjs/preset-sheets-drawing'
import drawingEnUS from '@univerjs/preset-sheets-drawing/locales/en-US'
import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter'
import filterEnUS from '@univerjs/preset-sheets-filter/locales/en-US'
import { UniverSheetsFindReplacePreset } from '@univerjs/preset-sheets-find-replace'
import findReplaceEnUS from '@univerjs/preset-sheets-find-replace/locales/en-US'
import { UniverSheetsHyperLinkPreset } from '@univerjs/preset-sheets-hyper-link'
import hyperLinkEnUS from '@univerjs/preset-sheets-hyper-link/locales/en-US'
import { UniverSheetsNotePreset } from '@univerjs/preset-sheets-note'
import noteEnUS from '@univerjs/preset-sheets-note/locales/en-US'
import { UniverSheetsSortPreset } from '@univerjs/preset-sheets-sort'
import sortEnUS from '@univerjs/preset-sheets-sort/locales/en-US'
import { UniverSheetsTablePreset } from '@univerjs/preset-sheets-table'
import tableEnUS from '@univerjs/preset-sheets-table/locales/en-US'
import { UniverSheetsThreadCommentPreset } from '@univerjs/preset-sheets-thread-comment'
import threadCommentEnUS from '@univerjs/preset-sheets-thread-comment/locales/en-US'
import { CommandType, createUniver, IConfigService, LocaleType, mergeLocales } from '@univerjs/presets'
import { installAccessibility } from '../a11y'
import { installAi } from '../ai'
import { installAnalysis } from '../analysis'
import { getUiSettings } from '../app/ui-settings'
import { menuConfigFor, ribbonTypeFor } from '../workbook/ui-prefs'
import { installAudit } from '../audit'
import { installModelMap } from '../audit/map'
import { installCharts } from '../charts'
import { installConnections } from '../connections'
import { installQueries } from '../query'
import { installChecks } from '../checks'
import { installCollab } from '../collab'
import { installAuditTrail } from '../audit-trail'
import { installBranches } from '../branches'
import { installCompare } from '../compare'
import { installHistory } from '../history'
import { installUndoHistory } from '../history/undo'
import { installLinks } from '../links'
import { installLinkedData } from '../linked'
import { installFormulaLint } from '../lint'
import { installSchedules } from '../schedule'
import { installAlerts } from '../alerts'
import { installData } from '../data'
import { installBigsheet } from '../bigsheet'
import { installDashboard } from '../dashboard'
import { installFinance } from '../finance'
import { installMenuDialogGuard } from './menu-dialogs'
import { installTimeline } from '../finance/timeline'
import { installBankImports } from '../finance/imports'
import { customFunctionDescriptions, formulaFunctions, installFormulaExtensions } from '../functions'
import { installFileFormats } from '../io/formats'
import { installPresent } from '../present'
import { installPrintSettings } from '../io/print-settings'
import { installNotebook } from '../notebook'
import { installObjects } from '../objects'
import { installPlugins } from '../plugins'
import { installPrint } from '../print'
import { installScripts } from '../scripts'
import { installSuggestions } from '../suggest'
import { installTables } from '../tables'
import { installDataTools } from '../tools'
import { installWhatIf } from '../whatif'
import { skipUniverMountDelay } from './fast-mount'
import { takeFormulaWorker } from './formula-worker'
import { installWorkbook } from '../workbook'
import { installExtraIcons } from './extra-icons'
import { installRibbonArrangement } from './ribbon-arrange'
import { installExcelCommands } from '../xl'

import '@univerjs/preset-sheets-core/lib/index.css'
import '@univerjs/preset-sheets-conditional-formatting/lib/index.css'
import '@univerjs/preset-sheets-data-validation/lib/index.css'
import '@univerjs/preset-sheets-drawing/lib/index.css'
import '@univerjs/preset-sheets-filter/lib/index.css'
import '@univerjs/preset-sheets-find-replace/lib/index.css'
import '@univerjs/preset-sheets-hyper-link/lib/index.css'
import '@univerjs/preset-sheets-note/lib/index.css'
import '@univerjs/preset-sheets-sort/lib/index.css'
import '@univerjs/preset-sheets-table/lib/index.css'
import '@univerjs/preset-sheets-thread-comment/lib/index.css'

/** The first ribbon tab is named Home, as in Excel (Univer's word is Start). */
function withHomeTab<T extends object>(locale: T): T {
  const ui = (locale as { ui?: { ribbon?: Record<string, unknown> } }).ui
  return ui?.ribbon ? { ...locale, ui: { ...ui, ribbon: { ...ui.ribbon, start: 'Home' } } } : locale
}

export type SpreadsheetEngine = ReturnType<typeof createSpreadsheet>

/**
 * Boots the spreadsheet grid inside `container`.
 * Only Apache-2.0 Univer packages are used here; charts, pivots, xlsx and
 * collaboration are built in this repo rather than taken from Univer Pro.
 */
export function createSpreadsheet(container: HTMLElement) {
  // Overflowing text stops at the freeze line (Univer drew it again, shifted, in the scrolling pane).
  installFreezeOverflow()
  installAccountingUnderline()
  // The pointer over cells is the Excel plus, not an arrow.
  installCellCursor()
  // The selection rectangle glides to its new cells (off with Animations off or in the phone layout).
  installSelectionGlide()
  installHeaderHighlight()
  // Univer waits 300 ms before it puts the grid on screen; that wait is skipped (./fast-mount.ts).
  const restoreTimers = skipUniverMountDelay()
  // Formulas calculate off the main thread so large recalculations never freeze the grid.
  const formulaWorker = takeFormulaWorker()

  const ribbonStyle = getUiSettings().ribbonStyle
  const { univer, univerAPI } = createUniver({
    locale: LocaleType.EN_US,
    locales: {
      [LocaleType.EN_US]: withHomeTab(mergeLocales(
        coreEnUS,
        conditionalFormattingEnUS,
        dataValidationEnUS,
        drawingEnUS,
        filterEnUS,
        findReplaceEnUS,
        hyperLinkEnUS,
        noteEnUS,
        sortEnUS,
        tableEnUS,
        threadCommentEnUS,
      )),
    },
    presets: [
      UniverSheetsCorePreset({
        container,
        // The ribbon style from Customise (src/workbook/ui-prefs.ts switches it live afterwards).
        ribbonType: ribbonTypeFor(ribbonStyle),
        menu: menuConfigFor(ribbonStyle),
        workerURL: formulaWorker,
        formula: { function: formulaFunctions({ fast: import.meta.env.VITE_FAST_LOOKUPS !== 'off' }), description: customFunctionDescriptions },
        // Univer's own "number stored as text" corner and pop-up stay off. They also fire on a
        // formula result that merely looks like a number or a date ("Jan 2024" from TEXT()), which
        // Excel does not flag; and Error Checking (src/audit/errors) already marks a typed number
        // stored as text, with a menu to convert or ignore it and a switch to turn the check off.
        sheets: { disableForceStringMark: true, disableForceStringAlert: true },
      }),
      UniverSheetsConditionalFormattingPreset(),
      UniverSheetsDataValidationPreset(),
      UniverSheetsDrawingPreset(),
      UniverSheetsFilterPreset(),
      UniverSheetsFindReplacePreset(),
      UniverSheetsHyperLinkPreset(),
      UniverSheetsNotePreset(),
      UniverSheetsSortPreset(),
      UniverSheetsTablePreset(),
      UniverSheetsThreadCommentPreset(),
    ],
  })

  // New sheets run to column ZZ, as the blank workbook does (src/app/App.tsx); Univer's default stops at T.
  univer.__getInjector().get(IConfigService).setConfig('DEFAULT_WORKSHEET_COLUMN_COUNT', 702)
  installSmoothZoom(univerAPI)
  installRibbonCollapse()
  installFormulaExtensions({ univerAPI, thread: 'main' })
  // Each feature lives in its own folder and hangs off one install function.
  const disposers = [installExtraIcons, installInsertRowHeight, installEscapeGuard, installCharts, installData, installBigsheet, installConnections, installQueries, installDataTools, installWhatIf, installAnalysis, installAudit, installModelMap, installFinance, installTimeline, installBankImports, installPrintSettings, installPrint, installObjects, installScripts, installPlugins, installAi, installWorkbook, installCompare, installLinks, installChecks, installDashboard, installCollab, installHistory, installUndoHistory, installFileFormats, installPresent, installSuggestions, installTables, installLinkedData, installNotebook, installAccessibility, installFormulaLint, installBranches, installAuditTrail, installSchedules, installAlerts, installMenuDialogGuard, installExcelCommands, installRibbonArrangement].map((install) => install({ univer, univerAPI }))

  return {
    univer,
    univerAPI,
    /** Univer's command kinds, for the app shell (which does not load Univer's code itself). */
    CommandType,
    dispose() {
      restoreTimers()
      for (const dispose of disposers.reverse()) dispose()
      univerAPI.dispose()
      formulaWorker.terminate()
    },
  }
}
