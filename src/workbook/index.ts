/**
 * Workbook management: cell styles, themes, protection, autosave and version
 * history, the template gallery, custom views, the command palette, Excel
 * shortcut parity and the app's colour scheme. Called once on the UI thread
 * after the grid starts (last, so it sees every other feature's menus and keys).
 *
 * The workbook-level state (custom styles, theme, protection, custom views) is
 * kept in Univer plugin resources changed by mutations carrying the unitId, so
 * undo/redo and the unsaved-changes flag work; versions and saved templates
 * live in IndexedDB on this device.
 *
 * @returns a function that removes everything this installed.
 */
import { installTerminalNumbers } from './terminal-numbers'
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, ThemeService } from '@univerjs/presets'
import { createElement } from 'react'
import { Observable } from 'rxjs'
import { appActions, documentOpener } from '../app/documents'
import { installAvailable, promptInstall } from '../app/pwa'
import { colorSchemeSetting, type ColorSchemeSetting, setColorSchemeSetting } from '../app/theme'
import { openCustomise } from '../app/ui-settings'
import { openReportDialog } from '../diagnostics/open'
import { installBackup, loadBackupService, openBackupDialog } from '../backup'
import { activeCell, selectedRanges } from '../audit/sheet'
import { getPrintActions } from '../print/current'
import { WorkbookController } from './controller'
import { setWorkbookActions } from './current'
import { installColorScheme } from './darkmode'
import { installUiPrefs } from './ui-prefs'
import { idbAll, idbAvailable, STORES } from './idb'
import { goToReference, type PaletteItem, ribbonCommands, shortcutOf, workbookItems } from './palette'
import { ProtectionFeature } from './protection/feature'
import { isLocked, setLocked } from './protection/model'
import type { WorkbookServices } from './services'
import { installShortcuts } from './shortcuts-install'
import { CellStylesFeature } from './styles/feature'
import { THEME_FONTS, THEMES } from './themes/catalog'
import { ThemeFeature } from './themes/feature'
import { mountHost } from './ui/host'
import { type VersionRecord, VersionsFeature } from './versions/feature'
import { CustomViewsFeature } from './views/feature'

export { getWorkbookActions, type WorkbookActions } from './current'

const icon = (...children: ReturnType<typeof createElement>[]) => () =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
const path = (d: string, extra: Record<string, unknown> = {}) => createElement('path', { d, ...extra })

const ICONS: Record<string, () => ReturnType<typeof createElement>> = {
  'wb-styles-icon': icon(path('M2 3h12v4H2z'), path('M2 9h5v4H2zM9 9h5v4H9z'), path('M3 4.5h5', { strokeWidth: 0.9 })),
  'wb-themes-icon': icon(path('M8 2a6 6 0 1 0 0 12c1 0 1.5-.6 1.5-1.3 0-.9-.8-1.2-.8-2 0-.7.6-1.2 1.4-1.2H12a2 2 0 0 0 2-2C14 4.4 11.3 2 8 2z'), path('M5 6.5h.01M7.5 4.5h.01M10.5 5h.01', { strokeWidth: 2 })),
  'wb-lock-icon': icon(path('M4 7h8v7H4z'), path('M5.5 7V5a2.5 2.5 0 0 1 5 0v2')),
  'wb-book-lock-icon': icon(path('M2.5 2.5h7v11h-7z'), path('M9.5 9h4v4.5h-4z'), path('M10.3 9V8a1.2 1.2 0 0 1 2.4 0v1')),
  'wb-ranges-icon': icon(path('M2 2h12v12H2z', { strokeDasharray: '1.5 1.2' }), path('M5 5h6v6H5z'), path('M7 8h2', { strokeWidth: 1 })),
  'wb-views-icon': icon(path('M1.5 8s2.5-4.5 6.5-4.5S14.5 8 14.5 8 12 12.5 8 12.5 1.5 8 1.5 8z'), path('M8 6a2 2 0 1 0 0 4 2 2 0 0 0 0-4z')),
  'wb-palette-icon': icon(path('M2 3h12v10H2z'), path('M4.5 6.5l2 1.5-2 1.5M8 10h3.5')),
  'wb-keyboard-icon': icon(path('M1.5 4.5h13v7h-13z'), path('M4 7h.01M6.5 7h.01M9 7h.01M11.5 7h.01M5 9.5h6', { strokeWidth: 1.4 })),
  'wb-scheme-icon': icon(path('M8 2a6 6 0 1 0 0 12z', { fill: 'currentColor' }), path('M8 2a6 6 0 1 1 0 12')),
  // View → Appearance: one icon per colour scheme, and Customise…
  'wb-scheme-system-icon': icon(path('M1.5 2.5h13v8.5h-13z'), path('M5.5 14h5M8 11v3')),
  'wb-scheme-light-icon': icon(createElement('circle', { cx: 8, cy: 8, r: 2.8 }), path('M8 1.5v1.6M8 12.9v1.6M1.5 8h1.6M12.9 8h1.6M3.4 3.4l1.1 1.1M11.5 11.5l1.1 1.1M3.4 12.6l1.1-1.1M11.5 4.5l1.1-1.1')),
  'wb-scheme-dark-icon': icon(path('M13.5 9.5A5.5 5.5 0 1 1 6.5 2.5a4.5 4.5 0 0 0 7 7z')),
  'wb-scheme-blackout-icon': icon(createElement('circle', { cx: 8, cy: 8, r: 6, fill: 'currentColor' })),
  'wb-scheme-stealth-icon': icon(createElement('circle', { cx: 8, cy: 8, r: 6, fill: 'currentColor', opacity: 0.45 }), path('M2.5 8h11', { strokeWidth: 0.9 })),
  'wb-scheme-paper-icon': icon(path('M3.5 1.5h6l3 3v10h-9z'), path('M9.5 1.5v3h3'), path('M5.5 7.5h5M5.5 9.5h5M5.5 11.5h3', { strokeWidth: 0.9 })),
  'wb-customise-icon': icon(path('M2 4h5M10 4h4M2 8h2M7 8h7M2 12h7M12 12h2'), createElement('circle', { cx: 8.5, cy: 4, r: 1.5 }), createElement('circle', { cx: 5.5, cy: 8, r: 1.5 }), createElement('circle', { cx: 10.5, cy: 12, r: 1.5 })),
  'wb-comment-icon': icon(path('M2.5 3h11v7.5H7L4 13v-2.5H2.5z')),
  // A folder with an arrow into it: Help → Backup (src/backup).
  'wb-backup-icon': icon(path('M1.5 4.5h4.5l1.5 1.5h7v7.5h-13z'), path('M8 7.5v4M6.3 9.8L8 11.5l1.7-1.7')),
  'wb-history-icon': icon(path('M2.5 8a5.5 5.5 0 1 0 1.6-3.9'), path('M2.5 2.5v2.5H5'), path('M8 5v3l2 1.5')),
}

export function installWorkbook(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const controller = new WorkbookController(engine)
  const injector = controller.injector
  const disposables: IDisposable[] = []
  const workbookOf = (unitId: string) => univerAPI.getWorkbook(unitId)?.getWorkbook() ?? null

  const themes = new ThemeFeature(injector, workbookOf)
  const styles = new CellStylesFeature(injector, workbookOf, (unitId) => themes.current(unitId))
  const protection = new ProtectionFeature(injector, {
    activeUnitId: () => univerAPI.getActiveWorkbook()?.getId() ?? null,
    activeSheetId: () => univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId() ?? null,
    selection: () => selectedRanges(engine),
    notify: (text, kind) => controller.notify(text, kind ?? 'warning'),
    askRangePassword: (range, sheetId) => {
      const unitId = controller.unitId()
      if (!unitId) return
      controller.open({
        kind: 'password',
        title: 'Unlock Range',
        message: `The cell you are trying to change is in the range “${range.name}”, which needs a password to edit.`,
        submit: async (password) => {
          const problem = await protection.unlockRange(unitId, sheetId, range, password)
          if (!problem) controller.notify(`“${range.name}” is unlocked until you close the app. Make your change again.`, 'success')
          return problem
        },
      })
    },
  })
  const views = new CustomViewsFeature(injector, univerAPI)
  const versions = new VersionsFeature(univerAPI)

  // ------------------------------------------------------------- commands

  const commands = injector.get(ICommandService)
  const unit = () => controller.unitId()
  const sheetId = () => univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId() ?? null

  const APPLY_STYLE = 'workbook.command.apply-cell-style'
  disposables.push(commands.registerCommand({
    id: APPLY_STYLE,
    type: CommandType.COMMAND,
    handler: (_accessor, params?: { name?: string }) => {
      const unitId = unit()
      const sheet = sheetId()
      if (!unitId || !sheet || !params?.name) return false
      const ranges = selectedRanges(engine)
      return protection.unchecked(() => styles.apply(unitId, sheet, ranges, params.name!)) >= 0
    },
  }))

  const toggleSheetProtection = () => {
    const unitId = unit()
    const sheet = sheetId()
    if (!unitId || !sheet) return
    if (!protection.isSheetProtected(unitId, sheet)) return controller.open({ kind: 'protectSheet' })
    if (!protection.sheetNeedsPassword(unitId, sheet)) {
      void protection.unprotectSheet(unitId, sheet).then(() => controller.notify('The sheet is no longer protected.', 'success'))
      return
    }
    controller.open({
      kind: 'password',
      title: 'Unprotect Sheet',
      message: 'Password',
      submit: async (password) => {
        const problem = await protection.unprotectSheet(unitId, sheet, password)
        if (!problem) controller.notify('The sheet is no longer protected.', 'success')
        return problem
      },
    })
  }
  const toggleWorkbookProtection = () => {
    const unitId = unit()
    if (!unitId) return
    if (!protection.isWorkbookProtected(unitId)) return controller.open({ kind: 'protectWorkbook' })
    if (!protection.workbookNeedsPassword(unitId)) {
      void protection.unprotectWorkbook(unitId).then(() => controller.notify('The workbook structure is no longer protected.', 'success'))
      return
    }
    controller.open({
      kind: 'password',
      title: 'Unprotect Workbook',
      message: 'Password',
      submit: async (password) => {
        const problem = await protection.unprotectWorkbook(unitId, password)
        if (!problem) controller.notify('The workbook structure is no longer protected.', 'success')
        return problem
      },
    })
  }
  const cellLocked = () => {
    const unitId = unit()
    const cell = activeCell(engine)
    return !!unitId && !!cell && isLocked(protection.sheet(unitId, cell.sheetId), cell.row, cell.column)
  }
  const toggleLock = () => {
    const unitId = unit()
    const sheet = sheetId()
    if (!unitId || !sheet) return
    if (protection.isSheetProtected(unitId, sheet)) return controller.notify('Unprotect the sheet before changing which cells are locked.', 'warning')
    protection.setLocked(unitId, sheet, selectedRanges(engine), !cellLocked(), setLocked)
  }
  const scheme = (setting: ColorSchemeSetting) => () => setColorSchemeSetting(setting)

  const actions: Record<string, { title: string; run: () => void; tooltip?: string; icon?: string }> = {
    'workbook.cell-styles': { title: 'Cell Styles', icon: 'wb-styles-icon', tooltip: 'Apply a named style to the selection, or create one', run: () => controller.open({ kind: 'cellStyles' }) },
    'workbook.new-cell-style': { title: 'New Cell Style…', run: () => controller.open({ kind: 'newCellStyle' }) },
    'workbook.themes': { title: 'Themes', icon: 'wb-themes-icon', tooltip: 'Colours and fonts of the whole workbook', run: () => controller.open({ kind: 'themes' }) },
    'workbook.protect-sheet': { title: 'Protect Sheet', icon: 'wb-lock-icon', tooltip: 'Protect (or unprotect) the active sheet', run: toggleSheetProtection },
    'workbook.protect-workbook': { title: 'Protect Workbook', icon: 'wb-book-lock-icon', tooltip: 'Protect (or unprotect) the workbook structure', run: toggleWorkbookProtection },
    'workbook.allow-edit-ranges': { title: 'Allow Edit Ranges', icon: 'wb-ranges-icon', tooltip: 'Ranges that can be edited on a protected sheet', run: () => controller.open({ kind: 'allowEditRanges' }) },
    'workbook.lock-cell': { title: 'Lock Cell', icon: 'wb-cell-lock-icon', tooltip: 'Lock or unlock the selected cells (takes effect when the sheet is protected)', run: toggleLock },
    'workbook.custom-views': { title: 'Custom Views', icon: 'wb-views-icon', tooltip: 'Save and show named views of the workbook', run: () => controller.open({ kind: 'customViews' }) },
    'workbook.go-to': {
      title: 'Go To…',
      tooltip: 'Go to a cell, a range or a defined name (Ctrl+G)',
      run: () => controller.open({
        kind: 'password',
        title: 'Go To',
        message: 'Reference (for example B12, Sheet2!A1:C9, or a defined name)',
        submit: async (text) => (goToReference(engine, text) ? null : 'That is not a reference or a name in this workbook.'),
      }),
    },
    'workbook.palette': { title: 'Command Palette', icon: 'wb-palette-icon', tooltip: 'Search every command (Ctrl+Shift+P or F1)', run: () => controller.open({ kind: 'palette' }) },
    'workbook.shortcuts': { title: 'Keyboard Shortcuts', icon: 'wb-keyboard-icon', tooltip: 'Excel shortcuts and which ones work here', run: () => controller.open({ kind: 'shortcuts' }) },
    'workbook.versions': { title: 'Version History', icon: 'wb-history-icon', tooltip: 'Autosaved and saved versions of this document', run: () => controller.open({ kind: 'versions' }) },
    'backup.open': { title: 'Backup', icon: 'wb-backup-icon', tooltip: 'Back up every version to a folder you choose (iCloud Drive, Dropbox…), or restore from one', run: () => openBackupDialog('backup') },
    'workbook.templates': { title: 'New from Template', run: () => controller.open({ kind: 'templates' }) },
    'workbook.save-template': { title: 'Save as Template…', run: () => controller.open({ kind: 'saveTemplate' }) },
    'workbook.scheme.system': { title: 'Match System', icon: 'wb-scheme-system-icon', run: scheme('system') },
    'workbook.scheme.light': { title: 'Light', icon: 'wb-scheme-light-icon', run: scheme('light') },
    'workbook.scheme.dark': { title: 'Dark', icon: 'wb-scheme-dark-icon', run: scheme('dark') },
    'workbook.scheme.blackout': { title: 'Blackout', icon: 'wb-scheme-blackout-icon', tooltip: 'True black, for OLED screens', run: scheme('blackout') },
    'workbook.scheme.paper': { title: 'Paper', icon: 'wb-scheme-paper-icon', tooltip: 'Warm paper and ink, like an e-reader', run: scheme('paper') },
    'workbook.scheme.stealth': { title: 'Stealth', icon: 'wb-scheme-stealth-icon', tooltip: 'Black, with everything a dim grey', run: scheme('stealth') },
    'workbook.scheme.terminal': { title: 'Terminal', icon: 'wb-scheme-terminal-icon', tooltip: 'Black, white and grey with orange highlights, like a market data terminal', run: scheme('terminal') },
    'diagnostics.report-problem': { title: 'Report a Problem…', icon: 'diagnostics-report-icon', tooltip: 'Save a problem report file (nothing is sent anywhere)', run: () => openReportDialog('report') },
    'diagnostics.error-log': { title: 'Error Log', icon: 'diagnostics-log-icon', tooltip: 'Errors this app logged on this computer', run: () => openReportDialog('log') },
    'workbook.customise': { title: 'Settings…', icon: 'wb-customise-icon', tooltip: 'API keys, theme, layout and features', run: openCustomise },
  }
  for (const theme of THEMES) {
    actions[`workbook.theme.${theme.id}`] = {
      title: theme.name,
      run: () => {
        const unitId = unit()
        if (!unitId) return
        const count = themes.apply(unitId, theme.id)
        if (count >= 0) controller.notify(`Theme “${theme.name}” applied${count ? `; ${count} cell${count === 1 ? '' : 's'} re-coloured` : ''}.`, 'success')
      },
    }
  }
  // Page Layout › Colors and Fonts: one half of a theme at a time.
  for (const theme of THEMES) {
    actions[`workbook.theme-colors.${theme.id}`] = {
      title: theme.name,
      run: () => {
        const unitId = unit()
        if (!unitId) return
        const count = themes.applyColors(unitId, theme.id)
        if (count >= 0) controller.notify(`Theme colours “${theme.name}” applied${count ? `; ${count} cell${count === 1 ? '' : 's'} re-coloured` : ''}.`, 'success')
      },
    }
  }
  for (const fonts of THEME_FONTS) {
    actions[`workbook.theme-fonts.${fonts.id}`] = {
      title: fonts.name,
      run: () => {
        const unitId = unit()
        if (unitId && themes.applyFonts(unitId, fonts.majorFont, fonts.minorFont) >= 0) controller.notify(`Theme fonts set to ${fonts.majorFont} (headings) and ${fonts.minorFont} (body).`, 'success')
      },
    }
  }
  for (const [id, action] of Object.entries(actions)) {
    disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => { action.run(); return true } }))
  }

  // ------------------------------------------------------------- ribbon

  const iconManager = injector.get(IconManager)
  for (const [key, component] of Object.entries(ICONS)) disposables.push(iconManager.register(key, component))
  const watch = <T,>(read: () => T) => new Observable<T>((subscriber) => {
    const emit = () => subscriber.next(read())
    emit()
    const offProtection = protection.store.subscribe(emit)
    const offSheet = univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, emit)
    const offSelection = univerAPI.addEvent(univerAPI.Event.SelectionChanged, emit)
    return () => {
      offProtection()
      offSheet.dispose()
      offSelection.dispose()
    }
  })
  const button = (id: string, order: number, extra: Record<string, unknown> = {}) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title: actions[id].title, tooltip: actions[id].tooltip ?? actions[id].title, icon: actions[id].icon, ...extra }) },
  })
  const dropdown = (id: string, title: string, iconKey: string, tooltip: string, order: number, entries: string[], withIcons = false) => {
    const children: Record<string, unknown> = {}
    entries.forEach((commandId, i) => {
      children[commandId] = { order: i, menuItemFactory: () => ({ id: commandId, type: MenuItemType.BUTTON, title: actions[commandId].title, ...(withIcons && actions[commandId].icon ? { icon: actions[commandId].icon } : {}) }) }
    })
    return { [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.SUBITEMS, icon: iconKey, title, tooltip }), ...children } }
  }
  const commentButton = (id: string, title: string, order: number, icon: string) => ({
    [`workbook.review.${id}`]: { order, menuItemFactory: () => ({ id: `workbook.review.${id}`, commandId: id, type: MenuItemType.BUTTON, title, tooltip: title, icon }) },
  })
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    ribbon: {
      'ribbon.start': {
        'ribbon.start.styles': {
          order: 90,
          title: 'Styles',
          ...dropdown('workbook.menu.cell-styles', 'Cell Styles', 'wb-styles-icon', 'Cell styles', 0, ['workbook.cell-styles', 'workbook.new-cell-style']),
        },
      },
      'ribbon.pageLayout': {
        'ribbon.pageLayout.themes': {
          order: -1,
          title: 'Themes',
          ...dropdown('workbook.menu.themes', 'Themes', 'wb-themes-icon', 'Workbook theme: colours and fonts', 0, ['workbook.themes', ...THEMES.map((t) => `workbook.theme.${t.id}`)]),
          ...dropdown('xl.theme-colors', 'Theme Colors', 'xl-theme-colors-icon', 'The colour set of the workbook theme', 1, THEMES.map((t) => `workbook.theme-colors.${t.id}`)),
          ...dropdown('xl.theme-fonts', 'Theme Fonts', 'xl-theme-fonts-icon', 'The heading and body fonts of the workbook theme', 2, THEME_FONTS.map((f) => `workbook.theme-fonts.${f.id}`)),
        },
      },
      'ribbon.review': {
        // Between Data and View, as in Excel.
        order: 3.5,
        title: 'Review',
        'ribbon.review.comments': {
          order: 0,
          title: 'Comments',
          ...commentButton('sheet.operation.show-comment-modal', 'New Comment', 0, 'wb-comment-add-icon'),
          ...commentButton('sheet.operation.toggle-comment-panel', 'Show Comments', 1, 'wb-comment-show-icon'),
        },
        'ribbon.review.protect': {
          order: 1,
          title: 'Protect',
          ...button('workbook.protect-sheet', 0, { activated$: watch(() => !!unit() && !!sheetId() && protection.isSheetProtected(unit()!, sheetId()!)) }),
          ...button('workbook.protect-workbook', 1, { activated$: watch(() => !!unit() && protection.isWorkbookProtected(unit()!)) }),
          ...button('workbook.allow-edit-ranges', 2),
          ...button('workbook.lock-cell', 3, { activated$: watch(cellLocked) }),
        },
      },
      'ribbon.view': {
        'ribbon.view.workbook-views': {
          order: 60,
          title: 'Workbook Views',
          ...button('workbook.custom-views', 0),
          ...dropdown('workbook.menu.scheme', 'Appearance', 'wb-scheme-icon', 'Theme (light, dark, Blackout, Paper, Stealth, Terminal) and Settings…', 1, ['workbook.scheme.system', 'workbook.scheme.light', 'workbook.scheme.dark', 'workbook.scheme.blackout', 'workbook.scheme.paper', 'workbook.scheme.stealth', 'workbook.scheme.terminal', 'workbook.customise'], true),
        },
      },
      'ribbon.help': {
        order: 9,
        title: 'Help',
        'ribbon.help.help': {
          order: 0,
          title: 'Help',
          ...button('workbook.palette', 0),
          ...button('workbook.shortcuts', 1),
          ...button('workbook.versions', 2),
          ...button('backup.open', 3),
        },
        'ribbon.help.support': {
          order: 1,
          title: 'Support',
          ...button('diagnostics.report-problem', 0),
          ...button('diagnostics.error-log', 1),
        },
      },
    },
  })

  // ------------------------------------------------------------- shortcuts, palette, scheme

  const keys = installShortcuts(controller)
  disposables.push({ dispose: () => keys.dispose() })
  // The palette opens from anywhere in the app, not only the grid (panels, the formula bar).
  const onKeyDown = (event: KeyboardEvent) => {
    const palette = (event.key === 'F1' && !event.metaKey && !event.ctrlKey && !event.altKey && !event.shiftKey)
      || ((event.metaKey || event.ctrlKey) && event.shiftKey && !event.altKey && event.key.toLowerCase() === 'p')
    if (!palette) return
    event.preventDefault()
    // Keep the key from Univer: its own Ctrl/Cmd+Shift+P opens "Search features" as well.
    event.stopImmediatePropagation()
    if (controller.dialog?.kind !== 'palette') controller.open({ kind: 'palette' })
  }
  window.addEventListener('keydown', onKeyDown, true)
  disposables.push({ dispose: () => window.removeEventListener('keydown', onKeyDown, true) })
  disposables.push(installColorScheme(univerAPI, injector.get(ThemeService)))
  // Terminal theme: green up / red down numbers, on screen only.
  disposables.push(installTerminalNumbers(injector, univerAPI))
  disposables.push(installUiPrefs(injector))
  // Backups of Version History to a chosen folder: follows new versions, loads its code only when used.
  disposables.push({ dispose: installBackup() })

  const appItems = (): PaletteItem[] => {
    const app = appActions()
    const list: Array<[string, string, () => void, string?]> = [
      ['New workbook', 'File', () => app?.newWorkbook()],
      ['Open…', 'File', () => app?.open(), 'Ctrl+O'],
      ['Save', 'File', () => app?.save(), 'Ctrl+S'],
      ['Save As…', 'File', () => app?.saveAs(), 'Ctrl+Shift+S'],
      ['Export as Excel workbook (.xlsx)', 'File', () => app?.exportAs('xlsx')],
      ['Export as Excel workbook with password (.xlsx)…', 'File', () => app?.exportAs('xlsx-password')],
      ['Export current sheet as CSV', 'File', () => app?.exportAs('csv')],
      ['Export as OpenDocument spreadsheet (.ods)', 'File', () => app?.exportAs('ods')],
      ['Export current sheet as Markdown (.md)', 'File', () => app?.exportAs('md')],
      ['Export all sheets as Markdown (.md)', 'File', () => app?.exportAs('md-all')],
      ['Export as web page (.html)', 'File', () => app?.exportAs('html')],
      ['Export as Parquet (.parquet)…', 'File', () => app?.exportAs('parquet')],
      ['Print…', 'File', () => getPrintActions()?.open('print'), 'Ctrl+P'],
      ['Export PDF…', 'File', () => getPrintActions()?.open('pdf')],
      ['Version History', 'File', () => controller.open({ kind: 'versions' })],
      ['Backup…', 'File', () => openBackupDialog('backup')],
      ['Restore from backup folder…', 'File', () => openBackupDialog('restore')],
      ['Back up now', 'File', () => void loadBackupService().then(async (service) => {
        if (!(await service.backupNow())) openBackupDialog('backup')
        else controller.notify('Backed up.', 'success')
      })],
      ['New from Template…', 'File', () => controller.open({ kind: 'templates' })],
      ['Save as Template…', 'File', () => controller.open({ kind: 'saveTemplate' })],
      ['Keyboard Shortcuts', 'Help', () => controller.open({ kind: 'shortcuts' })],
      ['Report a Problem…', 'Help', () => openReportDialog('report')],
      ['Error Log', 'Help', () => openReportDialog('log')],
      ['Appearance: Dark', 'View', scheme('dark')],
      ['Appearance: Light', 'View', scheme('light')],
      ['Appearance: Match System', 'View', scheme('system')],
      ['Appearance: Blackout', 'View', scheme('blackout')],
      ['Appearance: Paper', 'View', scheme('paper')],
      ['Appearance: Stealth', 'View', scheme('stealth')],
      ['Appearance: Terminal', 'View', scheme('terminal')],
    ]
    if (installAvailable()) list.push(['Install app', 'App', () => void promptInstall()])
    return list.map(([title, detail, run, shortcut]) => ({ id: `app:${title}`, kind: 'App', title, detail, shortcut: shortcut ?? null, run }))
  }

  const services: WorkbookServices = {
    controller,
    styles,
    themes,
    protection,
    views,
    versions,
    applyStyle: (name) => void univerAPI.executeCommand(APPLY_STYLE, { name }),
    paletteItems: () => {
      const ribbon: PaletteItem[] = ribbonCommands(injector).map((entry, i) => ({
        id: `cmd:${entry.commandId}:${i}`,
        kind: 'Command',
        title: entry.title,
        detail: entry.path,
        icon: entry.icon,
        shortcut: shortcutOf(injector, entry.commandId),
        run: () => void univerAPI.executeCommand(entry.commandId, entry.params as object | undefined),
      }))
      return [...appItems(), ...ribbon, ...workbookItems(engine, injector)]
    },
    shortcutRows: () => keys.rows(),
    recentDocuments: async () => {
      if (!idbAvailable()) return []
      const all = await idbAll<VersionRecord>(STORES.versions).catch(() => [] as VersionRecord[])
      const latest = new Map<string, VersionRecord>()
      for (const record of all) if ((latest.get(record.docKey)?.savedAt ?? 0) < record.savedAt) latest.set(record.docKey, record)
      return [...latest.values()].sort((a, b) => b.savedAt - a.savedAt).slice(0, 10).map((r) => ({ name: r.name, savedAt: r.savedAt, id: r.id }))
    },
  }
  disposables.push({ dispose: mountHost(services) })

  setWorkbookActions({
    openTemplates: () => controller.open({ kind: 'templates' }),
    openVersions: () => controller.open({ kind: 'versions' }),
    openPalette: () => controller.open({ kind: 'palette' }),
    openShortcuts: () => controller.open({ kind: 'shortcuts' }),
    paletteItems: () => services.paletteItems(),
  })

  // Unsaved work from a session that ended without saving.
  void versions.startupRecovery.then((record) => {
    if (!record) return
    controller.open({
      kind: 'recovery',
      savedAt: record.savedAt,
      name: record.name,
      restore: () => {
        const open = documentOpener()
        if (open) open(JSON.parse(record.data), record.name, `Recovered ${record.name} as a new, unsaved workbook`)
        // The work is open here now and autosaves under this window's own key.
        void versions.clearRecovery(record.docKey)
      },
      discard: () => void versions.clearRecovery(record.docKey),
    })
  })

  if (import.meta.env.DEV) {
    ;(window as unknown as { __workbook?: unknown }).__workbook = {
      services,
      controller,
      styles: { list: () => styles.list(unit()!), apply: (name: string) => services.applyStyle(name), create: (name: string) => styles.create(unit()!, name, activeCell(engine)!), state: () => styles.store.get(unit()!) },
      themes: { list: () => THEMES.map((t) => t.id), current: () => themes.current(unit()!), apply: (id: string) => themes.apply(unit()!, id) },
      protection: {
        state: () => protection.state(unit()!),
        protectSheet: (password?: string, allowed = {}) => protection.protectSheet(unit()!, sheetId()!, allowed, password),
        unprotectSheet: (password?: string) => protection.unprotectSheet(unit()!, sheetId()!, password),
        protectWorkbook: (password?: string) => protection.protectWorkbook(unit()!, password),
        unprotectWorkbook: (password?: string) => protection.unprotectWorkbook(unit()!, password),
        lockSelection: (lock: boolean) => protection.setLocked(unit()!, sheetId()!, selectedRanges(engine), lock, setLocked),
      },
      views: { list: () => views.list(unit()!), add: (name: string) => views.add(name), apply: (guid: string) => views.apply(guid) },
      versions: { autosave: () => versions.autosave(true), list: () => versions.list(), restore: (id: string) => versions.restore(id), setInterval: (s: number) => versions.setInterval(s) },
      shortcuts: () => keys.rows(),
      palette: () => services.paletteItems(),
      colorScheme: { get: colorSchemeSetting, set: setColorSchemeSetting },
      open: (kind: string) => controller.open({ kind } as never),
    }
  }

  return () => {
    setWorkbookActions(null)
    disposables.reverse().forEach((d) => d.dispose())
    versions.dispose()
    views.dispose()
    protection.dispose()
    styles.dispose()
    themes.dispose()
    controller.dispose()
  }
}
