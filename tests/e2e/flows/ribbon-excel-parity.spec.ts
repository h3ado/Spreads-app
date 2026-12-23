import { expect, ribbonCommand, ribbonTab, test } from '../fixtures'
import { expectNotAvailable, groupsOnScreen } from './ribbon-excel'

/**
 * The ribbon's seven Excel tabs hold exactly Excel for Mac's buttons, in Excel's groups and order
 * (src/univer/ribbon-layout.ts, src/univer/ribbon-arrange.ts, src/xl). Excel for Mac shows no group
 * captions; ours are kept. The app's own buttons are on its own tabs after View.
 *
 * What each button does is checked tab by tab:
 *   ribbon-excel-home.spec.ts, -insert, -page-layout, -formulas, -data, -review, -view
 * (each has a table in its header: button → what the test asserts).
 *
 * Here: tab names and order; per tab the groups left to right and every button in reading order
 * (rows of Font, Alignment and Number; elsewhere column by column, top to bottom); the buttons
 * Excel has that are not built are greyed and say "Not available in Spreads yet"; nothing is
 * folded or in More at 2200 px; and every button the app had on those tabs is on one of its own.
 */

const TABS = ['Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View', 'Finance', 'Automate', 'Collaborate', 'Spreads', 'Developer', 'Help']

const FN = 'formula-ui.operation.insert-function'
const EXCEL: Record<string, Array<[caption: string, buttons: string[]]>> = {
  Home: [
    ['Clipboard', ['sheet.menu.paste', 'xl.cut', 'file-formats.ribbon.copy-as', 'ui.operation.activate-format-painter']],
    ['Font', [
      'sheet.command.set-range-font-family', 'sheet.command.set-range-fontsize', 'sheet.command.set-range-font-increase', 'sheet.command.set-range-font-decrease',
      'sheet.command.set-range-bold', 'sheet.command.set-range-italic', 'xl.underline', 'sheet.command.set-border-basic', 'sheet.command.set-background-color', 'sheet.command.set-range-text-color',
    ]],
    ['Alignment', [
      'xl.align.top', 'xl.align.middle', 'xl.align.bottom', 'sheet.command.set-text-rotation', 'sheet.command.set-text-wrap',
      'xl.align.left', 'xl.align.center', 'xl.align.right', 'xl.indent.decrease', 'xl.indent.increase', 'xl.merge',
    ]],
    ['Number', ['sheet.operation.open.numfmt.panel', 'xl.currency', 'sheet.command.numfmt.set.percent', 'xl.comma', 'sheet.command.numfmt.add.decimal.command', 'sheet.command.numfmt.subtract.decimal.command']],
    ['Styles', ['sheet.operation.open.conditional.formatting.panel', 'xl.format-as-table', 'workbook.menu.cell-styles']],
    ['Cells', ['xl.cells.insert', 'xl.cells.delete', 'xl.cells.format']],
    ['Editing', ['xl.autosum', 'xl.fill', 'xl.clear', 'xl.sort-filter', 'xl.find-select']],
    ['Add-ins', ['xl.addins']],
    ['Assistant', ['ai-assistant.toggle']],
  ],
  Insert: [
    ['Tables', ['sheet-data.pivot', 'xl.recommended-pivots', 'sheet.operation.open-table-selector']],
    ['Forms', ['xl.forms']],
    ['Illustrations', ['sheet.menu.image', 'objects.menu.shapes', 'xl.smartart', 'xl.screenshot']],
    ['Charts', [
      'xl.recommended-charts',
      'xl.chart.column', 'xl.chart.line', 'xl.chart.pie',
      'xl.chart.hierarchy', 'xl.chart.statistical', 'xl.chart.scatter',
      'xl.chart.waterfall', 'xl.chart.combo', 'xl.chart.map',
      'sheet-data.pivot-chart',
    ]],
    ['Sparklines', ['sheet-sparkline.ribbon']],
    ['Filters', ['dashboard.insert-slicer', 'dashboard.insert-timeline']],
    ['Links', ['sheet.operation.insert-hyper-link-toolbar']],
    ['Comments', ['sheet.operation.show-comment-modal']],
    ['Text', ['objects.insert-shape.textbox', 'print.header-footer', 'xl.wordart', 'xl.object']],
    ['Symbols', ['xl.equation', 'xl.symbol']],
  ],
  'Page Layout': [
    ['Themes', ['workbook.menu.themes', 'xl.theme-colors', 'xl.theme-fonts']],
    ['Page Setup', ['print.menu.margins', 'print.menu.orientation', 'print.menu.size', 'print.menu.area', 'print.menu.breaks', 'sheet.menu.worksheet-background-image', 'print.titles', 'print.page-setup']],
    ['Scale to Fit', ['print.menu.width', 'print.menu.height']],
    ['Gridlines', ['xl.gridlines-view', 'print.gridlines']],
    ['Headings', ['xl.headings-view', 'print.headings']],
  ],
  Formulas: [
    ['Function Library', ['xl.insert-function', 'xl.fx.autosum', 'xl.fx.recent', `${FN}.financial`, `${FN}.logical`, `${FN}.text`, `${FN}.date`, `${FN}.lookup`, `${FN}.math`, 'xl.fx.more']],
    ['Defined Names', ['sheet-audit.name-manager', 'sheet-audit.define-name', 'sheet-audit.use-in-formula', 'sheet-audit.create-names']],
    ['Formula Auditing', ['sheet-audit.trace-precedents', 'sheet-audit.trace-dependents', 'sheet-audit.menu.remove-arrows', 'sheet-audit.show-formulas', 'sheet-audit.menu.error-checking']],
    ['Calculation', ['sheet-audit.menu.calculation', 'sheet-audit.calculate-now', 'sheet-audit.calculate-sheet']],
  ],
  Data: [
    ['Get & Transform Data', ['connections.menu.get-data']],
    ['Queries & Connections', ['xl.refresh-all', 'xl.queries-connections', 'xl.connection-properties', 'links.edit-links']],
    ['Data Types', ['linked.convert-stocks', 'xl.data-type.currencies', 'linked.convert-geography']],
    ['Sort & Filter', ['xl.sort-asc', 'xl.sort-desc', 'sheet-tools.custom-sort', 'sheet.command.smart-toggle-filter', 'xl.filter-clear', 'xl.filter-reapply', 'sheet-tools.menu.filter']],
    ['Data Tools', ['sheet-tools.text-to-columns', 'sheet-tools.flash-fill', 'sheet-tools.remove-duplicates', 'sheet.menu.data-validation', 'sheet-tools.consolidate']],
    ['Forecast', ['sheet-whatif.menu']],
    ['Outline', ['sheet-tools.menu.group', 'sheet-tools.menu.ungroup', 'sheet-tools.subtotal', 'sheet-tools.show-detail', 'sheet-tools.hide-detail']],
    ['Analyze', ['sheet-analysis.data-analysis']],
  ],
  Review: [
    ['Proofing', ['xl.spelling', 'xl.thesaurus', 'xl.workbook-statistics']],
    ['Accessibility', ['a11y.check-accessibility']],
    ['Comments', ['workbook.review.sheet.operation.show-comment-modal', 'xl.comment.delete', 'xl.comment.previous', 'xl.comment.next', 'xl.comment.show-hide', 'workbook.review.sheet.operation.toggle-comment-panel']],
    ['Protect', ['workbook.protect-sheet', 'workbook.protect-workbook']],
    ['Read-Only', ['xl.read-only']],
    ['Ink', ['xl.hide-ink']],
  ],
  View: [
    ['Workbook Views', ['print.view.normal', 'print.view.break-preview', 'xl.view.page-layout', 'workbook.custom-views']],
    ['Show', ['xl.show.ruler', 'sheet.command.toggle-gridlines', 'xl.formula-bar', 'xl.show.headings']],
    ['Zoom', ['sheet.menu.zoom-ratio', 'xl.zoom-100', 'xl.zoom-selection']],
    ['Window', ['xl.new-window', 'xl.arrange-all', 'sheet.toolbar.sheet-frozen', 'xl.freeze-top-row', 'xl.freeze-first-column', 'xl.split', 'xl.window-hide', 'xl.window-unhide', 'xl.switch-windows']],
    ['Macros', ['xl.macros.view', 'xl.macros.record', 'xl.macros.relative']],
  ],
}

/** Excel's buttons that are not built yet: [tab, id, name]. */
const MISSING: Array<[tab: string, id: string, name: string]> = [
  ['Insert', 'xl.forms', 'Forms'], ['Insert', 'xl.smartart', 'SmartArt'], ['Insert', 'xl.object', 'Object'],
  ['Data', 'xl.data-type.currencies', 'Currencies'],
  ['Review', 'xl.spelling', 'Spelling'], ['Review', 'xl.thesaurus', 'Thesaurus'], ['Review', 'xl.hide-ink', 'Hide Ink'],
  ['View', 'xl.show.ruler', 'Ruler'], ['View', 'xl.arrange-all', 'Arrange All'], ['View', 'xl.split', 'Split'],
  ['View', 'xl.window-hide', 'Hide'], ['View', 'xl.window-unhide', 'Unhide'], ['View', 'xl.switch-windows', 'Switch Windows'],
]

/** Where each button that was on an Excel tab and is not Excel's went: tab → group caption → buttons. */
const MOVED: Record<string, Array<[caption: string, buttons: string[]]>> = {
  Automate: [
    ['Queries', ['query.open-panel', 'query.from-table', 'query.from-connection', 'query.clean-by-example', 'query.edit', 'query.refresh-all', 'connections.open-panel', 'connections.refresh-all']],
    ['Data Model', ['sheet-data.open-panel', 'sheet-data.relationships', 'sheet-data.import']],
    ['PivotTable Analyze', ['sheet-data.menu.pivot-calc', 'sheet-data.pivot-refresh', 'sheet-data.refresh-all', 'sheet-data.pivot-auto-refresh']],
    ['Data Types', ['linked.refresh', 'linked.data-selector']],
    ['Data Tools', ['sheet.menu.sheets-sort', 'sheet-tools.flash-fill-preview', 'suggestions.add-totals-row', 'sheet-whatif.forecast-sheet', 'sheet-analysis.solver']],
    ['Automate', ['schedules.open', 'alerts.open']],
    ['In-Cell', ['data-validation.command.insert-quick-rule', 'sheet.menu.quick-dropdown', 'sheet.menu.quick-date', 'sheet.command.add-data-bar-conditional-rule', 'sheet.command.add-icon-set-conditional-rule']],
    ['Controls', ['objects.menu.controls', 'objects.insert-linked-picture']],
    ['Dashboard', ['dashboard.toggle-mode', 'dashboard.settings', 'dashboard.share', 'dashboard.menu.arrange', 'dashboard.mark-input', 'dashboard.unmark-input']],
    ['Notebook', ['notebook.toggle']],
  ],
  Collaborate: [
    ['Share', ['collab.open-share', 'collab.open-shared']],
    ['Protect', ['workbook.allow-edit-ranges', 'workbook.lock-cell', 'sheet.command.add-range-protection-from-toolbar']],
    ['History', ['history.open-cell', 'history.show-changes', 'undo-history.open']],
    ['Branches', ['branches.new', 'branches.switch', 'branches.compare', 'branches.merge', 'branches.manage']],
    ['Sign-Off', ['audit-trail.sign-off', 'audit-trail.open']],
    ['Compare', ['compare.open']],
    ['Tests', ['checks.open-panel']],
  ],
  Spreads: [
    ['Edit', ['univer.command.undo', 'univer.command.redo', 'sheet.command.set-range-stroke', 'sheet.command.set-shrink-to-fit']],
    ['Assistant', ['ai-assistant.actions']],
    ['AI Review', ['ai-assistant.explain-number', 'ai-assistant.audit-model']],
    ['Formula Tools', ['sheet-audit.evaluate-formula', 'sheet-audit.watch-window', 'sheet-audit.trace-number', 'sheet-audit.model-map', 'sheet-audit.apply-names', 'sheets-formula-ui.operation.calculation-options']],
    ['Suggestions', ['suggestions.toggle']],
    ['Print', ['print.open-preview', 'print.export-pdf', 'print.menu.scale']],
    ['Appearance', ['workbook.menu.scheme', 'base-ui.operation.toggle-fullscreen']],
  ],
}

test('tabs are named and ordered as in Excel, with the app\'s own tabs after them', async ({ app: page }) => {
  const tabs = (await page.locator('[data-u-comp=ribbon-header-menu] [role=tab]').allTextContents()).map((t) => t.trim())
  expect(tabs).toEqual(TABS)
})

for (const [tab, groups] of [...Object.entries(EXCEL), ...Object.entries(MOVED)]) {
  test(`${tab}: exactly these groups and buttons, in this order`, async ({ app: page }) => {
    await ribbonTab(page, tab)
    await expect.poll(async () => (await groupsOnScreen(page)).map((g) => g.caption)).toEqual(groups.map(([caption]) => caption))
    await expect.poll(() => groupsOnScreen(page)).toEqual(groups.map(([caption, buttons]) => ({ caption, buttons })))
    // Nothing is folded away or pushed into More at this width.
    await expect(page.locator('[data-u-comp=ribbon-overflow]').filter({ visible: true })).toHaveCount(0)
    await expect(page.locator('.sa-fit-button')).toHaveCount(0)
    // Every button has a drawing.
    for (const id of groups.flatMap(([, buttons]) => buttons)) {
      const control = ribbonCommand(page, id)
      const field = await control.locator('input, [data-u-comp=select]').count()
      if (!field && !/font-family|fontsize|numfmt\.panel|zoom-ratio|scenarios\.select/.test(id)) await expect(control.locator('svg').first(), `${id} has an icon`).toBeVisible()
    }
  })
}

test('Excel buttons that are not built yet are greyed and say so', async ({ app: page }) => {
  for (const [tab, id, name] of MISSING) {
    await ribbonTab(page, tab)
    await expectNotAvailable(page, id, name)
  }
  // The greyed button answers the pointer with its tooltip.
  await ribbonTab(page, 'Review')
  await ribbonCommand(page, 'xl.spelling').hover({ force: true })
  await expect(page.getByRole('tooltip').filter({ hasText: 'Spelling: Not available in Spreads yet' })).toBeVisible()
})

test('every button moved off an Excel tab is in the command search', async ({ app: page }) => {
  const ids = Object.values(MOVED).flatMap((groups) => groups.flatMap(([, buttons]) => buttons))
  const listed = await page.evaluate(() => (window as unknown as { __workbook: { palette(): Array<{ id: string; title: string; detail?: string }> } }).__workbook.palette().map((item) => `${item.id} ${item.title} ${item.detail ?? ''}`))
  // A dropdown is in the search through its entries (their path names it); a button through its command.
  const titles: Record<string, string> = {
    'sheet-data.menu.pivot-calc': 'Fields, Items', 'sheet.menu.sheets-sort': 'Sort', 'objects.menu.controls': 'Controls', 'dashboard.menu.arrange': 'Arrange', 'ai-assistant.actions': 'AI actions',
    'print.menu.scale': 'Scale', 'workbook.menu.scheme': 'Appearance', 'sheet.menu.quick-date': 'Date',
  }
  // Univer's quick Dropdown rule has never been in the search (its two entries carry no command of their own); it is on the ribbon.
  for (const id of ids.filter((id) => id !== 'sheet.menu.quick-dropdown')) {
    const found = id in titles ? listed.some((line) => line.includes(titles[id])) : listed.some((line) => line.startsWith(`cmd:${id}:`))
    expect(found, `${id} is in the command search`).toBe(true)
  }
})
