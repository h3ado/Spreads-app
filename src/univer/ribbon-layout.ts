/**
 * The Excel-style ribbon (Customise → Ribbon style → Excel): which buttons are large (icon on
 * top, short name under it), which are small (stacked up to three high, icon with the name
 * beside it, or the icon alone for standard formatting buttons such as Bold or Borders), the
 * short names, the group captions and the group order.
 *
 * Univer draws it: this is its 'grid' ribbon type, steered by a MenuConfig (overrides keyed by
 * menu item id or group key). Univer's grid has two rows, so its `gridLayout` here only says
 * large or small, label or not, and width; where each button sits (three rows, like Excel) is
 * CSS generated below (`ribbonCss`), one rule per group and button, plus the group captions.
 * The fixed sizes and the label wrapping are in src/univer/ribbon-excel.css.
 *
 * Pure data and functions, checked in tests/univer/ribbon-layout.test.ts.
 */

/** Large (full height, icon above the name), Small with its name, or small Icon only. */
export type ItemSize = 'L' | 'S' | 'I'

export interface RibbonCell {
  id: string
  size: ItemSize
  /** Short name shown on the ribbon (Univer's own title is used when there is none). */
  title?: string
  /** Columns taken (row layouts only). */
  span?: number
  /** Width in pixels (fields such as the font list). */
  width?: number
  minWidth?: number
  /** Icon for an item that has none (registered in src/univer/extra-icons.ts). */
  icon?: string
}

/** A large cell, or a stack of one to three small cells (top first). */
export type RibbonColumn = RibbonCell | RibbonCell[]

export interface RibbonGroupSpec {
  /** Univer's group key, e.g. `ribbon.start.history`. */
  key: string
  /** Caption under the group, as in Excel ("Clipboard", "Font", …). */
  caption: string
  order: number
  /** Laid out column by column (most groups)… */
  columns?: RibbonColumn[]
  /** …or row by row: two or three rows of small cells (Font, Alignment, Number). */
  rows?: RibbonCell[][]
  /**
   * The group's icon in the icon kit (src/icons): set for groups whose buttons the kit draws.
   * Their large buttons get the kit's 32 px drawing and no tint, and the group folded into one
   * button ("Number ▾") shows this icon at 32 px.
   */
  icon?: string
}

export interface RibbonTabSpec {
  key: string
  groups: RibbonGroupSpec[]
}

/** Univer's IRibbonGridLayout (kept structural so this file has no Univer import). */
export interface GridLayout {
  row: number
  column: number
  rowSpan?: number
  columnSpan?: number
  showLabel?: boolean
  width?: number
  minWidth?: number
  iconSize?: number
}

export interface MenuItemOverride {
  order?: number
  title?: string
  icon?: string
  gridLayout?: GridLayout
}

/** Where a cell sits in its group's grid (1-based, like CSS grid lines). */
export interface CellPlace {
  row: number
  column: number
  rowSpan: number
  columnSpan: number
}

/** Rows in a group: large buttons span all of them. */
export const RIBBON_ROWS = 3

const L = (id: string, title?: string, extra: Partial<RibbonCell> = {}): RibbonCell => ({ id, size: 'L', title, ...extra })
const S = (id: string, title?: string, extra: Partial<RibbonCell> = {}): RibbonCell => ({ id, size: 'S', title, ...extra })
const I = (id: string, extra: Partial<RibbonCell> = {}): RibbonCell => ({ id, size: 'I', ...extra })

/**
 * Small buttons that stay icon-only, as in Excel: text formatting, colours, borders,
 * alignment and number-format steps. Everything else on the Excel ribbon shows its name.
 */
export const ICON_ONLY_ALLOWED: ReadonlySet<string> = new Set([
  'univer.command.undo',
  'univer.command.redo',
  'sheet.command.set-range-bold',
  'sheet.command.set-range-italic',
  'sheet.command.set-range-underline',
  'sheet.command.set-range-stroke',
  'sheet.command.set-range-font-increase',
  'sheet.command.set-range-font-decrease',
  'sheet.command.set-border-basic',
  'sheet.command.set-background-color',
  'sheet.command.set-range-text-color',
  'xl.align.top',
  'xl.align.middle',
  'xl.align.bottom',
  'xl.align.left',
  'xl.align.center',
  'xl.align.right',
  'sheet.command.set-text-rotation',
  'sheet.command.set-shrink-to-fit',
  'xl.comma',
  'sheet.command.numfmt.set.percent',
  'sheet.command.numfmt.set.currency',
  'sheet.command.numfmt.add.decimal.command',
  'sheet.command.numfmt.subtract.decimal.command',
])

/** Fields that show their value instead of a name (font, size, number format). */
export const FIELDS: ReadonlySet<string> = new Set([
  'sheet.command.set-range-font-family',
  'sheet.command.set-range-fontsize',
  'sheet.operation.open.numfmt.panel',
])

export const EXCEL_RIBBON: RibbonTabSpec[] = [
  {
    // Home (Univer's key is still `ribbon.start`), in Excel's order; the app's Assistant group is last.
    key: 'ribbon.start',
    groups: [
      { key: 'ribbon.start.history', caption: 'Clipboard', order: 0, icon: 'DocPasteOptionsIcon', columns: [
        L('sheet.menu.paste', 'Paste'),
        [S('xl.cut', 'Cut'), S('file-formats.ribbon.copy-as', 'Copy', { icon: 'CopyDoubleIcon' }), S('ui.operation.activate-format-painter', 'Format Painter')],
        // Excel keeps Undo and Redo in the title bar; here they close the group (and are on the file bar).
        [I('univer.command.undo'), I('univer.command.redo')],
      ] },
      { key: 'ribbon.start.format', caption: 'Font', order: 1, icon: 'group-font', rows: [
        [
          { id: 'sheet.command.set-range-font-family', size: 'I', span: 4, width: 150, minWidth: 120 },
          { id: 'sheet.command.set-range-fontsize', size: 'I', span: 2, width: 64 },
          I('sheet.command.set-range-font-increase'),
          I('sheet.command.set-range-font-decrease'),
        ],
        [
          I('sheet.command.set-range-bold'), I('sheet.command.set-range-italic'), I('sheet.command.set-range-underline'), I('sheet.command.set-range-stroke'),
          I('sheet.command.set-border-basic', { span: 2 }), I('sheet.command.set-background-color'), I('sheet.command.set-range-text-color'),
        ],
      ] },
      // Excel's two rows: vertical alignment, orientation and wrap above; horizontal alignment and merge below.
      { key: 'ribbon.start.layout', caption: 'Alignment', order: 2, icon: 'group-alignment', rows: [
        [I('xl.align.top'), I('xl.align.middle'), I('xl.align.bottom'), I('sheet.command.set-text-rotation'), S('sheet.command.set-text-wrap', 'Wrap Text')],
        [I('xl.align.left'), I('xl.align.center'), I('xl.align.right'), I('sheet.command.set-shrink-to-fit'), S('sheet.command.add-worksheet-merge', 'Merge')],
      ] },
      { key: 'ribbon.start.number', caption: 'Number', order: 3, icon: 'group-number', rows: [
        [{ id: 'sheet.operation.open.numfmt.panel', size: 'I', span: 5, width: 132 }],
        [I('sheet.command.numfmt.set.currency'), I('sheet.command.numfmt.set.percent'), I('xl.comma'), I('sheet.command.numfmt.add.decimal.command'), I('sheet.command.numfmt.subtract.decimal.command')],
      ] },
      { key: 'ribbon.start.styles', caption: 'Styles', order: 4, icon: 'wb-styles-icon', columns: [
        L('sheet.operation.open.conditional.formatting.panel', 'Conditional Formatting'),
        L('xl.format-as-table', 'Format as Table'),
        L('workbook.menu.cell-styles', 'Cell Styles'),
      ] },
      { key: 'ribbon.start.cells', caption: 'Cells', order: 5, icon: 'xl-insert-cells-icon', columns: [L('xl.cells.insert', 'Insert'), L('xl.cells.delete', 'Delete'), L('xl.cells.format', 'Format')] },
      { key: 'ribbon.start.editing', caption: 'Editing', order: 6, icon: 'xl-find-select-icon', columns: [
        [S('xl.autosum', 'AutoSum'), S('xl.fill', 'Fill'), S('xl.clear', 'Clear')],
        L('xl.sort-filter', 'Sort & Filter'),
        L('xl.find-select', 'Find & Select'),
      ] },
      { key: 'ribbon.start.addins', caption: 'Add-ins', order: 7, icon: 'plugins-manager-icon', columns: [L('xl.addins', 'Add-ins')] },
      { key: 'ribbon.start.assistant', caption: 'Assistant', order: 8, icon: 'ai-assistant-icon', columns: [L('ai-assistant.toggle', 'Assistant'), L('ai-assistant.actions', 'AI Actions', { icon: 'ai-actions-icon' })] },
    ],
  },
  {
    // Excel's order (Tables, Illustrations, Charts, Sparklines, Filters, Links, Comments, Text), then the app's own groups.
    key: 'ribbon.insert',
    groups: [
      { key: 'ribbon.insert.tables', caption: 'Tables', order: 0, icon: 'sheet-data-pivot-icon', columns: [L('sheet-data.pivot', 'PivotTable'), L('sheet.operation.open-table-selector', 'Table')] },
      { key: 'ribbon.insert.illustrations', caption: 'Illustrations', order: 0.2, icon: 'objects-shapes-icon', columns: [
        L('sheet.menu.image', 'Pictures'),
        L('objects.menu.shapes', 'Shapes'),
        [S('objects.insert-linked-picture', 'Linked Picture')],
      ] },
      { key: 'ribbon.insert.charts', caption: 'Charts', order: 0.4, icon: 'sheet-chart-icon', columns: [
        L('xl.recommended-charts', 'Recommended Charts'),
        L('sheet-chart.ribbon', 'Charts'),
        L('sheet-data.pivot-chart', 'PivotChart'),
      ] },
      { key: 'ribbon.insert.sparklines', caption: 'Sparklines', order: 0.5, icon: 'sheet-sparkline-icon', columns: [L('sheet-sparkline.ribbon', 'Sparklines', { icon: 'sheet-sparkline-icon' })] },
      { key: 'ribbon.insert.filters', caption: 'Filters', order: 0.6, icon: 'dashboard-slicer-icon', columns: [L('dashboard.insert-slicer', 'Slicer'), L('dashboard.insert-timeline', 'Timeline')] },
      // Univer's own Insert group, left with the link button.
      { key: 'ribbon.insert.media', caption: 'Links', order: 0.7, icon: 'LinkIcon', columns: [L('sheet.operation.insert-hyper-link-toolbar', 'Link')] },
      { key: 'ribbon.insert.comments', caption: 'Comments', order: 0.8, icon: 'wb-comment-add-icon', columns: [
        L('sheet.operation.show-comment-modal', 'New Comment', { icon: 'wb-comment-add-icon' }),
      ] },
      { key: 'ribbon.insert.text', caption: 'Text', order: 0.9, icon: 'objects-textbox-icon', columns: [L('objects.insert-shape.textbox', 'Text Box'), L('print.header-footer', 'Header & Footer')] },
      { key: 'ribbon.insert.controls', caption: 'Controls', order: 1.5, icon: 'objects-controls-icon', columns: [L('objects.menu.controls', 'Controls')] },
      { key: 'ribbon.insert.cell', caption: 'In-Cell', order: 2, icon: 'DataBarIcon', columns: [
        [S('data-validation.command.insert-quick-rule', 'Checkbox'), S('sheet.menu.quick-dropdown', 'Dropdown'), S('sheet.menu.quick-date', 'Date')],
        [S('sheet.command.add-data-bar-conditional-rule', 'Data Bar'), S('sheet.command.add-icon-set-conditional-rule', 'Icon Set')],
      ] },
      { key: 'ribbon.insert.pivot-analyze', caption: 'PivotTable Analyze', order: 2.5, icon: 'sheet-data-calc-field-icon', columns: [
        [S('sheet-data.menu.pivot-calc', 'Fields, Items & Sets'), S('sheet-data.pivot-refresh', 'Refresh'), S('sheet-data.refresh-all', 'Refresh Pivots')],
        [S('sheet-data.pivot-auto-refresh', 'Auto Refresh')],
      ] },
    ],
  },
  {
    key: 'ribbon.pageLayout',
    groups: [
      { key: 'ribbon.pageLayout.themes', caption: 'Themes', order: 0, icon: 'wb-themes-icon', columns: [L('workbook.menu.themes', 'Themes')] },
      { key: 'ribbon.pageLayout.setup', caption: 'Page Setup', order: 1, icon: 'print-margins-icon', columns: [
        L('print.menu.margins', 'Margins'), L('print.menu.orientation', 'Orientation'), L('print.menu.size', 'Size'), L('print.menu.area', 'Print Area'), L('print.menu.breaks', 'Breaks'),
        L('sheet.menu.worksheet-background-image', 'Background', { icon: 'xl-background-icon' }),
        L('print.titles', 'Print Titles'),
        [S('print.page-setup', 'Page Setup', { icon: 'print-setup-icon' })],
      ] },
      { key: 'ribbon.pageLayout.scale', caption: 'Scale to Fit', order: 2, icon: 'print-scale-icon', columns: [[S('print.menu.width', 'Width', { icon: 'print-width-icon' }), S('print.menu.height', 'Height', { icon: 'print-height-icon' }), S('print.menu.scale', 'Scale')]] },
      // Excel's View and Print ticks for gridlines and headings (showing or hiding the headings on screen is not built yet).
      { key: 'ribbon.pageLayout.options', caption: 'Sheet Options', order: 3, icon: 'print-grid-icon', columns: [[S('xl.gridlines-view', 'View Gridlines'), S('print.gridlines', 'Print Gridlines'), S('print.headings', 'Print Headings')]] },
      { key: 'ribbon.pageLayout.view', caption: 'Print', order: 4, icon: 'print-icon', columns: [L('print.view.break-preview', 'Page Break Preview'), L('print.open-preview', 'Print…'), L('print.export-pdf', 'Export PDF…')] },
    ],
  },
  {
    key: 'ribbon.formulas',
    groups: [
      { key: 'ribbon.formulas.basic', caption: 'Function Library', order: 0, icon: 'FunctionIcon', columns: [
        L('xl.insert-function', 'Insert Function'),
        L('xl.fx.autosum', 'AutoSum'),
        L('formula-ui.operation.insert-function.common', 'Common Functions'),
        L('formula-ui.operation.insert-function.financial', 'Financial'),
        L('formula-ui.operation.insert-function.logical', 'Logical'),
        L('formula-ui.operation.insert-function.text', 'Text'),
        L('formula-ui.operation.insert-function.date', 'Date & Time'),
        L('formula-ui.operation.insert-function.lookup', 'Lookup & Reference'),
        L('formula-ui.operation.insert-function.math', 'Math & Trig'),
        [S('formula-ui.operation.insert-function.statistical', 'Statistical'), S('formula-ui.operation.insert-function.engineering', 'Engineering'), S('formula-ui.operation.insert-function.information', 'Information')],
        [S('formula-ui.operation.insert-function.database', 'Database')],
      ] },
      { key: 'ribbon.formulas.names', caption: 'Defined Names', order: 1, icon: 'sheet-audit-icon-names', columns: [
        L('sheet-audit.name-manager', 'Name Manager'),
        [S('sheet-audit.define-name', 'Define Name'), S('sheet-audit.use-in-formula', 'Use in Formula'), S('sheet-audit.create-names', 'Create from Selection')],
        [S('sheet-audit.apply-names', 'Apply Names')],
      ] },
      { key: 'ribbon.formulas.auditing', caption: 'Formula Auditing', order: 2, icon: 'sheet-audit-icon-watch', columns: [
        [S('sheet-audit.trace-precedents', 'Trace Precedents'), S('sheet-audit.trace-dependents', 'Trace Dependents'), S('sheet-audit.menu.remove-arrows', 'Remove Arrows')],
        L('sheet-audit.show-formulas', 'Show Formulas'),
        L('sheet-audit.menu.error-checking', 'Error Checking'),
        // Not on Excel for Mac's ribbon: the app's other audit tools, as small buttons after Excel's.
        [S('sheet-audit.evaluate-formula', 'Evaluate Formula'), S('sheet-audit.watch-window', 'Watch Window'), S('sheet-audit.trace-number', 'Trace Number')],
        L('finance.model-check', 'Model Check'),
        [S('sheet-audit.model-map', 'Model Map')],
      ] },
      // Model review with Claude (src/ai/index.ts, src/ai/review).
      { key: 'ribbon.formulas.ai', caption: 'AI Review', order: 5, icon: 'ai-audit-model-icon', columns: [
        L('ai-assistant.explain-number', 'Explain Number'),
        L('ai-assistant.audit-model', 'Audit Model'),
      ] },
      { key: 'ribbon.formulas.calculation', caption: 'Calculation', order: 4, icon: 'sheet-audit-icon-calc', columns: [
        L('sheet-audit.menu.calculation', 'Calculation Options'),
        [S('sheet-audit.calculate-now', 'Calculate Now'), S('sheet-audit.calculate-sheet', 'Calculate Sheet'), S('sheets-formula-ui.operation.calculation-options', 'Engine Settings')],
      ] },
    ],
  },
  {
    // Excel's order; the app's data model and automation buttons are the last two groups (big data sheets: Developer).
    key: 'ribbon.data',
    groups: [
      { key: 'ribbon.data.connections', caption: 'Get & Transform Data', order: 0, icon: 'connections-icon-get', columns: [
        L('connections.menu.get-data', 'Get Data'),
        [S('query.from-table', 'From Table/Range'), S('query.from-connection', 'From Connection'), S('query.clean-by-example', 'Clean by Example')],
      ] },
      { key: 'ribbon.data.queries', caption: 'Queries & Connections', order: 1, icon: 'connections-icon-refresh', columns: [
        L('connections.refresh-all', 'Refresh All'),
        [S('query.open-panel', 'Queries'), S('connections.open-panel', 'Connections'), S('links.edit-links', 'Workbook Links')],
        [S('query.edit', 'Edit Query'), S('query.refresh-all', 'Refresh Queries')],
      ] },
      { key: 'ribbon.data.linked', caption: 'Data Types', order: 2, icon: 'linked-icon-stocks', columns: [
        [S('linked.convert-stocks', 'Stocks'), S('linked.convert-geography', 'Geography'), S('linked.refresh', 'Refresh Types')],
        [S('linked.data-selector', 'Data Selector', { icon: 'linked-selector-icon' })],
      ] },
      { key: 'ribbon.data.organization', caption: 'Sort & Filter', order: 3, icon: 'AscendingIcon', columns: [
        [S('xl.sort-asc', 'Sort A to Z'), S('xl.sort-desc', 'Sort Z to A'), S('sheet-tools.custom-sort', 'Custom Sort')],
        L('sheet.menu.sheets-sort', 'Sort'), L('sheet.command.smart-toggle-filter', 'Filter'),
        [S('xl.filter-clear', 'Clear'), S('xl.filter-reapply', 'Reapply'), S('sheet-tools.menu.filter', 'Advanced')],
      ] },
      { key: 'ribbon.data.tools', caption: 'Data Tools', order: 4, icon: 'sheet-tools-icon-split', columns: [
        [S('sheet-tools.text-to-columns', 'Text to Columns'), S('sheet-tools.flash-fill', 'Flash Fill'), S('sheet-tools.remove-duplicates', 'Remove Duplicates')],
        [S('sheet.menu.data-validation', 'Data Validation'), S('sheet-tools.consolidate', 'Consolidate'), S('sheet-tools.flash-fill-preview', 'Fill Preview')],
        [S('suggestions.add-totals-row', 'Totals Row', { icon: 'suggest-totals-icon' })],
      ] },
      { key: 'ribbon.data.analysis', caption: 'Forecast', order: 5, icon: 'sheet-whatif-icon', columns: [
        [S('sheet-whatif.menu', 'What-If Analysis'), S('sheet-whatif.forecast-sheet', 'Forecast Sheet')],
      ] },
      { key: 'ribbon.data.outline', caption: 'Outline', order: 6, icon: 'sheet-tools-icon-group', columns: [
        [S('sheet-tools.menu.group', 'Group'), S('sheet-tools.menu.ungroup', 'Ungroup'), S('sheet-tools.subtotal', 'Subtotal')],
        [S('sheet-tools.show-detail', 'Show Detail'), S('sheet-tools.hide-detail', 'Hide Detail')],
      ] },
      { key: 'ribbon.data.analyze', caption: 'Analyze', order: 7, icon: 'sheet-analysis-data-icon', columns: [[S('sheet-analysis.data-analysis', 'Data Analysis'), S('sheet-analysis.solver', 'Solver')]] },
      { key: 'ribbon.data.model', caption: 'Data Model', order: 8, icon: 'sheet-data-icon', columns: [
        [S('sheet-data.open-panel', 'Data Tables'), S('sheet-data.relationships', 'Relationships'), S('sheet-data.import', 'Import File')],
      ] },
      { key: 'ribbon.data.automate', caption: 'Automate', order: 9, icon: 'schedules-icon', columns: [[S('schedules.open', 'Schedules'), S('alerts.open', 'Alerts')]] },
    ],
  },
  {
    // Excel's order (Workbook Views, Show, Zoom, Window, Macros), then the app's own groups.
    key: 'ribbon.view',
    groups: [
      { key: 'ribbon.view.workbook-views', caption: 'Workbook Views', order: 0, icon: 'wb-views-icon', columns: [L('print.view.normal', 'Normal'), L('print.view.break-preview', 'Page Break Preview'), L('workbook.custom-views', 'Custom Views')] },
      { key: 'ribbon.view.Visibility', caption: 'Show', order: 1, icon: 'HideGridlinesIcon', columns: [[S('sheet.command.toggle-gridlines', 'Gridlines'), S('xl.formula-bar', 'Formula Bar')]] },
      { key: 'ribbon.view.zoom', caption: 'Zoom', order: 2, icon: 'ZoomInIcon', columns: [L('sheet.menu.zoom-ratio', 'Zoom'), L('xl.zoom-100', 'Zoom to 100%')] },
      { key: 'ribbon.view.display', caption: 'Window', order: 3, icon: 'FreezeToSelectedIcon', columns: [
        L('sheet.toolbar.sheet-frozen', 'Freeze Panes'),
        [S('xl.freeze-top-row', 'Freeze Top Row'), S('xl.freeze-first-column', 'Freeze First Column')],
      ] },
      { key: 'ribbon.view.macros', caption: 'Macros', order: 4, icon: 'scripts-macros-icon', columns: [
        L('xl.macros.view', 'Macros', { icon: 'scripts-macros-icon' }),
        [S('xl.macros.record', 'Record Macro'), S('xl.macros.relative', 'Relative References')],
      ] },
      { key: 'ribbon.view.suggestions', caption: 'Suggestions', order: 5, icon: 'suggest-icon', columns: [L('suggestions.toggle', 'Suggestions')] },
      { key: 'ribbon.view.dashboard', caption: 'Dashboard', order: 6, icon: 'dashboard-mode-icon', columns: [
        L('dashboard.toggle-mode', 'Dashboard Mode'),
        [S('dashboard.settings', 'Settings'), S('dashboard.share', 'Share'), S('dashboard.menu.arrange', 'Arrange')],
        [S('dashboard.mark-input', 'Mark Input Cells'), S('dashboard.unmark-input', 'Unmark Input')],
      ] },
      { key: 'ribbon.view.notebook', caption: 'Notebook', order: 7, icon: 'notebook-icon', columns: [L('notebook.toggle', 'Notebook')] },
      { key: 'ribbon.view.appearance', caption: 'Appearance', order: 8, icon: 'wb-scheme-icon', columns: [L('workbook.menu.scheme', 'Appearance'), [S('base-ui.operation.toggle-fullscreen', 'Full Screen')]] },
    ],
  },
  {
    key: 'ribbon.finance',
    groups: [
      { key: 'ribbon.finance.market', caption: 'Market Data', order: 0, icon: 'finance-icon-market', columns: [L('finance.menu.refresh', 'Refresh Data'), L('finance.market-data', 'Market Data…')] },
      { key: 'ribbon.finance.audit', caption: 'Model', order: 1, icon: 'finance-icon-check', columns: [L('finance.model-check', 'Model Check'), L('finance.integrity-status', 'Check Model'), [S('finance.colour-by-type', 'Colour by Type'), S('finance.menu.model', 'Model')]] },
      { key: 'ribbon.finance.circularity', caption: 'Circularity', order: 1.2, icon: 'finance-icon-circularity', columns: [L('finance.circularity.panel', 'Circularity'), [S('finance.circularity.interest', 'Average Interest…'), S('finance.circularity.toggle-breaker', 'Toggle Breaker')]] },
      { key: 'ribbon.finance.timeline', caption: 'Timeline', order: 1.5, icon: 'finance-icon-timeline', columns: [L('finance.timeline.insert', 'Insert Timeline'), L('finance.timeline.edit', 'Edit Timeline')] },
      { key: 'ribbon.finance.scenarios', caption: 'Scenarios', order: 2, icon: 'finance-icon-scenarios', columns: [
        [S('finance.scenarios.select', 'Scenario', { width: 132, minWidth: 110 }), S('finance.scenarios.manager', 'Scenarios…')],
        [S('finance.scenarios.compare', 'Compare'), S('finance.scenarios.tornado', 'Tornado…'), S('finance.scenarios.grid', 'Sensitivity Grid…')],
      ] },
      { key: 'ribbon.finance.bank', caption: 'Bank', order: 2.5, icon: 'bank-icon-import', columns: [
        L('bank.import', 'Import Bank File'),
        [S('bank.learn', 'Learn Categories'), S('bank.reconcile', 'Reconcile'), S('bank.duplicates', 'Duplicates')],
        [S('bank.rules', 'Category Rules')],
      ] },
      { key: 'ribbon.finance.analysis', caption: 'Analysis', order: 2.7, icon: 'variance-icon', columns: [L('finance.variance.open', 'Variance Analysis'), [S('finance.variance.commentary', 'AI Commentary')]] },
      { key: 'ribbon.finance.planning', caption: 'Planning', order: 2.8, icon: 'budget-icon', columns: [L('finance.budget.menu', 'Budget'), L('finance.rolling.menu', 'Rolling Forecast')] },
      { key: 'ribbon.finance.templates', caption: 'Templates', order: 3, icon: 'finance-icon-template', columns: [L('finance.menu.build', 'Build Model'), L('finance.menu.templates', 'Templates')] },
      { key: 'ribbon.finance.number', caption: 'Number Format', order: 4, icon: 'finance-icon-format-accounting', columns: [
        [S('finance.format.accounting', 'Accounting $'), S('finance.format.accounting-plain', 'Accounting'), S('finance.format.percent', 'Percent 0.0%')],
        [S('finance.format.thousands', 'Thousands (K)'), S('finance.format.millions', 'Millions (M)'), S('finance.format.multiple', 'Multiple (x)')],
        [S('finance.format.negative-parens', 'Negatives (1,234)'), S('finance.menu.format-presets', 'More Formats'), S('finance.presentation-style', 'Presentation Style')],
      ] },
    ],
  },
  {
    key: 'ribbon.review',
    groups: [
      { key: 'ribbon.review.accessibility', caption: 'Accessibility', order: 0, icon: 'a11y-check-icon', columns: [L('a11y.check-accessibility', 'Check Accessibility')] },
      { key: 'ribbon.review.comments', caption: 'Comments', order: 1, icon: 'wb-comment-show-icon', columns: [L('workbook.review.sheet.operation.show-comment-modal', 'New Comment'), L('workbook.review.sheet.operation.toggle-comment-panel', 'Show Comments')] },
      { key: 'ribbon.review.protect', caption: 'Protect', order: 2, icon: 'wb-lock-icon', columns: [
        L('workbook.protect-sheet', 'Protect Sheet'), L('workbook.protect-workbook', 'Protect Workbook'),
        [S('workbook.allow-edit-ranges', 'Allow Edit Ranges'), S('workbook.lock-cell', 'Lock Cell'), S('sheet.command.add-range-protection-from-toolbar', 'Protect Range')],
      ] },
      { key: 'ribbon.review.compare', caption: 'Compare', order: 3, icon: 'compare-workbooks-icon', columns: [L('compare.open', 'Compare Workbooks')] },
      { key: 'ribbon.review.tests', caption: 'Tests', order: 4, icon: 'checks-tests-icon', columns: [L('checks.open-panel', 'Spreadsheet Tests')] },
      { key: 'ribbon.review.collab', caption: 'Share', order: 5, icon: 'collab-share-icon', columns: [L('collab.open-share', 'Share…'), L('collab.open-shared', 'Open Shared…')] },
      { key: 'ribbon.review.history', caption: 'History', order: 6, icon: 'history-changes-icon', columns: [L('history.open-cell', 'Cell History'), L('history.show-changes', 'Show Changes'), L('undo-history.open', 'Undo History')] },
      { key: 'ribbon.review.branches', caption: 'Branches', order: 7, icon: 'branches-switch-icon', columns: [
        L('branches.new', 'New Branch'), L('branches.switch', 'Switch Branch'),
        [S('branches.compare', 'Compare with Main'), S('branches.merge', 'Merge into Main'), S('branches.manage', 'Manage Branches')],
      ] },
      { key: 'ribbon.review.signoff', caption: 'Sign-Off', order: 8, icon: 'audit-signoff-icon', columns: [L('audit-trail.sign-off', 'Sign Off'), L('audit-trail.open', 'Audit Trail')] },
    ],
  },
  {
    key: 'ribbon.developer',
    groups: [
      { key: 'ribbon.developer.code', caption: 'Code', order: 1, icon: 'scripts-editor-icon', columns: [
        L('scripts.open-editor', 'Scripts'), L('scripts.run', 'Run Script'),
        [S('scripts.record-macro', 'Record Macro'), S('scripts.stop-recording', 'Stop Recording'), S('scripts.toggle-relative-references', 'Relative References')],
        L('scripts.menu.macros', 'Macros'),
      ] },
      // Controls first, as before (the script editor panel covers Univer's side panels while open).
      { key: 'ribbon.developer.controls', caption: 'Controls', order: 0, icon: 'objects-format-icon', columns: [L('objects.menu.controls.developer', 'Insert'), L('objects.format-panel', 'Properties')] },
      { key: 'ribbon.developer.plugins', caption: 'Plugins', order: 2, icon: 'plugins-manager-icon', columns: [L('plugins.menu', 'Plugins')] },
      // Big data sheets (they were on Data). Before Code, like Controls: the script editor covers the side panels.
      { key: 'ribbon.developer.data', caption: 'Data Sheets', order: 0.5, icon: 'sheet-data-icon', columns: [[S('bigsheet.open-file', 'Open Data Sheet'), S('bigsheet.convert-table', 'To Data Sheet'), S('bigsheet.export-parquet', 'Export Parquet')]] },
    ],
  },
  {
    key: 'ribbon.help',
    groups: [
      { key: 'ribbon.help.help', caption: 'Help', order: 0, icon: 'group-help', columns: [
        L('workbook.palette', 'Command Palette'), L('workbook.shortcuts', 'Keyboard Shortcuts'), L('workbook.versions', 'Version History'), L('backup.open', 'Backup'),
        // Univer's own search and shortcut list (they were on Start › Tools).
        [S('ui.operation.open-feature-search', 'Search'), S('base-ui.operation.toggle-shortcut-panel', 'Shortcuts')],
      ] },
      { key: 'ribbon.help.support', caption: 'Support', order: 1, icon: 'group-support', columns: [L('diagnostics.report-problem', 'Report Problem'), L('diagnostics.error-log', 'Error Log')] },
    ],
  },
]

// ------------------------------------------------------------------ re-homed buttons (applied by ./ribbon-arrange.ts)

/** [node key, the group it is in, the tab and group it goes to, its order there]. */
export type RibbonMove = [key: string, from: string, tab: string, group: string, order: number]

export const RIBBON_MOVES: readonly RibbonMove[] = [
  // Home
  ['sheet.operation.open.conditional.formatting.panel', 'ribbon.data.rules', 'ribbon.start', 'ribbon.start.styles', -2],
  // The app's Start extras: Protect Range joins Review › Protect; Search and Shortcuts join Help.
  ['sheet.command.add-range-protection-from-toolbar', 'ribbon.start.others', 'ribbon.review', 'ribbon.review.protect', 9],
  ['ui.operation.open-feature-search', 'ribbon.start.others', 'ribbon.help', 'ribbon.help.help', 8],
  ['base-ui.operation.toggle-shortcut-panel', 'ribbon.start.others', 'ribbon.help', 'ribbon.help.help', 9],
  // Insert
  ['sheet.operation.open-table-selector', 'ribbon.data.organization', 'ribbon.insert', 'ribbon.insert.tables', 30],
  ['sheet.menu.image', 'ribbon.insert.media', 'ribbon.insert', 'ribbon.insert.illustrations', -1],
  ['sheet-sparkline.ribbon', 'ribbon.insert.charts', 'ribbon.insert', 'ribbon.insert.sparklines', 0],
  ['sheet.operation.show-comment-modal', 'ribbon.insert.media', 'ribbon.insert', 'ribbon.insert.comments', 0],
  ['objects.insert-shape.textbox', 'ribbon.insert.illustrations', 'ribbon.insert', 'ribbon.insert.text', 0],
  // Page Layout
  ['sheet.menu.worksheet-background-image', 'ribbon.view.display', 'ribbon.pageLayout', 'ribbon.pageLayout.setup', 4.5],
  // Data: Data Validation joins Data Tools; the app's data model and big-data buttons go to the end.
  ['sheet.menu.data-validation', 'ribbon.data.rules', 'ribbon.data', 'ribbon.data.tools', 2.2],
  ...['sheet-data.open-panel', 'sheet-data.relationships', 'sheet-data.import']
    .map((key, i) => [key, 'ribbon.data.analysis', 'ribbon.data', 'ribbon.data.model', i] as RibbonMove),
  // Big data sheets (Parquet and friends) are a developer's tool: Developer › Data Sheets.
  ...['bigsheet.open-file', 'bigsheet.convert-table', 'bigsheet.export-parquet']
    .map((key, i) => [key, 'ribbon.data.analysis', 'ribbon.developer', 'ribbon.developer.data', i] as RibbonMove),
  // Formulas: Univer's engine settings join Calculation.
  ['sheets-formula-ui.operation.calculation-options', 'ribbon.formulas.others', 'ribbon.formulas', 'ribbon.formulas.calculation', 9],
  // View
  ['sheet.menu.zoom-ratio', 'ribbon.view.display', 'ribbon.view', 'ribbon.view.zoom', 0],
  ['workbook.menu.scheme', 'ribbon.view.workbook-views', 'ribbon.view', 'ribbon.view.appearance', 0],
  ['base-ui.operation.toggle-fullscreen', 'ribbon.view.Visibility', 'ribbon.view', 'ribbon.view.appearance', 1],
]

/** [node key, its group]: taken off the ribbon, replaced by a button or menu of ./ribbon-arrange.ts (or already on another tab). */
export const RIBBON_DROPS: ReadonlyArray<[key: string, from: string]> = [
  ['sheet.command.set-horizontal-text-align', 'ribbon.start.layout'], // six align buttons
  ['sheet.command.set-vertical-text-align', 'ribbon.start.layout'],
  ['ui.command.clear-formatting', 'ribbon.start.history'], // Home › Editing › Clear
  ['ui.operation.open-find-dialog', 'ribbon.data.others'], // Home › Editing › Find & Select
  ['sheet-audit.go-to-special', 'ribbon.formulas.auditing'], // Home › Editing › Find & Select
  ['sheet-data.pivot', 'ribbon.data.analysis'], // PivotTable is on Insert, as in Excel
  ['sheet-data.refresh-all', 'ribbon.data.analysis'], // Refresh Pivots is on Insert › PivotTable Analyze
  ['sheet.operation.toggle-comment-panel', 'ribbon.insert.media'], // Review › Comments has Show Comments
]

/**
 * Univer's document-editor buttons share the sheet groups but are hidden in a spreadsheet.
 * Their own grid places would collide with the sheet buttons', so they get columns of their
 * own after the group's last one (the CSS collapses the empty cells).
 */
export const PARKED_DOC_ITEMS: readonly string[] = [
  'doc.command.paste-special',
  'doc.command.set-inline-format-bold', 'doc.command.set-inline-format-italic', 'doc.command.set-inline-format-underline',
  'doc.command.set-inline-format-strikethrough', 'doc.command.set-inline-format-subscript', 'doc.command.set-inline-format-superscript',
  'doc.command.set-paragraph-named-style', 'doc.command.set-inline-format-fontsize', 'doc.command.set-inline-format-font-family',
  'doc.command.set-inline-format-text-color', 'doc.command.set-inline-format-text-background-color',
  'doc.command.align-action', 'doc.command.order-list', 'doc.command.bullet-list', 'doc.command.check-list',
  'doc.command.open-header-footer-panel', 'doc.operation.open-permission-panel',
  'doc.menu.table', 'doc.command.horizontal-line', 'doc.menu.breaks', 'doc.menu.insert-emoji', 'doc.menu.insert-symbol',
  'docs.operation.open-page-setting', 'doc.menu.zoom-ratio',
]
const PARKED_COLUMN = 60
/**
 * Icon sizes, set on every item so Univer's own defaults (an 18 px Undo, say) do not mix in. Large
 * buttons in groups the icon kit draws (`icon` set) get its 32 px drawing; the others keep 26 px
 * until the kit draws their tab.
 */
const KIT_LARGE_ICON = 32
const LARGE_ICON = 26
const SMALL_ICON = 16

/**
 * Width of a large button for its name: the name on at most two lines (split at the space
 * that balances them best), about 6.4 px per character of 12 px text, plus padding and room
 * for a dropdown caret after the last word.
 */
export function largeWidth(title: string): number {
  const lines = splitTwoLines(title)
  const longest = Math.max(...lines.map((line) => line.length))
  return Math.max(46, Math.ceil(longest * 6.4) + 22)
}

/** A name on one or two lines, as a large button shows it. */
export function splitTwoLines(title: string): string[] {
  const text = title.trim()
  const words = text.split(/\s+/)
  if (words.length < 2 || text.length <= 8) return [text]
  let best: string[] = [text]
  let bestLongest = text.length
  for (let i = 1; i < words.length; i++) {
    const lines = [words.slice(0, i).join(' '), words.slice(i).join(' ')]
    const longest = Math.max(lines[0].length, lines[1].length)
    if (longest < bestLongest) {
      best = lines
      bestLongest = longest
    }
  }
  return best
}

/** Every cell of a group, in reading order. */
export function groupCells(group: RibbonGroupSpec): RibbonCell[] {
  if (group.rows) return group.rows.flat()
  return (group.columns ?? []).flatMap((col) => (Array.isArray(col) ? col : [col]))
}

/** Rows of a group's grid: a row layout has its own count, column layouts use all three. */
export function groupRows(group: RibbonGroupSpec): number {
  return group.rows ? group.rows.length : RIBBON_ROWS
}

/** Where each cell of a group sits, keyed by item id (an id listed twice keeps its first place). */
export function placeGroup(group: RibbonGroupSpec): Map<string, CellPlace> {
  const out = new Map<string, CellPlace>()
  const add = (id: string, place: CellPlace) => {
    if (!out.has(id)) out.set(id, place)
  }
  if (group.rows) {
    group.rows.forEach((row, r) => {
      let column = 1
      for (const cell of row) {
        const span = cell.span ?? 1
        add(cell.id, { row: r + 1, column, rowSpan: 1, columnSpan: span })
        column += span
      }
    })
    return out
  }
  let column = 1
  for (const col of group.columns ?? []) {
    if (Array.isArray(col)) col.slice(0, RIBBON_ROWS).forEach((cell, r) => add(cell.id, { row: r + 1, column, rowSpan: 1, columnSpan: 1 }))
    else add(col.id, { row: 1, column, rowSpan: RIBBON_ROWS, columnSpan: 1 })
    column += 1
  }
  return out
}

/** The short names, by item id (first listing wins). */
export function shortTitles(tabs: RibbonTabSpec[] = EXCEL_RIBBON): Map<string, string> {
  const out = new Map<string, string>()
  for (const tab of tabs) for (const group of tab.groups) for (const cell of groupCells(group)) {
    if (cell.title && !out.has(cell.id)) out.set(cell.id, cell.title)
  }
  return out
}

/** The group captions, by group key. */
export function groupCaptions(tabs: RibbonTabSpec[] = EXCEL_RIBBON): Map<string, string> {
  return new Map(tabs.flatMap((tab) => tab.groups.map((group) => [group.key, group.caption] as [string, string])))
}

/**
 * Univer's menu overrides for the Excel ribbon: per item its size (a large item spans Univer's
 * two rows), label, width and short name, in a column of its own (the real place comes from
 * `ribbonCss`); per group its order. An item listed twice takes its first listing's size.
 */
export function excelMenuConfig(tabs: RibbonTabSpec[] = EXCEL_RIBBON): Record<string, MenuItemOverride> {
  const config: Record<string, MenuItemOverride> = {}
  const titles = shortTitles(tabs)
  for (const tab of tabs) {
    for (const group of tab.groups) {
      config[group.key] = { order: group.order }
      const largeIcon = group.icon ? KIT_LARGE_ICON : LARGE_ICON
      groupCells(group).forEach((cell, i) => {
        if (config[cell.id]) return
        const large = cell.size === 'L'
        const width = cell.width ?? (large ? largeWidth(cell.title ?? cell.id) : undefined)
        const layout: GridLayout = {
          row: 1,
          column: i + 1,
          rowSpan: large ? 2 : 1,
          columnSpan: 1,
          showLabel: cell.size !== 'I',
          iconSize: large ? largeIcon : SMALL_ICON,
          ...(width === undefined ? {} : { width, minWidth: Math.min(cell.minWidth ?? width, width) }),
        }
        config[cell.id] = { gridLayout: layout, ...(titles.has(cell.id) ? { title: titles.get(cell.id) } : {}), ...(cell.icon ? { icon: cell.icon } : {}) }
      })
    }
  }
  PARKED_DOC_ITEMS.forEach((id, i) => {
    config[id] = { gridLayout: { row: 1 + (i % 2), column: PARKED_COLUMN + Math.floor(i / 2), rowSpan: 1, columnSpan: 1, showLabel: false } }
  })
  return config
}

const quote = (text: string) => `"${text.replace(/["\\]/g, (c) => `\\${c}`)}"`

/**
 * The generated part of the Excel ribbon's CSS: each group's caption and row count, and each
 * button's place in its group (Univer gives the group element its key as `data-group-key` and
 * each button its item id as `data-u-command`; the cell around a button is the grid item).
 */
/**
 * Icon colour family of each ribbon group not yet drawn by the icon kit (src/icons), by meaning (the --sa-ic-* colours of src/app/app.css,
 * the same as the file bar's; plain when Customise › Coloured icons is off or in Stealth).
 * Groups not listed (e.g. added by plugins) are slate.
 */
const GROUP_TONES: Record<string, readonly string[]> = {
  blue: ['Font', 'Number', 'Number Format', 'Function Library', 'Defined Names', 'Calculation', 'Data Types', 'Engine'],
  teal: ['Clipboard', 'Tables', 'Sort & Filter', 'Filters', 'Data Tools', 'Outline', 'Queries & Connections', 'Get & Transform Data', 'Bank'],
  purple: ['Alignment', 'Assistant', 'AI Review', 'Suggestions', 'Automate', 'Code', 'Controls', 'Plugins'],
  amber: ['Styles', 'Themes', 'Illustrations', 'Media', 'Charts', 'Dashboard', 'Notebook', 'Templates', 'Comments'],
  green: ['Analysis', 'Analyze', 'Forecast & Data Tables', 'Scenarios', 'Market Data', 'Model', 'Planning', 'Timeline', 'Circularity', 'PivotTable Analyze', 'In-Cell'],
  orange: ['Page Setup', 'Scale to Fit', 'Print', 'Sheet Options', 'Share', 'Branches', 'Compare', 'History'],
  red: ['Protect', 'Sign-Off', 'Formula Auditing', 'Tests', 'Rules', 'Accessibility'],
}
const TONE_OF_CAPTION = new Map(Object.entries(GROUP_TONES).flatMap(([tone, captions]) => captions.map((caption) => [caption, tone] as const)))

/** The colour family of a ribbon group's icons. */
export function groupTone(caption: string): string {
  return TONE_OF_CAPTION.get(caption) ?? 'slate'
}

export function ribbonCss(tabs: RibbonTabSpec[] = EXCEL_RIBBON): string {
  const rules: string[] = []
  // Icon colours, kept subtle: only the large buttons (icon above the name) are coloured, keyed on
  // their command so every ribbon style gets them; small icons stay in the text colour.
  const byTone = new Map<string, Set<string>>()
  for (const tab of tabs) {
    for (const group of tab.groups) {
      const tone = groupTone(group.caption)
      const ids = byTone.get(tone) ?? new Set<string>()
      // The icon kit draws its own colours: no tint on its groups.
      if (!group.icon) for (const column of group.columns ?? []) if (!Array.isArray(column) && column.size === 'L') ids.add(column.id)
      byTone.set(tone, ids)
    }
  }
  for (const [tone, ids] of byTone) {
    if (!ids.size) continue
    rules.push(`:is(${[...ids].map((id) => `[data-u-command=${quote(id)}]`).join(',')}) svg{color:var(--sa-ic-${tone})}`)
  }
  for (const tab of tabs) {
    for (const group of tab.groups) {
      const groupSel = `[data-u-comp='ribbon-grid-group'][data-group-key=${quote(group.key)}]`
      rules.push(`${groupSel}{--sa-group-caption:${quote(group.caption)}}`)
      // A group folded into one large button when space is short ("Number ▾", "Tools ▾") has no command.
      if (!group.icon) rules.push(`${groupSel}>.sa-fit-button svg{color:var(--sa-ic-${groupTone(group.caption)})}`)
      if (groupRows(group) !== RIBBON_ROWS) rules.push(`${groupSel}{--sa-group-rows:${groupRows(group)};--sa-group-align:space-evenly}`)
      for (const [id, place] of placeGroup(group)) {
        rules.push(`${groupSel}>[data-testid='ribbon-grid-group-grid']>div:has([data-u-command=${quote(id)}]){grid-area:${place.row}/${place.column}/span ${place.rowSpan}/span ${place.columnSpan}!important}`)
      }
    }
  }
  return rules.join('\n')
}

// ------------------------------------------------------------------ groups added at run time (plugins)

/** Univer's tab key for each tab a plugin may put its buttons on. */
export const RIBBON_TAB_KEYS: Readonly<Record<string, string>> = {
  // The first tab is named Home; plugins written for its old name, Start, keep working.
  Home: 'ribbon.start',
  Start: 'ribbon.start',
  Insert: 'ribbon.insert',
  Data: 'ribbon.data',
  Formulas: 'ribbon.formulas',
  Review: 'ribbon.review',
  View: 'ribbon.view',
  Developer: 'ribbon.developer',
  Plugins: 'ribbon.plugins',
}

/** A group added while the app runs: small buttons with short names, stacked three high. */
export interface DynamicRibbonGroup {
  /** Univer's group key (unique). */
  key: string
  /** Univer's tab key (RIBBON_TAB_KEYS). */
  tab: string
  caption: string
  buttons: Array<{ id: string; shortName: string }>
}

const dynamicGroups = new Map<string, DynamicRibbonGroup[]>()
const dynamicListeners = new Set<() => void>()
let dynamicVersion = 0

/** Captions are cut to this many characters (the group is only as wide as its buttons). */
export const DYNAMIC_CAPTION_MAX = 28

/** Sets the groups one source (e.g. `plugins`) adds; replaces what it added before. */
export function setDynamicRibbonGroups(source: string, groups: DynamicRibbonGroup[]): void {
  const before = JSON.stringify(dynamicGroups.get(source) ?? [])
  if (groups.length) dynamicGroups.set(source, groups)
  else dynamicGroups.delete(source)
  if (JSON.stringify(groups) === before) return
  dynamicVersion++
  for (const listener of [...dynamicListeners]) listener()
}

/** Every group added at run time, in the order their sources added them. */
export function dynamicRibbonGroups(): DynamicRibbonGroup[] {
  return [...dynamicGroups.values()].flat()
}

/** Changes whenever the run-time groups change (a cache key). */
export function dynamicRibbonVersion(): number {
  return dynamicVersion
}

export function onDynamicRibbonChange(listener: () => void): () => void {
  dynamicListeners.add(listener)
  return () => dynamicListeners.delete(listener)
}

/** A run-time group as a table group: small buttons with their short names, three to a column, after the tab's own groups. */
export function dynamicGroupSpec(group: DynamicRibbonGroup, order: number): RibbonGroupSpec {
  const cells = group.buttons.map((b) => S(b.id, b.shortName))
  const columns: RibbonColumn[] = []
  for (let i = 0; i < cells.length; i += RIBBON_ROWS) columns.push(cells.slice(i, i + RIBBON_ROWS))
  const caption = group.caption.length > DYNAMIC_CAPTION_MAX ? `${group.caption.slice(0, DYNAMIC_CAPTION_MAX - 1)}…` : group.caption
  return { key: group.key, caption, order, columns }
}

/** The Excel ribbon table with the run-time groups added (to their tab, or to a tab of their own). */
export function ribbonTabs(groups: DynamicRibbonGroup[] = dynamicRibbonGroups()): RibbonTabSpec[] {
  if (!groups.length) return EXCEL_RIBBON
  const tabs = EXCEL_RIBBON.map((tab) => ({ key: tab.key, groups: [...tab.groups] }))
  groups.forEach((group, i) => {
    let tab = tabs.find((t) => t.key === group.tab)
    if (!tab) tabs.push((tab = { key: group.tab, groups: [] }))
    tab.groups.push(dynamicGroupSpec(group, 100 + i))
  })
  return tabs
}
