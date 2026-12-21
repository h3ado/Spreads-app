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
  'sheet.command.set-horizontal-text-align',
  'sheet.command.set-vertical-text-align',
  'sheet.command.set-text-rotation',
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
    key: 'ribbon.start',
    groups: [
      { key: 'ribbon.start.history', caption: 'Clipboard', order: 0, icon: 'DocPasteOptionsIcon', columns: [
        L('sheet.menu.paste', 'Paste'),
        [S('ui.operation.activate-format-painter', 'Format Painter'), S('ui.command.clear-formatting', 'Clear Formats')],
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
      { key: 'ribbon.start.layout', caption: 'Alignment', order: 2, icon: 'group-alignment', rows: [
        [I('sheet.command.set-vertical-text-align'), I('sheet.command.set-horizontal-text-align'), I('sheet.command.set-text-rotation'), S('sheet.command.set-text-wrap', 'Wrap Text')],
        [S('sheet.command.set-shrink-to-fit', 'Shrink to Fit', { span: 3 }), S('sheet.command.add-worksheet-merge', 'Merge')],
      ] },
      { key: 'ribbon.start.number', caption: 'Number', order: 3, icon: 'group-number', rows: [
        [{ id: 'sheet.operation.open.numfmt.panel', size: 'I', span: 4, width: 132 }],
        [I('sheet.command.numfmt.set.currency'), I('sheet.command.numfmt.set.percent'), I('sheet.command.numfmt.add.decimal.command'), I('sheet.command.numfmt.subtract.decimal.command')],
      ] },
      { key: 'ribbon.start.styles', caption: 'Styles', order: 4, icon: 'wb-styles-icon', columns: [L('workbook.menu.cell-styles', 'Cell Styles')] },
      { key: 'ribbon.start.others', caption: 'Tools', order: 5, icon: 'ProtectIcon', columns: [
        L('sheet.command.add-range-protection-from-toolbar', 'Protect Range'),
        [S('file-formats.ribbon.copy-as', 'Copy as', { icon: 'file-formats-copy-as-icon' }), S('ui.operation.open-feature-search', 'Search'), S('base-ui.operation.toggle-shortcut-panel', 'Shortcuts')],
      ] },
      { key: 'ribbon.start.assistant', caption: 'Assistant', order: 6, icon: 'ai-assistant-icon', columns: [L('ai-assistant.toggle', 'Assistant'), L('ai-assistant.actions', 'AI Actions', { icon: 'ai-actions-icon' })] },
    ],
  },
  {
    key: 'ribbon.insert',
    groups: [
      { key: 'ribbon.insert.tables', caption: 'Tables', order: 0, icon: 'sheet-data-pivot-icon', columns: [L('sheet-data.pivot', 'PivotTable')] },
      { key: 'ribbon.insert.pivot-analyze', caption: 'PivotTable Analyze', order: 0.1, icon: 'sheet-data-calc-field-icon', columns: [
        [S('sheet-data.menu.pivot-calc', 'Fields, Items & Sets'), S('sheet-data.pivot-refresh', 'Refresh'), S('sheet-data.refresh-all', 'Refresh Pivots')],
        [S('sheet-data.pivot-auto-refresh', 'Auto Refresh')],
      ] },
      { key: 'ribbon.insert.illustrations', caption: 'Illustrations', order: 0.5, icon: 'objects-shapes-icon', columns: [
        L('objects.menu.shapes', 'Shapes'),
        [S('objects.insert-shape.textbox', 'Text Box'), S('objects.insert-linked-picture', 'Linked Picture')],
      ] },
      { key: 'ribbon.insert.charts', caption: 'Charts', order: 0.7, icon: 'sheet-chart-icon', columns: [L('sheet-chart.ribbon', 'Charts'), L('sheet-sparkline.ribbon', 'Sparklines', { icon: 'sheet-sparkline-icon' })] },
      { key: 'ribbon.insert.filters', caption: 'Filters', order: 0.8, icon: 'dashboard-slicer-icon', columns: [L('dashboard.insert-slicer', 'Slicer'), L('dashboard.insert-timeline', 'Timeline')] },
      // Univer's own Insert group: pictures, links and comments.
      { key: 'ribbon.insert.media', caption: 'Media', order: 1, icon: 'AddImageIcon', columns: [
        L('sheet.menu.image', 'Pictures'),
        L('sheet.operation.insert-hyper-link-toolbar', 'Link'),
        [S('sheet.operation.show-comment-modal', 'New Comment'), S('sheet.operation.toggle-comment-panel', 'Comments')],
      ] },
      { key: 'ribbon.insert.controls', caption: 'Controls', order: 1.5, icon: 'objects-controls-icon', columns: [L('objects.menu.controls', 'Controls')] },
      { key: 'ribbon.insert.cell', caption: 'In-Cell', order: 2, icon: 'DataBarIcon', columns: [
        [S('data-validation.command.insert-quick-rule', 'Checkbox'), S('sheet.menu.quick-dropdown', 'Dropdown'), S('sheet.menu.quick-date', 'Date')],
        [S('sheet.command.add-data-bar-conditional-rule', 'Data Bar'), S('sheet.command.add-icon-set-conditional-rule', 'Icon Set')],
      ] },
    ],
  },
  {
    key: 'ribbon.pageLayout',
    groups: [
      { key: 'ribbon.pageLayout.themes', caption: 'Themes', order: 0, icon: 'wb-themes-icon', columns: [L('workbook.menu.themes', 'Themes')] },
      { key: 'ribbon.pageLayout.setup', caption: 'Page Setup', order: 1, icon: 'print-margins-icon', columns: [
        L('print.menu.margins', 'Margins'), L('print.menu.orientation', 'Orientation'), L('print.menu.size', 'Size'), L('print.menu.area', 'Print Area'), L('print.menu.breaks', 'Breaks'),
        L('print.titles', 'Print Titles'),
        [S('print.page-setup', 'Page Setup', { icon: 'print-setup-icon' })],
      ] },
      { key: 'ribbon.pageLayout.scale', caption: 'Scale to Fit', order: 2, icon: 'print-scale-icon', columns: [[S('print.menu.width', 'Width', { icon: 'print-width-icon' }), S('print.menu.height', 'Height', { icon: 'print-height-icon' }), S('print.menu.scale', 'Scale')]] },
      { key: 'ribbon.pageLayout.options', caption: 'Sheet Options', order: 3, icon: 'print-grid-icon', columns: [[S('print.gridlines', 'Gridlines'), S('print.headings', 'Headings')]] },
      { key: 'ribbon.pageLayout.view', caption: 'Print', order: 4, icon: 'print-icon', columns: [L('print.view.break-preview', 'Page Break Preview'), L('print.open-preview', 'Print…'), L('print.export-pdf', 'Export PDF…')] },
    ],
  },
  {
    key: 'ribbon.formulas',
    groups: [
      { key: 'ribbon.formulas.basic', caption: 'Function Library', order: 0, icon: 'FunctionIcon', columns: [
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
        [S('sheet-audit.use-in-formula', 'Use in Formula'), S('sheet-audit.create-names', 'Create from Selection'), S('sheet-audit.apply-names', 'Apply Names')],
      ] },
      { key: 'ribbon.formulas.auditing', caption: 'Formula Auditing', order: 2, icon: 'sheet-audit-icon-watch', columns: [
        [S('sheet-audit.trace-precedents', 'Trace Precedents'), S('sheet-audit.trace-dependents', 'Trace Dependents'), S('sheet-audit.menu.remove-arrows', 'Remove Arrows')],
        [S('sheet-audit.show-formulas', 'Show Formulas'), S('sheet-audit.menu.error-checking', 'Error Checking'), S('sheet-audit.evaluate-formula', 'Evaluate Formula')],
        [S('sheet-audit.go-to-special', 'Go To Special'), S('sheet-audit.trace-number', 'Trace Number')],
        L('sheet-audit.watch-window', 'Watch Window'),
        L('finance.model-check', 'Model Check'),
        L('sheet-audit.model-map', 'Model Map'),
      ] },
      // Model review with Claude (src/ai/index.ts, src/ai/review).
      { key: 'ribbon.formulas.ai', caption: 'AI Review', order: 3, icon: 'ai-audit-model-icon', columns: [
        L('ai-assistant.explain-number', 'Explain Number'),
        L('ai-assistant.audit-model', 'Audit Model'),
      ] },
      { key: 'ribbon.formulas.calculation', caption: 'Calculation', order: 4, icon: 'sheet-audit-icon-calc', columns: [
        L('sheet-audit.menu.calculation', 'Calculation Options'),
        [S('sheet-audit.calculate-now', 'Calculate Now'), S('sheet-audit.calculate-sheet', 'Calculate Sheet')],
      ] },
      { key: 'ribbon.formulas.others', caption: 'Engine', order: 5, icon: 'CalculationOptionsIcon', columns: [[S('sheets-formula-ui.operation.calculation-options', 'Engine Settings')]] },
    ],
  },
  {
    key: 'ribbon.data',
    groups: [
      { key: 'ribbon.data.connections', caption: 'Get & Transform Data', order: 0, icon: 'connections-icon-get', columns: [
        L('connections.menu.get-data', 'Get Data'),
        [S('query.from-table', 'From Table/Range'), S('query.from-connection', 'From Connection'), S('query.clean-by-example', 'Clean by Example')],
      ] },
      { key: 'ribbon.data.queries', caption: 'Queries & Connections', order: 1, icon: 'connections-icon-refresh', columns: [
        L('connections.refresh-all', 'Refresh All'),
        [S('query.open-panel', 'Queries'), S('connections.open-panel', 'Connections'), S('links.edit-links', 'Edit Links')],
        [S('query.edit', 'Edit Query'), S('query.refresh-all', 'Refresh Queries')],
      ] },
      { key: 'ribbon.data.linked', caption: 'Data Types', order: 2, icon: 'linked-icon-stocks', columns: [
        [S('linked.convert-stocks', 'Stocks'), S('linked.convert-geography', 'Geography'), S('linked.refresh', 'Refresh Types')],
        [S('linked.data-selector', 'Data Selector', { icon: 'linked-selector-icon' })],
      ] },
      { key: 'ribbon.data.organization', caption: 'Sort & Filter', order: 3, icon: 'AscendingIcon', columns: [
        L('sheet.menu.sheets-sort', 'Sort'), L('sheet.command.smart-toggle-filter', 'Filter'),
        [S('sheet-tools.custom-sort', 'Custom Sort'), S('sheet-tools.menu.filter', 'Advanced'), S('sheet.operation.open-table-selector', 'Table')],
      ] },
      { key: 'ribbon.data.tools', caption: 'Data Tools', order: 4, icon: 'sheet-tools-icon-split', columns: [
        [S('sheet-tools.text-to-columns', 'Text to Columns'), S('sheet-tools.flash-fill', 'Flash Fill'), S('sheet-tools.remove-duplicates', 'Remove Duplicates')],
        [S('sheet-tools.flash-fill-preview', 'Fill Preview'), S('sheet-tools.consolidate', 'Consolidate'), S('suggestions.add-totals-row', 'Totals Row', { icon: 'suggest-totals-icon' })],
      ] },
      { key: 'ribbon.data.rules', caption: 'Rules', order: 4.5, icon: 'DataValidationIcon', columns: [
        [S('sheet.menu.data-validation', 'Data Validation'), S('sheet.operation.open.conditional.formatting.panel', 'Conditional')],
      ] },
      { key: 'ribbon.data.analysis', caption: 'Forecast & Data Tables', order: 5, icon: 'sheet-whatif-icon', columns: [
        L('sheet-data.pivot', 'PivotTable'),
        // What-If Analysis is small so the Automate group fits the Data tab at 2200 px.
        [S('sheet-whatif.menu', 'What-If Analysis'), S('sheet-whatif.forecast-sheet', 'Forecast Sheet'), S('sheet-data.open-panel', 'Data Tables')],
        [S('sheet-data.relationships', 'Relationships'), S('sheet-data.refresh-all', 'Refresh Pivots'), S('bigsheet.export-parquet', 'Export Parquet')],
        [S('bigsheet.open-file', 'Open Data Sheet'), S('bigsheet.convert-table', 'To Data Sheet'), S('sheet-data.import', 'Import File')],
      ] },
      { key: 'ribbon.data.outline', caption: 'Outline', order: 6, icon: 'sheet-tools-icon-group', columns: [[S('sheet-tools.menu.group', 'Group'), S('sheet-tools.menu.ungroup', 'Ungroup'), S('sheet-tools.subtotal', 'Subtotal')]] },
      { key: 'ribbon.data.analyze', caption: 'Analyze', order: 7, icon: 'sheet-analysis-data-icon', columns: [[S('sheet-analysis.data-analysis', 'Data Analysis'), S('sheet-analysis.solver', 'Solver')]] },
      { key: 'ribbon.data.automate', caption: 'Automate', order: 7.5, icon: 'schedules-icon', columns: [[S('schedules.open', 'Schedules'), S('alerts.open', 'Alerts')]] },
      { key: 'ribbon.data.others', caption: 'Find', order: 8, icon: 'SearchIcon', columns: [L('ui.operation.open-find-dialog', 'Find & Replace')] },
    ],
  },
  {
    key: 'ribbon.view',
    groups: [
      { key: 'ribbon.view.workbook-views', caption: 'Workbook Views', order: 0, icon: 'wb-views-icon', columns: [L('workbook.custom-views', 'Custom Views'), L('workbook.menu.scheme', 'Appearance')] },
      { key: 'ribbon.view.Visibility', caption: 'Show', order: 1, icon: 'HideGridlinesIcon', columns: [[S('sheet.command.toggle-gridlines', 'Gridlines'), S('base-ui.operation.toggle-fullscreen', 'Full Screen')]] },
      { key: 'ribbon.view.display', caption: 'Window', order: 2, icon: 'FreezeToSelectedIcon', columns: [
        L('sheet.toolbar.sheet-frozen', 'Freeze Panes'),
        L('print.view.break-preview', 'Page Break Preview'),
        [S('sheet.menu.zoom-ratio', 'Zoom'), S('sheet.menu.worksheet-background-image', 'Background'), S('base-ui.operation.toggle-fullscreen', 'Full Screen')],
      ] },
      { key: 'ribbon.view.suggestions', caption: 'Suggestions', order: 3, icon: 'suggest-icon', columns: [L('suggestions.toggle', 'Suggestions')] },
      { key: 'ribbon.view.dashboard', caption: 'Dashboard', order: 4, icon: 'dashboard-mode-icon', columns: [
        L('dashboard.toggle-mode', 'Dashboard Mode'),
        [S('dashboard.settings', 'Settings'), S('dashboard.share', 'Share'), S('dashboard.menu.arrange', 'Arrange')],
        [S('dashboard.mark-input', 'Mark Input Cells'), S('dashboard.unmark-input', 'Unmark Input')],
      ] },
      { key: 'ribbon.view.notebook', caption: 'Notebook', order: 5, icon: 'notebook-icon', columns: [L('notebook.toggle', 'Notebook')] },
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
        [S('workbook.allow-edit-ranges', 'Allow Edit Ranges'), S('workbook.lock-cell', 'Lock Cell')],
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
    ],
  },
  {
    key: 'ribbon.help',
    groups: [
      { key: 'ribbon.help.help', caption: 'Help', order: 0, icon: 'group-help', columns: [L('workbook.palette', 'Command Palette'), L('workbook.shortcuts', 'Keyboard Shortcuts'), L('workbook.versions', 'Version History'), L('backup.open', 'Backup')] },
      { key: 'ribbon.help.support', caption: 'Support', order: 1, icon: 'group-support', columns: [L('diagnostics.report-problem', 'Report Problem'), L('diagnostics.error-log', 'Error Log')] },
    ],
  },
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
