import { beforeAll, describe, expect, it } from 'vitest'
import { renderToStaticMarkup } from 'react-dom/server'
import { EXCEL_RIBBON } from '../../src/univer/ribbon-layout'

// icons.css is imported by the kit; Vitest's node environment ignores CSS imports.
const kit = await import('../../src/icons')

/** Keys the pilot claims: the file bar, the Start tab (Univer's own keys and the app's) and the folded-group icons. */
const PILOT = [
  'file-new', 'file-template', 'file-open', 'file-save', 'file-save-as', 'file-share', 'file-open-shared', 'file-history',
  'file-print', 'file-export', 'file-install', 'file-settings', 'file-customise', 'home',
  'DocPasteOptionsIcon', 'BrushIcon', 'ClearFormatDoubleIcon', 'UndoIcon', 'RedoIcon',
  'BoldIcon', 'ItalicIcon', 'UnderlineIcon', 'StrikethroughIcon', 'FontSizeIncreaseIcon', 'FontSizeReduceIcon',
  'AllBorderIcon', 'NoBorderIcon', 'OuterBorderDoubleIcon', 'InnerBorderDoubleIcon', 'PaintBucketDoubleIcon', 'FontColorDoubleIcon', 'NoColorDoubleIcon',
  'LeftJustifyingIcon', 'HorizontallyIcon', 'RightJustifyingIcon', 'AlignTopIcon', 'VerticalCenterIcon', 'AlignBottomIcon',
  'NoRotationIcon', 'AutowrapIcon', 'OverflowIcon', 'TruncationIcon', 'ShrinkToFitIcon', 'MergeAllIcon', 'CancelMergeIcon',
  'DollarIcon', 'EuroIcon', 'PercentIcon', 'AddDigitsIcon', 'ReduceDigitsIcon',
  'wb-styles-icon', 'ProtectIcon', 'file-formats-copy-as-icon', 'FeatureSearchIcon', 'KeyboardIcon',
  'ai-assistant-icon', 'ai-actions-icon', 'group-font', 'group-alignment', 'group-number',
]

/** Keys of the Insert, Page Layout, Formulas and Data tabs (src/icons/art-tabs-a.ts). */
const { ART_TABS_A } = await import('../../src/icons/art-tabs-a')
const TABS_A = Object.keys(ART_TABS_A)
const TABS_A_RIBBON = ['ribbon.insert', 'ribbon.pageLayout', 'ribbon.formulas', 'ribbon.data']
/** Keys drawn for the View, Finance, Review, Developer and Help tabs, the app's own keys and the right-click menus (art-tabs-b.ts). */
const TABS_B = [
  'wb-views-icon', 'wb-scheme-icon', 'wb-scheme-system-icon', 'wb-scheme-light-icon', 'wb-scheme-dark-icon', 'wb-scheme-blackout-icon',
  'wb-scheme-paper-icon', 'wb-scheme-stealth-icon', 'wb-customise-icon', 'HideGridlinesIcon', 'ExpandIcon', 'FreezeToSelectedIcon',
  'FreezeRowIcon', 'FreezeColumnIcon', 'CancelFreezeIcon', 'ZoomInIcon', 'suggest-icon', 'dashboard-mode-icon', 'dashboard-settings-icon',
  'dashboard-input-icon', 'dashboard-unmark-icon', 'dashboard-share-icon', 'dashboard-arrange-icon', 'notebook-icon',
  'finance-icon-refresh', 'finance-icon-market', 'finance-icon-check', 'finance-icon-integrity-shield', 'finance-icon-colour',
  'finance-icon-build', 'finance-icon-circularity', 'finance-icon-avg-interest', 'finance-icon-timeline', 'finance-icon-timeline-edit',
  'finance-icon-scenario-pick', 'finance-icon-scenarios', 'finance-icon-compare', 'finance-icon-tornado', 'finance-icon-grid',
  'bank-icon-import', 'bank-icon-learn', 'bank-icon-reconcile', 'bank-icon-duplicates', 'bank-icon-rules', 'variance-icon',
  'variance-commentary-icon', 'budget-icon', 'rolling-icon', 'finance-icon-template', 'finance-icon-format-accounting',
  'finance-icon-format-accounting-plain', 'finance-icon-format-thousands', 'finance-icon-format-millions', 'finance-icon-format-multiple',
  'finance-icon-format-percent', 'finance-icon-format-negative-parens', 'finance-icon-presets', 'finance-icon-presentation',
  'a11y-check-icon', 'wb-comment-add-icon', 'wb-comment-show-icon', 'wb-lock-icon', 'wb-book-lock-icon', 'wb-ranges-icon',
  'wb-cell-lock-icon', 'compare-workbooks-icon', 'checks-tests-icon', 'collab-share-icon', 'collab-open-shared-icon', 'history-cell-icon',
  'history-changes-icon', 'undo-history-icon', 'branches-new-icon', 'branches-switch-icon', 'branches-compare-icon', 'branches-merge-icon',
  'branches-manage-icon', 'audit-signoff-icon', 'audit-trail-icon', 'objects-format-icon', 'scripts-editor-icon', 'scripts-run-icon',
  'scripts-record-icon', 'scripts-stop-icon', 'scripts-relative-icon', 'scripts-macros-icon', 'plugins-manager-icon', 'wb-palette-icon',
  'wb-keyboard-icon', 'wb-history-icon', 'wb-backup-icon', 'diagnostics-report-icon', 'diagnostics-log-icon', 'group-help',
  'group-support', 'sheet-data-import-icon', 'bigsheet-open-icon', 'bigsheet-convert-icon', 'bigsheet-export-icon',
  'sheet-data-pivot-refresh-icon', 'sheet-data-calc-field-icon', 'sheet-data-calc-item-icon', 'sheet-data-auto-refresh-icon',
  'query-icon-refresh', 'sheet-tools-icon-flash-preview', 'print-pdf-icon', 'linked-selector-icon', 'suggest-totals-icon',
  'CopyDoubleIcon', 'CutIcon', 'PasteSpecialDoubleIcon', 'ConvertToNumberIcon', 'InsertCommentDoubleIcon', 'AddNoteIcon', 'DeleteNoteIcon',
  'HideNoteIcon', 'DownloadImageIcon', 'LockIcon', 'InsertDoubleIcon', 'ReduceDoubleIcon', 'InsertRowAboveDoubleIcon',
  'InsertRowBelowDoubleIcon', 'LeftInsertColumnDoubleIcon', 'RightInsertColumnDoubleIcon', 'DeleteRowDoubleIcon', 'DeleteColumnDoubleIcon',
  'InsertCellShiftRightDoubleIcon', 'InsertCellDownDoubleIcon', 'DeleteCellShiftLeftDoubleIcon', 'DeleteCellShiftUpDoubleIcon',
  'HideDoubleIcon', 'EyeIcon', 'AdjustWidthDoubleIcon', 'AutoWidthDoubleIcon', 'AdjustHeightDoubleIcon', 'AutoHeightDoubleIcon',
  'AscendingIcon', 'DescendingIcon', 'ExpandAscendingIcon', 'ExpandDescendingIcon', 'CustomSortIcon', 'GroupIcon', 'UngroupIcon',
  'TopmostIcon', 'MoveUpIcon', 'BottomIcon', 'MoveDownIcon',
]

/** A stand-in for Univer's IconManager. */
function fakeManager() {
  const map = new Map<string, unknown>([['BoldIcon', 'univer-bold'], ['OtherIcon', 'univer-other']])
  return { get: (n: string) => map.get(n) ?? 'empty', has: (n: string) => map.has(n) }
}

describe('icon kit', () => {
  // The other tabs' drawings are a lazy chunk (fetched right after start-up in the app).
  beforeAll(() => kit.loadAllArt())

  it('draws every pilot and tabs-B key, as an <svg> on its 16 or 32 grid', () => {
    for (const key of [...PILOT, ...TABS_B]) {
      expect(kit.hasIcon(key), key).toBe(true)
      for (const size of [16, 32]) {
        const html = renderToStaticMarkup(kit.icon(key, size)!)
        expect(html, key).toMatch(/^<svg[^>]* viewBox="0 0 (16 16|32 32)"/)
        expect(html, key).toContain(`width="${size}"`)
        if (size === 32 && kit.hasLargeIcon(key)) expect(html).toContain('viewBox="0 0 32 32"')
        // colours only from the palette (or the live colour bar): no hard-coded hex
        expect(html, key).not.toMatch(/(fill|stroke)="#/)
      }
    }
  })

  it('has 32 px drawings for the large buttons and folded groups of the Home tab', () => {
    const start = EXCEL_RIBBON.find((t) => t.key === 'ribbon.start')!
    for (const group of start.groups) {
      expect(group.icon, group.caption).toBeTruthy()
      expect(kit.hasLargeIcon(group.icon!), group.icon).toBe(true)
    }
  })

  it('draws the Insert, Page Layout, Formulas and Data tabs: every key, 32 px for large buttons and group icons', () => {
    expect(TABS_A.length).toBeGreaterThan(100)
    for (const key of TABS_A) {
      expect(kit.hasIcon(key), key).toBe(true)
      for (const size of [16, 32]) {
        const html = renderToStaticMarkup(kit.icon(key, size)!)
        expect(html, key).toMatch(/^<svg[^>]* viewBox="0 0 (16 16|32 32)"/)
        expect(html, key).not.toMatch(/(fill|stroke)="#/)
        expect(html, key).not.toContain('NaN')
      }
    }
    for (const tab of EXCEL_RIBBON.filter((t) => TABS_A_RIBBON.includes(t.key))) {
      for (const group of tab.groups) {
        expect(group.icon, group.caption).toBeTruthy()
        expect(kit.hasLargeIcon(group.icon!), group.icon).toBe(true)
        for (const column of group.columns ?? []) {
          // a cell's own icon (set in the layout) is a kit key; large cells' Univer keys are checked in e2e (icons.spec.ts)
          for (const cell of Array.isArray(column) ? column : [column]) if (cell.icon) expect(kit.hasIcon(cell.icon), cell.icon).toBe(true)
        }
      }
    }
  })

  it('draws the buttons Excel\'s ribbon added in pass 2 (art-tabs-c): every key, on the palette, and every icon the layout or src/xl names', async () => {
    const { ART_TABS_C } = await import('../../src/icons/art-tabs-c')
    const keys = Object.keys(ART_TABS_C)
    expect(keys.length).toBeGreaterThan(40)
    for (const key of keys) {
      for (const size of [16, 32]) {
        const html = renderToStaticMarkup(kit.icon(key, size)!)
        expect(html, key).toMatch(/^<svg[^>]* viewBox="0 0 (16 16|32 32)"/)
        expect(html, key).not.toMatch(/(fill|stroke)="#/)
        expect(html, key).not.toContain('NaN')
      }
    }
    // Every xl-…-icon the xl module asks for is drawn.
    const source = (await import('node:fs')).readFileSync('src/xl/index.ts', 'utf8') + (await import('node:fs')).readFileSync('src/xl/menus.ts', 'utf8') + (await import('node:fs')).readFileSync('src/workbook/index.ts', 'utf8')
    for (const [, key] of source.matchAll(/'(xl-[a-z0-9-]+-icon)'/g)) expect(kit.hasIcon(key), key).toBe(true)
    // Large buttons of the seven Excel tabs that the new art draws have a 32 px drawing.
    for (const tab of EXCEL_RIBBON) for (const group of tab.groups) for (const column of group.columns ?? []) {
      if (!Array.isArray(column) && column.id.startsWith('xl.') && column.icon) expect(kit.hasLargeIcon(column.icon), column.icon).toBe(true)
    }
  })

  it('has 32 px drawings for the folded groups of the View, Finance, Review, Developer and Help tabs', () => {
    for (const tab of ['ribbon.view', 'ribbon.finance', 'ribbon.review', 'ribbon.automate', 'ribbon.collaborate', 'ribbon.spreads', 'ribbon.developer', 'ribbon.help']) {
      for (const group of EXCEL_RIBBON.find((t) => t.key === tab)!.groups) {
        expect(group.icon, group.caption).toBeTruthy()
        expect(kit.hasLargeIcon(group.icon!), group.icon).toBe(true)
      }
    }
  })

  it('draws the Assistant panel\'s icons (added by the panel\'s lazy chunk): every key, 32 px for the eight action cards', async () => {
    const { ART_ASSISTANT, ASSISTANT_CARD_ICONS } = await import('../../src/icons/art-assistant')
    const { addArt } = await import('../../src/icons/art')
    addArt(ART_ASSISTANT)
    expect(Object.keys(ART_ASSISTANT).length).toBeGreaterThanOrEqual(14)
    for (const key of Object.keys(ART_ASSISTANT)) {
      expect(kit.hasIcon(key), key).toBe(true)
      for (const size of [16, 32]) {
        const html = renderToStaticMarkup(kit.icon(key, size)!)
        expect(html, key).toMatch(/^<svg[^>]* viewBox="0 0 (16 16|32 32)"/)
        expect(html, key).not.toMatch(/(fill|stroke)="#/)
        expect(html, key).not.toContain('NaN')
      }
    }
    expect(ASSISTANT_CARD_ICONS).toHaveLength(8)
    for (const key of ASSISTANT_CARD_ICONS) expect(kit.hasLargeIcon(key), key).toBe(true)
  })

  it('answers first in Univer\'s IconManager for the keys it draws, and only those', () => {
    const icons = fakeManager()
    const undo = kit.installIconKit(icons)
    for (const key of PILOT) {
      expect(icons.has(key)).toBe(true)
      const Component = icons.get(key) as (p: object) => unknown
      expect(typeof Component, key).toBe('function')
      const html = renderToStaticMarkup(Component({ style: { width: 32, height: 32 }, extend: { colorChannel1: '#ff0000' } }) as never)
      expect(html).toMatch(/viewBox="0 0 (16 16|32 32)"/)
    }
    expect(icons.get('OtherIcon')).toBe('univer-other')
    // the live colour reaches the colour bar
    expect(renderToStaticMarkup((icons.get('FontColorDoubleIcon') as (p: object) => never)({ extend: { colorChannel1: '#ff0000' } }))).toContain('fill="#ff0000"')
    undo()
    expect(icons.get('BoldIcon')).toBe('univer-bold')
  })
})

describe('outlines', () => {
  it('the line round a filled shape can be black in the dark themes; a bare line keeps the light colour', async () => {
    const { rect, line, toReact } = await import('../../src/icons/kit')
    const { createElement } = await import('react')
    const svg = (shapes: Parameters<typeof toReact>[1]) => renderToStaticMarkup(createElement('svg', null, ...(toReact(createElement as never, shapes, 'red') as never[])))
    expect(svg([rect(0, 0, 4, 4, 'P')])).toContain('stroke="var(--ico-edge, var(--ico-line))"')
    expect(svg([line('M0 0h4')])).toContain('stroke="var(--ico-line)"')
    // A wide line with a narrower one on it is that one's outline (a magnifier's handle).
    expect(svg([line('M0 0h4', 'L', 4), line('M0 0h4', 'S', 2)])).toContain('--ico-edge')
  })
})
