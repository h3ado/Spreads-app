import { describe, expect, it } from 'vitest'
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

/** A stand-in for Univer's IconManager. */
function fakeManager() {
  const map = new Map<string, unknown>([['BoldIcon', 'univer-bold'], ['OtherIcon', 'univer-other']])
  return { get: (n: string) => map.get(n) ?? 'empty', has: (n: string) => map.has(n) }
}

describe('icon kit', () => {
  it('draws every pilot key, as an <svg> on its 16 or 32 grid', () => {
    for (const key of PILOT) {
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

  it('has 32 px drawings for the large buttons and folded groups of the Start tab', () => {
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
