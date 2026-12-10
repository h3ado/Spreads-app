import { describe, expect, it } from 'vitest'
import { applyNamedStyle, BUILTIN_STYLE_NAMES, builtinStyles, readCustomStyles, styleMatches } from '../../src/workbook/styles/catalog'
import { resolveThemeColor, themeById, THEMES } from '../../src/workbook/themes/catalog'
import { recolorStyle, themeColorMap } from '../../src/workbook/themes/recolor'
import { versionsToDrop } from '../../src/workbook/versions/thinning'

const office = themeById('office-2013').palette

describe('cell style catalog', () => {
  it('has Excel’s built-in styles', () => {
    for (const name of ['Normal', 'Good', 'Bad', 'Neutral', 'Input', 'Output', 'Calculation', 'Check Cell', 'Note', 'Warning Text', 'Heading 1', 'Heading 4', 'Title', 'Total', 'Accent1', '20% - Accent6', '60% - Accent3', 'Comma', 'Currency', 'Percent']) {
      expect(BUILTIN_STYLE_NAMES).toContain(name)
    }
    expect(BUILTIN_STYLE_NAMES.length).toBe(47)
  })

  it('resolves themed styles against the palette', () => {
    const styles = Object.fromEntries(builtinStyles(office).map((s) => [s.name, s]))
    expect(styles.Accent1.style.bg?.rgb).toBe('#4472C4')
    expect(styles['20% - Accent1'].style.bg?.rgb).toBe('#DAE3F3')
    expect(styles.Good.style).toMatchObject({ cl: { rgb: '#006100' }, bg: { rgb: '#C6EFCE' } })
    expect(styles['Heading 1'].style.bd?.b).toMatchObject({ s: 13, cl: { rgb: '#4472C4' } })
    const blue = Object.fromEntries(builtinStyles(themeById('blue').palette).map((s) => [s.name, s]))
    expect(blue.Accent1.style.bg?.rgb).toBe('#0F6FC6')
  })

  it('applies only the categories a style includes', () => {
    const styles = Object.fromEntries(builtinStyles(office).map((s) => [s.name, s]))
    const cell = { n: { pattern: '0.00' }, bl: 1 as const, bg: { rgb: '#FF0000' }, ht: 2 }
    const good = applyNamedStyle(cell, styles.Good)
    expect(good).toEqual({ n: { pattern: '0.00' }, ht: 2, cl: { rgb: '#006100' }, bg: { rgb: '#C6EFCE' } })
    expect(styleMatches(good, styles.Good)).toBe(true)
    expect(applyNamedStyle(cell, styles.Normal)).toBeNull()
    expect(applyNamedStyle(cell, styles.Percent)).toMatchObject({ n: { pattern: '0%' }, bl: 1 })
  })

  it('reads custom styles defensively', () => {
    expect(readCustomStyles({ custom: [{ name: ' Mine ', style: { bl: 1 } }, { name: 3 }, null] })).toEqual([
      { name: 'Mine', style: { bl: 1 }, includes: { number: true, alignment: true, font: true, border: true, fill: true } },
    ])
    expect(readCustomStyles(null)).toEqual([])
  })
})

describe('themes', () => {
  it('has about eight themes with twelve colours', () => {
    expect(THEMES.length).toBeGreaterThanOrEqual(8)
    for (const theme of THEMES) expect(theme.palette).toHaveLength(12)
  })

  it('moves theme colours to the new theme and leaves other colours alone', () => {
    const map = themeColorMap(office, themeById('green').palette)
    const accent1 = resolveThemeColor(office, { theme: 'accent1' })
    const accent1Light = resolveThemeColor(office, { theme: 'accent1', tint: 0.8 })
    const next = recolorStyle({ bg: { rgb: accent1 }, cl: { rgb: accent1Light }, bd: { b: { s: 1, cl: { rgb: '#123456' } } } }, map)
    expect(next?.bg?.rgb).toBe('#549E39')
    expect(next?.cl?.rgb).toBe(resolveThemeColor(themeById('green').palette, { theme: 'accent1', tint: 0.8 }))
    expect(next?.bd?.b?.cl?.rgb).toBe('#123456')
    expect(recolorStyle({ bg: { rgb: '#123456' } }, map)).toBeNull()
    // Black and white are the same in every theme.
    expect(map.has('#000000')).toBe(false)
    expect(map.has('#FFFFFF')).toBe(false)
  })
})

describe('version thinning', () => {
  const HOUR = 3_600_000
  const now = 1_000 * 24 * HOUR
  it('keeps the last hour, one per hour for a day, one per day after, at most 50', () => {
    const versions = [
      ...Array.from({ length: 10 }, (_, i) => ({ id: `recent${i}`, savedAt: now - i * 60_000 })),
      { id: 'h2a', savedAt: now - 2 * HOUR - 1000 },
      { id: 'h2b', savedAt: now - 2 * HOUR - 2000 },
      { id: 'd3a', savedAt: now - 3 * 24 * HOUR - 1000 },
      { id: 'd3b', savedAt: now - 3 * 24 * HOUR - 5 * HOUR },
      { id: 'saved', savedAt: now - 3 * 24 * HOUR - 6 * HOUR, keep: true },
    ]
    const dropped = versionsToDrop(versions, now)
    expect(dropped.sort()).toEqual(['d3b', 'h2b'].sort())
    const many = Array.from({ length: 70 }, (_, i) => ({ id: `v${i}`, savedAt: now - i * 1000 }))
    const gone = versionsToDrop(many, now)
    expect(gone).toHaveLength(20)
    expect(gone).toContain('v69')
    expect(gone).not.toContain('v0')
  })
})
