import { describe, expect, it } from 'vitest'
import { accentCssVars, accentFor, accentScale, contrast, mix, normaliseAccent } from '../../src/app/accent'
import { resolvedColorScheme, themeVariant } from '../../src/app/theme'
import { parseUiSettings } from '../../src/app/ui-settings'
import { variantPalette } from '../../src/workbook/darkmode'

describe('accent colour', () => {
  it('accepts only #rrggbb, lower-cased', () => {
    expect(normaliseAccent('#7C3AED')).toBe('#7c3aed')
    expect(normaliseAccent('red')).toBeNull()
    expect(normaliseAccent('#fff')).toBeNull()
    expect(normaliseAccent(42)).toBeNull()
  })

  it('is stored with the UI settings, null by default, bad values dropped', () => {
    expect(parseUiSettings(null).accent).toBeNull()
    expect(parseUiSettings(JSON.stringify({ accent: '#16A34A' })).accent).toBe('#16a34a')
    expect(parseUiSettings(JSON.stringify({ accent: 'url(x)' })).accent).toBeNull()
  })

  it('mixes and measures contrast like WCAG', () => {
    expect(mix('#000000', '#ffffff', 0.5)).toBe('#808080')
    expect(contrast('#767676', '#ffffff')).toBeCloseTo(4.54, 2)
  })

  it('picks readable text on the accent and lifts dark accents in dark mode', () => {
    expect(accentCssVars('#1d4ed8', 'light')['--sa-accent-text']).toBe('#ffffff')
    expect(accentCssVars('#facc15', 'light')['--sa-accent-text']).toBe('#111111')
    expect(accentFor('#1e1b4b', 'dark')).not.toBe('#1e1b4b')
    expect(accentFor('#1e1b4b', 'light')).toBe('#1e1b4b')
  })

  it('becomes Univer\'s primary scale, also on Paper, and leaves the palette alone without one', () => {
    const base = { primary: { 500: '#2c53f1', 50: '#eef' }, gray: { 0: '#fff' }, indigo: {} }
    expect(variantPalette(base, null, null)).toBe(base)
    const green = variantPalette(base, null, '#16a34a') as { primary: Record<number, string> }
    expect(green.primary[500]).toBe('#16a34a')
    expect(green.primary).toEqual(expect.objectContaining(accentScale('#16a34a')))
    const paper = variantPalette(base, 'paper', '#db2777') as { primary: Record<number, string>; gray: Record<number, string> }
    expect(paper.primary[500]).toBe('#db2777')
    expect(paper.gray[0]).toBe('#F4F1EA')
  })

  it('Stealth is a dark scheme with greyscale accents, and a stored choice', () => {
    expect(resolvedColorScheme('stealth')).toBe('dark')
    expect(themeVariant('stealth')).toBe('stealth')
    expect(parseUiSettings(JSON.stringify({ theme: 'stealth' })).theme).toBe('stealth')
    const base = { primary: { 500: '#2c53f1' }, gray: { 900: '#111' }, indigo: {} }
    const stealth = variantPalette(base, 'stealth') as { primary: Record<number, string>; gray: Record<number, string> }
    expect(stealth.primary[500]).toBe('#707070')
    expect(stealth.gray[900]).toBe('#000000')
  })
})
