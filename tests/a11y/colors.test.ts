import { describe, expect, it } from 'vitest'
import { contrastRatio, formatRatio, isLargeText, luminance, parseColor, requiredRatio, suggestColor, toHex } from '../../src/a11y/colors'

const c = (hex: string) => parseColor(hex)!

describe('WCAG contrast maths', () => {
  it('parses the colour forms cell styles use', () => {
    expect(parseColor('#767676')).toEqual([118, 118, 118])
    expect(parseColor('#fff')).toEqual([255, 255, 255])
    expect(parseColor('rgb(255, 0, 0)')).toEqual([255, 0, 0])
    expect(parseColor('FF0000')).toEqual([255, 0, 0])
    expect(parseColor('')).toBeNull()
    expect(parseColor('not a colour')).toBeNull()
  })

  it('computes relative luminance at the ends of the scale', () => {
    expect(luminance(c('#000000'))).toBe(0)
    expect(luminance(c('#ffffff'))).toBeCloseTo(1, 10)
  })

  it('matches the WCAG examples', () => {
    expect(contrastRatio(c('#000'), c('#fff'))).toBeCloseTo(21, 5)
    // #767676 is the classic lightest grey that passes on white: 4.54:1.
    expect(contrastRatio(c('#767676'), c('#ffffff'))).toBeCloseTo(4.54, 2)
    expect(formatRatio(contrastRatio(c('#767676'), c('#ffffff')))).toBe('4.54:1')
    // #777777 just fails (4.48:1).
    expect(contrastRatio(c('#777777'), c('#ffffff'))).toBeLessThan(4.5)
    // Order does not matter.
    expect(contrastRatio(c('#fff'), c('#767676'))).toBeCloseTo(contrastRatio(c('#767676'), c('#fff')), 10)
    // White on Excel's default blue accent #4472C4: 4.68:1.
    expect(contrastRatio(c('#ffffff'), c('#4472c4'))).toBeCloseTo(4.68, 1)
  })

  it('applies the large-text threshold at 18 pt, or 14 pt bold', () => {
    expect(requiredRatio(11, false)).toBe(4.5)
    expect(requiredRatio(14, false)).toBe(4.5)
    expect(requiredRatio(14, true)).toBe(3)
    expect(requiredRatio(18, false)).toBe(3)
    expect(isLargeText(13.5, true)).toBe(false)
  })

  it('suggests the nearest passing font colour, keeping the hue', () => {
    const fg = c('#ff9999')
    const bg = c('#ffffff')
    const suggestion = suggestColor(fg, bg, 4.5)!
    expect(contrastRatio(suggestion, bg)).toBeGreaterThanOrEqual(4.5)
    // Darker red, not black.
    expect(suggestion[0]).toBeGreaterThan(suggestion[1])
    expect(contrastRatio(suggestion, bg)).toBeLessThan(5)
    // Light text on a dark fill is made lighter.
    const onDark = suggestColor(c('#555555'), c('#222222'), 4.5)!
    expect(luminance(onDark)).toBeGreaterThan(luminance(c('#555555')))
    expect(contrastRatio(onDark, c('#222222'))).toBeGreaterThanOrEqual(4.5)
    // A colour that already passes is kept.
    expect(toHex(suggestColor(c('#000000'), bg, 4.5)!)).toBe('#000000')
  })
})
