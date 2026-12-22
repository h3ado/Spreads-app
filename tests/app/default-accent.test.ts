import { describe, expect, it } from 'vitest'
import { DEFAULT_ACCENT, canvasDarkInput, effectiveAccent } from '../../src/app/accent'

/** Univer's dark-mode canvas flip (core invertColorByMatrix): c' = c + 1 − ⅔(r+g+b). */
function univerFlip(hex: string): string {
  const rgb = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)
  const shift = 1 - (2 / 3) * (rgb[0] + rgb[1] + rgb[2])
  return `#${rgb.map((c) => Math.round(Math.min(1, Math.max(0, c + shift)) * 255).toString(16).padStart(2, '0')).join('')}`
}

describe('default accent', () => {
  it('is the Home screen green in light and dark, and the fixed-look themes keep their own', () => {
    expect(DEFAULT_ACCENT).toBe('#1d6f42')
    expect(effectiveAccent(null, null, 'light')).toBe('#1d6f42')
    // Blackout has its own blue accent.
    expect(effectiveAccent(null, 'blackout', 'dark')).toBe('#2563eb')
    for (const variant of ['paper', 'stealth', 'terminal']) expect(effectiveAccent(null, variant, 'dark')).toBeNull()
    expect(effectiveAccent('#7c3aed', 'terminal', 'dark')).toBe('#7c3aed')
  })

  it('pre-flips the dark-mode selection colour so the canvas draws the accent itself', () => {
    for (const hex of ['#1d6f42', '#3370ff', '#7c3aed']) {
      const drawn = univerFlip(canvasDarkInput(hex))
      const diff = [1, 3, 5].map((i) => Math.abs(parseInt(drawn.slice(i, i + 2), 16) - parseInt(hex.slice(i, i + 2), 16)))
      expect(Math.max(...diff)).toBeLessThanOrEqual(1)
    }
  })
})
