import { existsSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { checkDist } from '../../scripts/ai-check-dist.mjs'
import { containsAiFormula } from '../../src/ai/index'

describe('built app', () => {
  // Runs after `npm run build`; the script is also run by hand (node scripts/ai-check-dist.mjs).
  it.skipIf(!existsSync('dist'))('contains no API key', () => {
    const result = checkDist()
    expect(result.problems).toEqual([])
    expect(result.scanned).toBeGreaterThan(0)
  })
})

describe('=AI() consent detection', () => {
  const book = (f: string) => ({ sheets: { s: { cellData: { 0: { 0: { f } } } } } })
  it('finds AI() calls but not AI1 references or other names', () => {
    expect(containsAiFormula(book('=AI("x", A1)'))).toBe(true)
    expect(containsAiFormula(book('=1+ai ("x")'))).toBe(true)
    expect(containsAiFormula(book('=AI1+2'))).toBe(false)
    expect(containsAiFormula(book('=MYAI(1)'))).toBe(false)
    expect(containsAiFormula(book('=SUM(AI1:AI4)'))).toBe(false)
  })
})
