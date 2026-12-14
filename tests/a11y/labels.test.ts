import { describe, expect, it } from 'vitest'
import { containsWords } from '../../src/a11y/labels'

describe('ribbon labels: visible text as whole words of the accessible name', () => {
  it('matches whole words, case ignored', () => {
    expect(containsWords('Get Data, Load data from a web address', 'Get Data')).toBe(true)
    expect(containsWords('Sort the selection', 'sort')).toBe(true)
    expect(containsWords('Share…', 'Share…')).toBe(true)
    expect(containsWords('Lookup & Reference', 'Lookup & Reference')).toBe(true)
  })

  it('does not count a word inside a longer word (axe label-content-name-mismatch)', () => {
    expect(containsWords('Insert subtotals and a grand total', 'Subtotal')).toBe(false)
    expect(containsWords('Refresh All Connections', 'Refresh All')).toBe(true)
    expect(containsWords('Data validation', 'Data Validation (x)')).toBe(false)
  })
})
