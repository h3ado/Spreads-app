import { describe, expect, it } from 'vitest'
import { clampToFreeze } from '../../src/univer/freeze-overflow'

describe('overflowing text stops at the freeze line', () => {
  const freeze = { xSplit: 1, startColumn: 1 }
  it('keeps a frozen cell\'s overflow inside the frozen columns', () => {
    expect(clampToFreeze({ startColumn: 0, endColumn: 6 }, 0, freeze)).toEqual({ startColumn: 0, endColumn: 0 })
    expect(clampToFreeze({ startColumn: 0, endColumn: 4 }, 0, { xSplit: 3, startColumn: 3 })).toEqual({ startColumn: 0, endColumn: 2 })
  })
  it('keeps a scrolling cell from overflowing back into the frozen columns', () => {
    expect(clampToFreeze({ startColumn: 0, endColumn: 3 }, 3, freeze)).toEqual({ startColumn: 1, endColumn: 3 })
  })
  it('changes nothing without frozen columns', () => {
    expect(clampToFreeze({ startColumn: 0, endColumn: 6 }, 0, { xSplit: 0, startColumn: 0 })).toEqual({ startColumn: 0, endColumn: 6 })
    expect(clampToFreeze({ startColumn: 2, endColumn: 5 }, 2, null)).toEqual({ startColumn: 2, endColumn: 5 })
  })
})
