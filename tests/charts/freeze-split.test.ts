import { describe, expect, it } from 'vitest'
import { splitAxis } from '../../src/charts/render/freeze-split'

describe('splitAxis: a chart across a freeze line', () => {
  it('leaves a chart on one side of the line whole', () => {
    expect(splitAxis(0, 80, 0, 100, 40)).toEqual({ frozen: 0, scrolled: 0 })
    expect(splitAxis(100, 300, 0, 100, 40)).toEqual({ frozen: 0, scrolled: 0 })
    expect(splitAxis(20, 300, 0, 0, 40)).toEqual({ frozen: 0, scrolled: 0 })
  })
  it('keeps the frozen part and moves the rest by the scroll, until only the frozen part is left', () => {
    expect(splitAxis(20, 300, 0, 100, 0)).toEqual({ frozen: 80, scrolled: 0 })
    expect(splitAxis(20, 300, 0, 100, 60)).toEqual({ frozen: 80, scrolled: 60 })
    expect(splitAxis(20, 300, 0, 100, 5000)).toEqual({ frozen: 80, scrolled: 200 })
  })
  it('counts from the first frozen row when rows above it are out of view', () => {
    expect(splitAxis(20, 300, 50, 150, 50)).toEqual({ frozen: 100, scrolled: 0 })
    expect(splitAxis(80, 300, 50, 150, 70)).toEqual({ frozen: 70, scrolled: 20 })
  })
})
