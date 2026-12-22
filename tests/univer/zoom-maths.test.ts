import { describe, expect, it } from 'vitest'
import { clampZoom, easeZoom, isNotch, pointUnder, restZoom, scrollFor, scrollIndex, wheelPixels, zoomTarget } from '../../src/univer/zoom-maths'

describe('smooth zoom maths', () => {
  it('reads a wheel delta in pixels whatever the unit', () => {
    expect(wheelPixels({ deltaX: 0, deltaY: 3, deltaMode: 0 })).toBe(3)
    expect(wheelPixels({ deltaX: 0, deltaY: -3, deltaMode: 1 })).toBe(-48)
    expect(wheelPixels({ deltaX: 5, deltaY: 1, deltaMode: 0 })).toBe(5)
  })

  it('multiplies the zoom: the same gesture is the same share at any zoom, and undoes itself', () => {
    const up = zoomTarget(1, -2)
    expect(up).toBeCloseTo(Math.exp(0.02), 10)
    expect(zoomTarget(2, -2) / 2).toBeCloseTo(up, 10)
    expect(zoomTarget(up, 2)).toBeCloseTo(1, 10)
    // A wheel notch is about 10%, and a wild delta is capped.
    expect(isNotch(100)).toBe(true)
    expect(isNotch(4)).toBe(false)
    expect(zoomTarget(1, -100)).toBeCloseTo(Math.exp(0.1), 10)
    expect(zoomTarget(1, -5000)).toBeCloseTo(Math.exp(0.3), 10)
    expect(zoomTarget(1, 30)).toBeCloseTo(Math.exp(-0.12), 10)
    expect(zoomTarget(3.99, -5000)).toBe(4)
    expect(clampZoom(0.01)).toBe(0.1)
  })

  it('eases to the target and lands on it', () => {
    let zoom = 1
    const seen: number[] = []
    for (let i = 0; i < 40 && zoom !== 1.5; i++) seen.push((zoom = easeZoom(zoom, 1.5)))
    expect(zoom).toBe(1.5)
    expect(seen.length).toBeLessThan(15)
    // Every frame moves the same way, never past the target.
    for (let i = 1; i < seen.length; i++) expect(seen[i]).toBeGreaterThan(seen[i - 1])
  })

  it('rests on whole percents and snaps to 100% when it ends beside it', () => {
    expect(restZoom(1.2345)).toBe(1.23)
    expect(restZoom(1.026)).toBe(1)
    expect(restZoom(0.975)).toBe(1)
    expect(restZoom(1.04)).toBe(1.04)
  })

  it('keeps the point under the pointer, and leaves the scroll alone over a header or frozen pane', () => {
    const view = { scroll: 500, fixed: 46, origin: 0 }
    const point = pointUnder(view, 446, 1)!
    expect(point).toBe(900)
    // At 200% the same sheet pixel is under the same screen pixel.
    const scroll = scrollFor(view, 446, point, 2)
    expect(pointUnder({ ...view, scroll }, 446, 2)).toBe(900)
    // Zooming out near the start cannot scroll before the first column.
    expect(scrollFor({ scroll: 10, fixed: 46, origin: 0 }, 446, 20, 0.5)).toBe(0)
    expect(pointUnder(view, 20, 1)).toBeNull()
    // Frozen columns: the scrolling part starts after them.
    expect(scrollFor({ scroll: 300, fixed: 246, origin: 200 }, 300, 210, 0.5)).toBe(200)
  })

  it('turns a scroll into the first column in view and the offset into it', () => {
    const ends = [100, 200, 300, 400]
    expect(scrollIndex(ends, 0)).toEqual({ index: 0, offset: 0 })
    expect(scrollIndex(ends, 250)).toEqual({ index: 2, offset: 50 })
    expect(scrollIndex(ends, 200)).toEqual({ index: 2, offset: 0 })
  })
})
