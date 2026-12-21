import { describe, expect, it } from 'vitest'
import { cellDistance, easeOut, GLIDE_FAST_MS, GLIDE_MAX_CELLS, GLIDE_MS, glideAt, shouldGlide, type GlideInput, type GlideRange } from '../../src/univer/glide'

/** A one-cell selection on a grid of 100 × 20 px cells. */
const cell = (row: number, column: number): GlideRange => ({
  startRow: row,
  endRow: row,
  startColumn: column,
  endColumn: column,
  startX: column * 100,
  endX: (column + 1) * 100,
  startY: row * 20,
  endY: (row + 1) * 20,
})

const input = (over: Partial<GlideInput> = {}): GlideInput => ({
  enabled: true,
  from: cell(1, 1),
  to: cell(2, 1),
  sameSheet: true,
  sinceLast: 500,
  dragging: false,
  keyRepeat: false,
  ...over,
})

describe('the glide curve', () => {
  it('eases out: fast at first, lands gently, clamped to 0..1', () => {
    expect(easeOut(0)).toBe(0)
    expect(easeOut(1)).toBe(1)
    expect(easeOut(0.5)).toBeCloseTo(0.875)
    expect(easeOut(-1)).toBe(0)
    expect(easeOut(2)).toBe(1)
  })

  it('moves every edge from the old cell to the new one', () => {
    const from = cell(1, 1)
    const to = cell(2, 3)
    expect(glideAt(from, to, 0)).toEqual({ rect: { startX: 100, startY: 20, endX: 200, endY: 40 }, done: false })
    const half = glideAt(from, to, GLIDE_MS / 2)
    expect(half.done).toBe(false)
    expect(half.rect.startX).toBeCloseTo(100 + 200 * 0.875)
    expect(half.rect.startY).toBeCloseTo(20 + 20 * 0.875)
    // Between the two cells, never past the target.
    for (let t = 0; t < GLIDE_MS; t += 10) {
      const { rect } = glideAt(from, to, t)
      expect(rect.startX).toBeGreaterThanOrEqual(100)
      expect(rect.startX).toBeLessThanOrEqual(300)
    }
  })

  it('lands exactly on the target when the time is up', () => {
    const to = cell(2, 3)
    expect(glideAt(cell(1, 1), to, GLIDE_MS)).toEqual({ rect: { startX: 300, startY: 40, endX: 400, endY: 60 }, done: true })
    expect(glideAt(cell(1, 1), to, GLIDE_MS * 5).done).toBe(true)
  })

  it('retargets from where the rectangle is drawn, without jumping back', () => {
    // B2 → B3, and at 60 ms a second move to B4 arrives.
    const first = glideAt(cell(1, 1), cell(2, 1), 60)
    const drawn = first.rect
    expect(drawn.startY).toBeGreaterThan(20)
    expect(drawn.startY).toBeLessThan(40)
    // The second glide starts where the first one was drawn.
    const second = glideAt(drawn, cell(3, 1), 0)
    expect(second.rect.startY).toBeCloseTo(drawn.startY)
    // …and keeps going forward until it lands on B4.
    let y = drawn.startY
    for (let t = 10; t <= GLIDE_MS; t += 10) {
      const next = glideAt(drawn, cell(3, 1), t).rect.startY
      expect(next).toBeGreaterThanOrEqual(y)
      y = next
    }
    expect(y).toBe(60)
  })

  it('grows a range when Shift+arrow extends it', () => {
    const from = cell(1, 1)
    const to = { ...cell(1, 1), endRow: 2, endY: 60 }
    const mid = glideAt(from, to, GLIDE_MS / 2).rect
    expect(mid.startY).toBe(20)
    expect(mid.endY).toBeGreaterThan(40)
    expect(mid.endY).toBeLessThan(60)
  })
})

describe('when a selection glides', () => {
  it('glides for an ordinary move (arrow, Tab, Enter, a click)', () => {
    expect(shouldGlide(input())).toBe(true)
    expect(shouldGlide(input({ to: cell(1, 2) }))).toBe(true)
  })

  it('jumps when Animations is off, with reduced motion or in the phone layout', () => {
    expect(shouldGlide(input({ enabled: false }))).toBe(false)
  })

  it('jumps for a held key and for moves in quick succession', () => {
    expect(shouldGlide(input({ keyRepeat: true }))).toBe(false)
    expect(shouldGlide(input({ sinceLast: GLIDE_FAST_MS - 1 }))).toBe(false)
    expect(shouldGlide(input({ sinceLast: GLIDE_FAST_MS }))).toBe(true)
  })

  it('jumps more than 25 rows or columns (Ctrl+arrow, Ctrl+A)', () => {
    expect(shouldGlide(input({ to: cell(1 + GLIDE_MAX_CELLS, 1) }))).toBe(true)
    expect(shouldGlide(input({ to: cell(2 + GLIDE_MAX_CELLS, 1) }))).toBe(false)
    expect(shouldGlide(input({ to: cell(1, 40) }))).toBe(false)
    expect(cellDistance(cell(1, 1), { ...cell(1, 1), endRow: 1000 })).toBe(999)
  })

  it('jumps while the pointer drags, on another sheet, and for a new rectangle', () => {
    expect(shouldGlide(input({ dragging: true }))).toBe(false)
    expect(shouldGlide(input({ sameSheet: false }))).toBe(false)
    expect(shouldGlide(input({ from: null }))).toBe(false)
    expect(shouldGlide(input({ from: { ...cell(0, 0), endX: 0, endY: 0 } }))).toBe(false)
  })

  it('does not glide when only the drawing changed (zoom, a resized column)', () => {
    expect(shouldGlide(input({ to: { ...cell(1, 1), endX: 260 } }))).toBe(false)
  })
})
