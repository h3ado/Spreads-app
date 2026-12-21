import { describe, expect, it } from 'vitest'
import { gridCursor } from '../../src/univer/cell-cursor'

describe('the pointer over the grid', () => {
  const sheet = 'univer-sheet-main-canvas_workbook-1'
  it('is a plus where Univer would show the plain arrow', () => {
    expect(gridCursor('default', sheet)).toBe('cell')
    expect(gridCursor('', sheet)).toBe('cell')
  })
  it('keeps every other cursor, and other canvases\' arrows', () => {
    for (const c of ['col-resize', 'row-resize', 'move', 'pointer', 'text', 'grab', 'cell']) expect(gridCursor(c, sheet)).toBe(c)
    expect(gridCursor('default', 'univer-doc-main-canvas_x')).toBe('default')
  })
})
