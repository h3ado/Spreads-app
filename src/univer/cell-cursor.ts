/**
 * The pointer over the grid is a plus (CSS `cell`, the thick Excel cross), not an arrow.
 *
 * Univer sets the canvas cursor itself as the pointer moves (resize arrows on header edges, a move
 * cursor on a selection's border, a hand on links, the plus only while Format Painter is on). Only
 * its plain "default" is swapped, and only on the sheet's own canvas, so every other cursor stays.
 */
import { Engine } from '@univerjs/engine-render'

const PATCHED = Symbol.for('spreads.cell-cursor')
const SHEET_CANVAS = /^univer-sheet-main-canvas/

/** The cursor to show for what Univer asked for, on a canvas with this element id. */
export function gridCursor(requested: string, canvasId: string): string {
  return (requested === 'default' || requested === '') && SHEET_CANVAS.test(canvasId) ? 'cell' : requested
}

export function installCellCursor(): void {
  const proto = Engine.prototype as unknown as {
    setCanvasCursor(this: { getCanvas(): { getCanvasEle(): HTMLCanvasElement } }, val: string): void
    [PATCHED]?: boolean
  }
  if (proto[PATCHED] || typeof proto.setCanvasCursor !== 'function') return
  const original = proto.setCanvasCursor
  proto.setCanvasCursor = function (val) {
    let id = ''
    try {
      id = this.getCanvas().getCanvasEle().id
    } catch {
      // No canvas yet: let Univer handle it.
    }
    original.call(this, gridCursor(val, id))
  }
  proto[PATCHED] = true
}
