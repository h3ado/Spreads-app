/**
 * The row and column headers of the selected cells get a clear grey band, as in Excel. Univer
 * fills them with the selection colour at 7%, which is barely there in every theme. One prototype
 * patch on SelectionControl, no fork: after Univer has laid the header band out, its fill is
 * replaced. A whole selected row or column keeps Univer's own stronger tint. The canvas maps
 * colours for the dark schemes itself, so one neutral shade serves every theme.
 */
import { SelectionControl } from '@univerjs/preset-sheets-core'

const PATCHED = Symbol.for('spreads.header-highlight')
/** Neutral ink at 22%: about #d5d6d7 on a white header, and its mirror on a dark one. */
export const HEADER_BAND = 'rgba(32, 33, 36, 0.22)'
export const HEADER_BAND_ON_DARK = 'rgba(255, 255, 255, 0.26)'
/** Univer's RANGE_TYPE: 1 is whole rows, 2 whole columns, 3 the whole sheet. */
const WHOLE = new Set([1, 2, 3])

interface ControlLike {
  _selectionRenderModel?: { rangeType?: number }
  _columnHeaderBackground?: { setProps(props: { fill: string }): void }
  _rowHeaderBackground?: { setProps(props: { fill: string }): void }
  _columnHeaderGroup?: { makeDirty(dirty: boolean): void }
  _rowHeaderGroup?: { makeDirty(dirty: boolean): void }
}

export function installHeaderHighlight(): void {
  const proto = SelectionControl.prototype as unknown as { _updateHeaderBackground?: (this: ControlLike, style: unknown) => void; [PATCHED]?: boolean }
  const original = proto._updateHeaderBackground
  // If Univer's private method changes, the bands simply stay as Univer draws them.
  if (proto[PATCHED] || typeof original !== 'function') return
  proto._updateHeaderBackground = function (style) {
    original.call(this, style)
    const type = this._selectionRenderModel?.rangeType ?? 0
    // Dark headers over a white sheet (the Dark theme's default): the band lightens instead.
    const band = document.documentElement.hasAttribute('data-white-sheet') ? HEADER_BAND_ON_DARK : HEADER_BAND
    if (!WHOLE.has(type)) this._columnHeaderBackground?.setProps({ fill: band })
    if (!WHOLE.has(type)) this._rowHeaderBackground?.setProps({ fill: band })
    this._columnHeaderGroup?.makeDirty(true)
    this._rowHeaderGroup?.makeDirty(true)
  }
  proto[PATCHED] = true
}
