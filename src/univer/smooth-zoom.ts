/**
 * Smooth zoom on the grid (the maths and the reasons are in ./zoom-maths.ts): Ctrl or ⌘ with the
 * wheel, and a trackpad pinch (which the browser reports as Ctrl + wheel).
 *
 * A capture-phase listener takes the event before Univer's own wheel zoom, gathers a frame's worth
 * of events, and applies one zoom and one scroll per frame through Univer's commands, so undo,
 * the status bar's slider and everything that listens for zoom keep working.
 */
import type { FUniver, IDisposable } from '@univerjs/presets'
import { motionOn } from '../app/motion'
import { easeZoom, isNotch, pointUnder, restZoom, scrollFor, scrollIndex, wheelPixels, zoomTarget } from './zoom-maths'

/** The operation, not the command: the command answers with a promise, and a frame cannot wait for one. */
const ZOOM_COMMAND = 'sheet.operation.set-zoom-ratio'
const SCROLL_COMMAND = 'sheet.command.scroll-view'
/** A gesture is over when no wheel event has come for this long. */
const REST_MS = 160

interface Skeleton { rowHeaderWidth: number; columnHeaderHeight: number; rowHeightAccumulation: number[]; columnWidthAccumulation: number[] }

export function installSmoothZoom(api: FUniver): IDisposable {
  let target = 0
  let frame = 0
  let rest: ReturnType<typeof setTimeout> | undefined
  let eased = false
  /** The sheet point held under the pointer for the length of one gesture. */
  let anchor: { x: number; y: number; pointX: number | null; pointY: number | null } | null = null

  const sheetOf = () => api.getActiveWorkbook()?.getActiveSheet() ?? null

  const view = () => {
    const sheet = sheetOf()
    const skeleton = sheet?.getSkeleton() as unknown as Skeleton | null | undefined
    if (!sheet || !skeleton?.columnWidthAccumulation || !skeleton.rowHeightAccumulation) return null
    const end = (ends: number[], index: number) => (index <= 0 ? 0 : ends[Math.min(index, ends.length) - 1] ?? 0)
    const scroll = sheet.getScrollState()
    const freeze = sheet.getFreeze()
    const axis = (ends: number[], header: number, first: number, offset: number, split: number, start: number) => {
      const origin = split > 0 ? end(ends, start) : 0
      const frozen = split > 0 ? origin - end(ends, start - split) : 0
      return { ends, view: { scroll: end(ends, first) + offset, fixed: header + frozen, origin } }
    }
    return {
      sheet,
      x: axis(skeleton.columnWidthAccumulation, skeleton.rowHeaderWidth, scroll.sheetViewStartColumn, scroll.offsetX, freeze.xSplit, freeze.startColumn),
      y: axis(skeleton.rowHeightAccumulation, skeleton.columnHeaderHeight, scroll.sheetViewStartRow, scroll.offsetY, freeze.ySplit, freeze.startRow),
    }
  }

  const apply = (zoom: number): boolean => {
    const now = view()
    if (!now) return false
    const from = now.sheet.getZoom() || 1
    if (zoom === from) return true
    const ids = { unitId: api.getActiveWorkbook()!.getId(), subUnitId: now.sheet.getSheetId() }
    // As Univer's own zoom: not while a cell is being edited.
    if ((api.getActiveWorkbook() as unknown as { isCellEditing?: () => boolean }).isCellEditing?.()) return false
    if (!api.syncExecuteCommand(ZOOM_COMMAND, { ...ids, zoomRatio: zoom })) return false
    if (!anchor) return true
    const column = anchor.pointX === null ? null : scrollIndex(now.x.ends, scrollFor(now.x.view, anchor.x, anchor.pointX, zoom))
    const row = anchor.pointY === null ? null : scrollIndex(now.y.ends, scrollFor(now.y.view, anchor.y, anchor.pointY, zoom))
    if (column || row) {
      api.syncExecuteCommand(SCROLL_COMMAND, {
        ...(column ? { sheetViewStartColumn: column.index, offsetX: column.offset } : {}),
        ...(row ? { sheetViewStartRow: row.index, offsetY: row.offset } : {}),
      })
    }
    return true
  }

  const step = () => {
    frame = 0
    const sheet = sheetOf()
    if (!sheet || !target) return
    const current = sheet.getZoom() || 1
    const next = eased && motionOn() ? easeZoom(current, target) : target
    if (!apply(next)) {
      target = 0
      return
    }
    if (next !== target) frame = requestAnimationFrame(step)
  }

  const settle = () => {
    rest = undefined
    const sheet = sheetOf()
    if (sheet && target) {
      cancelAnimationFrame(frame)
      frame = 0
      apply(restZoom(target))
    }
    target = 0
    anchor = null
  }

  const onWheel = (event: WheelEvent) => {
    if (!(event.ctrlKey || event.metaKey)) return
    const canvas = (event.target as Element | null)?.closest?.('canvas[id^="univer-sheet-main-canvas"]') as HTMLElement | null
    if (!canvas) return
    const now = view()
    if (!now) return
    // Ours from here: the page must not zoom, and Univer's wheel zoom must not run as well.
    event.preventDefault()
    event.stopImmediatePropagation()
    const pixels = wheelPixels(event)
    if (!pixels) return
    const zoom = now.sheet.getZoom() || 1
    if (!anchor) {
      const box = canvas.getBoundingClientRect()
      const x = event.clientX - box.left
      const y = event.clientY - box.top
      anchor = { x, y, pointX: pointUnder(now.x.view, x, zoom), pointY: pointUnder(now.y.view, y, zoom) }
    }
    target = zoomTarget(target || zoom, pixels)
    eased = isNotch(pixels)
    if (!frame) frame = requestAnimationFrame(step)
    if (rest) clearTimeout(rest)
    rest = setTimeout(settle, REST_MS)
  }

  window.addEventListener('wheel', onWheel, { capture: true, passive: false })
  return {
    dispose: () => {
      window.removeEventListener('wheel', onWheel, { capture: true })
      cancelAnimationFrame(frame)
      if (rest) clearTimeout(rest)
    },
  }
}
