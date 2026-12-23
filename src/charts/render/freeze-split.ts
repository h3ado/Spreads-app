/**
 * A chart that lies across the freeze line, as Excel shows it: the part over the frozen rows and
 * columns stays put and the rest scrolls away under the line. Univer only makes the chart's box
 * shorter while the sheet scrolls, so the chart stood still and was wiped out from its bottom edge.
 *
 * The plot is moved by the scrolled distance and clipped at the line; the part over the frozen
 * panes is a copy of the plot's canvases, since one element cannot be shown at two offsets.
 */
import { IRenderManagerService, SheetSkeletonManagerService } from '@univerjs/preset-sheets-core'
import type { Injector } from '@univerjs/presets'

export interface FreezeSplit {
  /** Pixels of the chart left of, and above, the freeze line (0 when it does not cross it that way). */
  frozenX: number
  frozenY: number
  /** Pixels the scrolling pane has moved. */
  scrolledX: number
  scrolledY: number
}

/** One axis: `start`/`end` of the chart and the frozen band's `from`/`to` in sheet pixels, `scroll` the main viewport's. */
export function splitAxis(start: number, end: number, from: number, to: number, scroll: number): { frozen: number; scrolled: number } {
  if (to <= from || start >= to || end <= to) return { frozen: 0, scrolled: 0 }
  // The box's own start is cut by the header when the frozen band begins further down the sheet.
  const frozen = to - Math.max(start, from)
  return { frozen, scrolled: Math.min(Math.max(0, scroll - from), end - to) }
}

/** How a chart is split now, in screen pixels; null when it lies on one side of the freeze lines or nothing is scrolled. */
export function freezeSplitOf(injector: Injector, unitId: string, box: { left: number; top: number; width: number; height: number }): FreezeSplit | null {
  const render = injector.get(IRenderManagerService).getRenderUnitById(unitId)
  const skeleton = render?.with(SheetSkeletonManagerService).getCurrentSkeleton()
  const freeze = skeleton?.worksheet.getFreeze()
  if (!render || !skeleton || !freeze || (freeze.xSplit <= 0 && freeze.ySplit <= 0)) return null
  const main = render.scene.getViewport('viewMain')
  if (!main) return null
  const { rowHeaderWidth, columnHeaderHeight } = skeleton
  const x = freeze.xSplit > 0
    ? splitAxis(box.left - rowHeaderWidth, box.left + box.width - rowHeaderWidth, skeleton.colStartX(freeze.startColumn - freeze.xSplit), skeleton.colStartX(freeze.startColumn), main.viewportScrollX)
    : { frozen: 0, scrolled: 0 }
  const y = freeze.ySplit > 0
    ? splitAxis(box.top - columnHeaderHeight, box.top + box.height - columnHeaderHeight, skeleton.rowStartY(freeze.startRow - freeze.ySplit), skeleton.rowStartY(freeze.startRow), main.viewportScrollY)
    : { frozen: 0, scrolled: 0 }
  if (!x.scrolled && !y.scrolled) return null
  const { scaleX, scaleY } = render.scene.getAncestorScale()
  return { frozenX: x.frozen * scaleX, frozenY: y.frozen * scaleY, scrolledX: x.scrolled * scaleX, scrolledY: y.scrolled * scaleY }
}

/** Shows `frame` (the chart's box) and the plot inside it as `split` says, or whole again. `zoom` is the plot's own scale. */
export function applyFreezeSplit(frame: HTMLElement, plot: HTMLElement, split: FreezeSplit | null, zoom: number): void {
  let copy = frame.querySelector<HTMLCanvasElement>(':scope > .sc-chart__frozen')
  if (!split) {
    if (!copy) return
    copy.remove()
    for (const name of ['width', 'height']) frame.style.removeProperty(name)
    for (const name of ['translate', 'clip-path']) plot.style.removeProperty(name)
    return
  }
  const { frozenX, frozenY, scrolledX, scrolledY } = split
  frame.style.width = `calc(100% - ${scrolledX}px)`
  frame.style.height = `calc(100% - ${scrolledY}px)`
  plot.style.translate = `${-scrolledX}px ${-scrolledY}px`
  plot.style.clipPath = `inset(${frozenY ? (frozenY + scrolledY) / zoom : 0}px 0 0 ${frozenX ? (frozenX + scrolledX) / zoom : 0}px)`
  if (!copy) {
    copy = document.createElement('canvas')
    copy.className = 'sc-chart__frozen'
    copy.setAttribute('aria-hidden', 'true')
    plot.after(copy)
  }
  const layers = [...plot.querySelectorAll('canvas')]
  const width = frame.clientWidth
  const height = frame.clientHeight
  if (!layers.length || !width || !height) return
  // Drawn pixels of the plot to one pixel on screen.
  const ratio = layers[0].width / (parseFloat(plot.style.width) * zoom)
  if (!Number.isFinite(ratio) || ratio <= 0) return
  copy.width = Math.round(width * ratio)
  copy.height = Math.round(height * ratio)
  copy.style.width = `${width}px`
  copy.style.height = `${height}px`
  const context = copy.getContext('2d')
  if (!context) return
  context.fillStyle = getComputedStyle(frame).backgroundColor
  const bands: Array<[number, number, number, number, number, number]> = [
    // From x, y in the chart; to x, y in the box; width, height.
    [0, 0, 0, 0, frozenX, frozenY],
    [frozenX + scrolledX, 0, frozenX, 0, width - frozenX, frozenY],
    [0, frozenY + scrolledY, 0, frozenY, frozenX, height - frozenY],
  ]
  for (const [fromX, fromY, toX, toY, w, h] of bands) {
    if (w <= 0 || h <= 0) continue
    const target = [toX * ratio, toY * ratio, w * ratio, h * ratio] as const
    context.fillRect(...target)
    for (const layer of layers) context.drawImage(layer, fromX * ratio, fromY * ratio, w * ratio, h * ratio, ...target)
  }
}
