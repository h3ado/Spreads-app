/**
 * What the pages show: the sheet as printing reads it (../source.ts, ../layout.ts, ../html.ts),
 * kept between redraws so that typing stays quick on a big sheet. Row and column sizes are read
 * again only when they change, the used range only when a change touches its edge, and a chart is
 * drawn again only a moment after the cells rest.
 */
import type { Injector, Workbook, Worksheet } from '@univerjs/presets'
import { CHART_COMPONENT_KEY } from '../../charts/catalog'
import { loadCharts } from '../../charts/current'
import { readCell } from '../cells'
import { cssFontFamily, itemHtml } from '../html'
import { type Item, layoutPage, metricsCache, type PrintDrawing, type SheetMetricsCache, type SheetSource } from '../layout'
import { type LiveMetrics, liveMetrics, usedRangeOf } from '../metrics'
import { type CellRange, POINTS_PER_PIXEL, type PrintSettings } from '../model'
import { drawingPicture, sparklineShapes } from '../source'
import { columnX, rowY, type ViewPage } from './model'

/** Charts wait this long after the last change before they are drawn again. */
const PICTURE_REST_MS = 300

interface Picture {
  key: string
  version: number
  picture: PrintDrawing | null
}

export class SheetDrawing {
  metrics: LiveMetrics
  private cache: SheetMetricsCache | null = null
  private source: SheetSource | null = null
  private readonly pictures = new Map<string, Picture>()
  private pictureVersion = 0
  private rest: ReturnType<typeof setTimeout> | undefined
  private readonly blobs = new Map<string, string>()
  private disposed = false

  constructor(private readonly injector: Injector, readonly workbook: Workbook, readonly worksheet: Worksheet, private readonly changed: () => void) {
    this.metrics = liveMetrics(injector, worksheet)
    this.waitForCharts()
  }

  /** The charts' code may still be loading: draw them once it is there. */
  private waitForCharts(): void {
    if (this.metrics.drawings.some(({ drawing }) => drawing.componentKey === CHART_COMPONENT_KEY)) void loadCharts().then(() => this.picturesChanged(), () => undefined)
  }

  /** Rows, columns, merges or drawings changed. */
  layoutChanged(): void {
    this.metrics = liveMetrics(this.injector, this.worksheet)
    this.cache = null
    this.source = null
    this.picturesChanged()
  }

  /** Cells changed. True when that moved the edge of the used range, so there may be other pages. */
  valuesChanged(ranges: CellRange[]): boolean {
    this.source = null
    this.picturesChanged()
    const used = this.metrics.usedRange
    const inside = used && ranges.length && ranges.every((r) => r.endRow < used.endRow && r.endColumn < used.endColumn)
    if (inside) return false
    const now = usedRangeOf(this.worksheet, this.metrics.drawings)
    if (now?.endRow === used?.endRow && now?.endColumn === used?.endColumn) return false
    this.metrics = { ...this.metrics, usedRange: now }
    return true
  }

  picturesChanged(): void {
    if (!this.metrics.drawings.length) return
    clearTimeout(this.rest)
    this.rest = setTimeout(() => {
      if (this.disposed) return
      this.pictureVersion++
      this.source = null
      this.changed()
    }, PICTURE_REST_MS)
  }

  /** Charts as blob addresses: the same picture then stays the same element, and does not flash. */
  private blobOf(src: string): string {
    if (!src.startsWith('data:image/png;base64,')) return src
    let url = this.blobs.get(src)
    if (!url) {
      const bytes = Uint8Array.from(atob(src.slice(src.indexOf(',') + 1)), (c) => c.charCodeAt(0))
      url = URL.createObjectURL(new Blob([bytes], { type: 'image/png' }))
      this.blobs.set(src, url)
    }
    return url
  }

  /** Lets go of a chart's old picture once no drawing shows it. */
  private forget(url: string | undefined): void {
    if (!url?.startsWith('blob:') || [...this.pictures.values()].some(({ picture }) => picture?.src === url)) return
    for (const [src, blob] of this.blobs) if (blob === url) this.blobs.delete(src)
    // The page still shows it until this redraw is done.
    setTimeout(() => URL.revokeObjectURL(url), 1000)
  }

  private drawingsOn({ page }: ViewPage): PrintDrawing[] {
    const m = this.metrics
    const top = m.rowTop(page.rows.start)
    const bottom = m.rowTop(page.rows.end + 1)
    const left = m.columnLeft(page.columns.start)
    const right = m.columnLeft(page.columns.end + 1)
    const out: PrintDrawing[] = []
    for (const placement of m.drawings) {
      if (placement.y >= bottom || placement.y + placement.height <= top || placement.x >= right || placement.x + placement.width <= left) continue
      const key = [placement.x, placement.y, placement.width, placement.height].map(Math.round).join()
      let known = this.pictures.get(placement.id)
      if (!known || known.key !== key || known.version !== this.pictureVersion) {
        const picture = drawingPicture(this.injector, this.workbook, this.worksheet.getSheetId(), placement)
        const old = known?.picture?.src
        known = { key, version: this.pictureVersion, picture: picture && { ...picture, src: this.blobOf(picture.src) } }
        this.pictures.set(placement.id, known)
        this.forget(old)
      }
      if (known.picture) out.push(known.picture)
    }
    return out
  }

  /** The page's drawing, one string to an element, and the gridlines to go under it. */
  draw(view: ViewPage, settings: PrintSettings, pages: number, gridlines: boolean): { items: string[]; lines: string } {
    this.source ??= {
      ...this.metrics,
      name: this.worksheet.getName(),
      cell: (row, column) => readCell(this.worksheet, row, column),
      merges: this.worksheet.getMergeData(),
      drawings: [],
      sparkline: sparklineShapes(this.workbook.getUnitId(), this.worksheet.getSheetId()),
    }
    this.cache ??= metricsCache(this.source)
    const { page, printed, pageOfSheet } = view
    const { items } = layoutPage({ ...this.source, drawings: this.drawingsOn(view) }, printed ? settings : { ...settings, gridLines: false }, page, {
      hf: { page: page.number, pages: Math.max(pages, page.number), date: new Date(), file: this.workbook.name || 'Untitled', sheet: this.worksheet.getName() },
      pageOfSheet,
    }, this.cache)
    return { items: items.map(itemHtml), lines: gridlines ? this.gridlines(view, items) : '' }
  }

  /**
   * The screen's gridlines, under the cells' fills: every line of the page (repeated titles too),
   * left open over merged cells and where text runs on into the cells beside it.
   */
  private gridlines({ page }: ViewPage, items: Item[]): string {
    const m = this.metrics
    const n = (value: number) => value.toFixed(2)
    const edges = (at: (i: number) => number, body: { start: number; end: number }, titles: { start: number; end: number } | null, edge: (i: number) => number) => {
      const out = new Set<string>()
      for (let i = body.start; i <= body.end + 1; i++) out.add(n(at(i)))
      // Titles sit just before the body, at the same scale.
      if (titles) for (let i = titles.start; i <= titles.end; i++) out.add(n(at(body.start) - (edge(titles.end + 1) - edge(i)) * page.scale))
      return [...out].sort((a, b) => Number(a) - Number(b))
    }
    const xs = edges((c) => columnX(m, page, c), page.columns, page.titleColumns, m.columnLeft)
    const ys = edges((r) => rowY(m, page, r), page.rows, page.titleRows, m.rowTop)
    const path = xs.map((x) => `M${x} ${ys[0]}V${ys.at(-1)}`).join('') + ys.map((y) => `M${xs[0]} ${y}H${xs.at(-1)}`).join('')
    const hole = (x: number, y: number, right: number, bottom: number) => (right - x > 1 && bottom - y > 1 ? `<rect x="${n(x + 0.5)}" y="${n(y + 0.5)}" width="${n(right - x - 1)}" height="${n(bottom - y - 1)}"/>` : '')
    const merged = this.worksheet.getMergeData()
      .filter((r) => r.startRow <= page.rows.end && r.endRow >= page.rows.start && r.startColumn <= page.columns.end && r.endColumn >= page.columns.start)
      .map((r) => hole(
        columnX(m, page, Math.max(r.startColumn, page.columns.start)), rowY(m, page, Math.max(r.startRow, page.rows.start)),
        columnX(m, page, Math.min(r.endColumn, page.columns.end) + 1), rowY(m, page, Math.min(r.endRow, page.rows.end) + 1),
      ))
    const running = items.map((item) => {
      if (item.t !== 'text' || item.wrap || item.clip.width <= item.box.width + 0.1) return ''
      const { box, clip } = item
      const width = textWidth(item)
      const start = item.hAlign === 'left' ? box.x + item.padding + item.indent : item.hAlign === 'right' ? box.x + box.width - item.padding - item.indent - width : box.x + (box.width - width) / 2
      if (start >= box.x && start + width <= box.x + box.width) return ''
      return hole(Math.max(clip.x, start), box.y, Math.min(clip.x + clip.width, start + width + 1), box.y + box.height)
    })
    return `<path d="${path}"/>${merged.join('')}${running.join('')}`
  }

  dispose(): void {
    this.disposed = true
    clearTimeout(this.rest)
    this.blobs.forEach((url) => URL.revokeObjectURL(url))
    this.blobs.clear()
  }
}

/** Makes `host` hold exactly these one-element strings, keeping every element whose string is unchanged. */
export function patchItems(host: HTMLElement, before: string[], next: string[]): void {
  if (before.length === next.length && before.every((item, i) => item === next[i])) return
  const old = new Map<string, Element[]>()
  const nodes = [...host.children]
  before.forEach((item, i) => {
    const list = old.get(item)
    if (list) list.push(nodes[i])
    else old.set(item, [nodes[i]])
  })
  const kept = next.map((item) => old.get(item)?.shift() ?? null)
  const template = document.createElement('template')
  template.innerHTML = next.filter((_, i) => !kept[i]).join('')
  const made = [...template.content.children]
  old.forEach((list) => list.forEach((node) => node.remove()))
  let at: Element | null = host.firstElementChild
  for (const node of kept) {
    const want = node ?? made.shift()!
    if (want === at) at = at.nextElementSibling
    else host.insertBefore(want, at)
  }
}

let context: CanvasRenderingContext2D | null = null

/** Width of a text item's text, in points. */
function textWidth({ text, font }: Extract<Item, { t: 'text' }>): number {
  context ??= document.createElement('canvas').getContext('2d')
  if (!context) return 0
  context.font = `${font.italic ? 'italic ' : ''}${font.bold ? 'bold ' : ''}${font.size / POINTS_PER_PIXEL}px ${cssFontFamily(font.family)}`
  return context.measureText(text).width * POINTS_PER_PIXEL
}
