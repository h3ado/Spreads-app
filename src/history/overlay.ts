/**
 * What cell history draws on the grid, on the shared SVG overlay
 * (src/audit/overlay.ts), so no cell or style is ever touched:
 *
 * - "Show changes since…": a tinted box on each changed cell, coloured by kind
 *   (value, formula, format), and a band across inserted rows and columns.
 * - In shared workbooks, a small corner tick on cells someone else changed in the
 *   last few minutes; hovering one says who and when.
 */
import type { FUniver, IDisposable } from '@univerjs/presets'
import type { Frame, Painter } from '../audit/overlay'
import { SheetOverlay } from '../audit/overlay'
import type { Point } from '../audit/arrows/geometry'

export type HighlightKind = 'value' | 'formula' | 'format' | 'inserted'

export interface Highlights {
  unitId: string
  /** sheet id -> row -> marks in that row */
  cells: Map<string, Map<number, Array<{ col: number; kind: HighlightKind }>>>
  rows: Map<string, Set<number>>
  cols: Map<string, Set<number>>
}

export interface RecentChange {
  unitId: string
  sheetId: string
  row: number
  col: number
  time: number
  who: string
  color: string
}

export const RECENT_MS = 10 * 60_000
const escape = (text: string) => text.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`)
const colour = (value: string) => (/^#[0-9a-f]{6}$/i.test(value) ? value : '#888888')

/** SVG for "Show changes" highlights in one frame: tinted cells by kind, bands over inserted rows and columns. */
export function highlightMarkup(h: Highlights | null, frame: Frame): string {
  let markup = ''
  if (h && h.unitId === frame.unitId) {
    const minCol = Math.min(...frame.visible.map((s) => s.startColumn))
    const maxCol = Math.max(...frame.visible.map((s) => s.endColumn))
    const minRow = Math.min(...frame.visible.map((s) => s.startRow))
    const maxRow = Math.max(...frame.visible.map((s) => s.endRow))
    for (const row of h.rows.get(frame.sheetId) ?? []) {
      if (row < minRow - 1 || row > maxRow + 1) continue
      const box = frame.projection.box({ startRow: row, endRow: row, startColumn: minCol, endColumn: maxCol })
      if (box.bottom - box.top >= 2) markup += `<rect class="hi-band" x="${box.left}" y="${box.top + 0.5}" width="${Math.max(0, box.right - box.left)}" height="${Math.max(0, box.bottom - box.top - 1)}"/>`
    }
    for (const col of h.cols.get(frame.sheetId) ?? []) {
      if (col < minCol - 1 || col > maxCol + 1) continue
      const box = frame.projection.box({ startRow: minRow, endRow: maxRow, startColumn: col, endColumn: col })
      if (box.right - box.left >= 2) markup += `<rect class="hi-band" x="${box.left + 0.5}" y="${box.top}" width="${Math.max(0, box.right - box.left - 1)}" height="${Math.max(0, box.bottom - box.top)}"/>`
    }
    const rows = h.cells.get(frame.sheetId)
    if (rows) {
      for (const span of frame.visible) {
        for (let row = span.startRow; row <= span.endRow; row++) {
          for (const mark of rows.get(row) ?? []) {
            if (mark.col < span.startColumn || mark.col > span.endColumn || mark.kind === 'inserted') continue
            const box = frame.projection.box({ startRow: row, endRow: row, startColumn: mark.col, endColumn: mark.col })
            if (box.right - box.left < 3 || box.bottom - box.top < 3) continue
            markup += `<rect class="hi-cell hi-cell--${mark.kind}" x="${box.left + 1}" y="${box.top + 1}" width="${box.right - box.left - 2}" height="${box.bottom - box.top - 2}"/>`
          }
        }
      }
    }
  }
  return markup
}

export class HistoryLayer implements Painter {
  private readonly overlay: SheetOverlay
  private readonly disposables: IDisposable[] = []
  highlights: Highlights | null = null
  recent: RecentChange[] = []
  private readonly tip = document.createElement('div')

  constructor(api: FUniver, private readonly now: () => number = Date.now) {
    this.overlay = new SheetOverlay(api)
    this.disposables.push(this.overlay.add(this))
    this.tip.className = 'hi-tip'
    this.tip.setAttribute('role', 'tooltip')
  }

  setHighlights(highlights: Highlights | null): void {
    this.highlights = highlights
    this.overlay.schedule()
  }

  setRecent(recent: RecentChange[]): void {
    this.recent = recent
    this.overlay.schedule()
  }

  paint(frame: Frame): string {
    let markup = ''
    const visible = (row: number, col: number) => frame.visible.some((span) => row >= span.startRow - 1 && row <= span.endRow + 1 && col >= span.startColumn - 1 && col <= span.endColumn + 1)
    markup += highlightMarkup(this.highlights, frame)
    const cutoff = this.now() - RECENT_MS
    for (const change of this.recent) {
      if (change.unitId !== frame.unitId || change.sheetId !== frame.sheetId || change.time < cutoff || !visible(change.row, change.col)) continue
      const box = frame.projection.box({ startRow: change.row, endRow: change.row, startColumn: change.col, endColumn: change.col })
      if (box.right - box.left < 6) continue
      const size = Math.max(4, Math.min(6 * frame.zoom, 8))
      markup += `<polygon class="hi-recent" fill="${colour(change.color)}" points="${box.left},${box.top} ${box.left + size},${box.top} ${box.left},${box.top + size}"/>`
    }
    return markup
  }

  hit(type: 'click' | 'dblclick' | 'move', point: Point, frame: Frame, event: MouseEvent): boolean {
    if (type !== 'move') return false
    const cutoff = this.now() - RECENT_MS
    const found = this.recent.find((change) => {
      if (change.unitId !== frame.unitId || change.sheetId !== frame.sheetId || change.time < cutoff) return false
      const box = frame.projection.box({ startRow: change.row, endRow: change.row, startColumn: change.col, endColumn: change.col })
      return point.x >= box.left && point.x <= box.right && point.y >= box.top && point.y <= box.bottom
    })
    if (!found) {
      this.tip.remove()
      return false
    }
    const minutes = Math.max(0, Math.round((this.now() - found.time) / 60_000))
    this.tip.innerHTML = `<span class="hi-tip__dot" style="background:${colour(found.color)}"></span>${escape(found.who)} changed this ${minutes ? `${minutes} min ago` : 'just now'}`
    this.tip.style.left = `${event.clientX + 12}px`
    this.tip.style.top = `${event.clientY + 14}px`
    if (!this.tip.isConnected) document.body.appendChild(this.tip)
    return false
  }

  /** What is drawn now, for tests and the console. */
  markup(): string {
    const frame = this.overlay.frame()
    return frame ? this.paint(frame) : ''
  }

  dispose(): void {
    this.tip.remove()
    this.disposables.forEach((d) => d.dispose())
    this.overlay.dispose()
  }
}
