/**
 * Failing cells marked on the grid: a red (error) or amber (warning) triangle
 * in the top-right corner and a thin outline. Drawn on the SVG overlay layer
 * the formula auditing uses (src/audit/overlay.ts), so nothing is written to
 * the cells or their styles; the marks are view state only.
 *
 * Also the status-bar badge ("Tests: 12 ✓ 1 ✗") at the foot of the grid.
 */
import type { FUniver, IDisposable } from '@univerjs/presets'
import type { Frame, Painter } from '../audit/overlay'
import { SheetOverlay } from '../audit/overlay'
import type { ChecksRunner } from './runner'

const SIZE = 7

export class CheckMarkers implements Painter {
  private readonly overlay: SheetOverlay
  private readonly disposables: IDisposable[] = []
  private readonly badge = document.createElement('button')
  visible = true

  constructor(private readonly api: FUniver, private readonly runner: ChecksRunner, openPanel: () => void) {
    this.overlay = new SheetOverlay(api)
    this.disposables.push(this.overlay.add(this))
    this.badge.type = 'button'
    this.badge.className = 'ck-badge'
    this.badge.title = 'Spreadsheet tests: open the list'
    this.badge.addEventListener('mousedown', (event) => event.preventDefault())
    this.badge.addEventListener('click', () => openPanel())
    const refresh = () => {
      this.overlay.schedule()
      this.renderBadge()
    }
    this.disposables.push({ dispose: runner.subscribe(refresh) })
    this.disposables.push(api.addEvent(api.Event.ActiveSheetChanged, refresh), api.addEvent(api.Event.WorkbookCreated, refresh))
  }

  paint(frame: Frame): string {
    if (!this.visible) return ''
    const summary = this.runner.results()
    let markup = ''
    const drawn = new Set<string>()
    const ordered = [...summary.results].sort((a, b) => (a.severity === 'error' ? 0 : 1) - (b.severity === 'error' ? 0 : 1))
    for (const result of ordered) {
      if (result.status !== 'fail') continue
      const tone = result.severity === 'error' ? 'ck-mark--error' : 'ck-mark--warning'
      for (const cell of result.cells) {
        if (cell.sheetId !== frame.sheetId) continue
        const key = `${cell.row},${cell.column}`
        // An error mark wins over a warning on the same cell (errors come first below).
        if (drawn.has(key)) continue
        if (!frame.visible.some((span) => cell.row >= span.startRow - 1 && cell.row <= span.endRow + 1 && cell.column >= span.startColumn - 1 && cell.column <= span.endColumn + 1)) continue
        const box = frame.projection.box({ startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column })
        if (box.right - box.left < 4 || box.bottom - box.top < 4) continue
        drawn.add(key)
        const size = Math.max(5, Math.min(SIZE * frame.zoom, 10))
        markup += `<rect class="ck-outline ${tone}" x="${box.left + 0.5}" y="${box.top + 0.5}" width="${Math.max(0, box.right - box.left - 1)}" height="${Math.max(0, box.bottom - box.top - 1)}"/>`
          + `<polygon class="ck-mark ${tone}" points="${box.right},${box.top} ${box.right - size},${box.top} ${box.right},${box.top + size}"/>`
      }
    }
    return markup
  }

  private renderBadge(): void {
    const summary = this.runner.results()
    const fWorkbook = this.api.getActiveWorkbook()
    const canvas = fWorkbook ? document.getElementById(`univer-sheet-main-canvas_${fWorkbook.getId()}`) : null
    const host = canvas?.parentElement?.parentElement
    if (!host || !summary.results.length) {
      this.badge.remove()
      return
    }
    if (this.badge.parentElement !== host) host.appendChild(this.badge)
    this.badge.className = `ck-badge${summary.errors ? ' ck-badge--error' : summary.warnings ? ' ck-badge--warning' : ''}`
    this.badge.textContent = `Tests: ${summary.passed} ✓${summary.failed ? ` ${summary.failed} ✗` : ''}${summary.invalid ? ` ${summary.invalid} ?` : ''}`
  }

  /** What the badge says, for tests and the console. */
  badgeText(): string {
    return this.badge.isConnected ? this.badge.textContent ?? '' : ''
  }

  repaint(): void {
    this.overlay.flush()
    this.renderBadge()
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.overlay.dispose()
    this.badge.remove()
  }
}
