/**
 * Other people's selections on the grid: a coloured outline around each one's
 * selected ranges, a thicker box on their active cell and a name tag above it.
 * Drawn on the shared SVG overlay (src/audit/overlay.ts), so it is view state
 * only and never touches the workbook.
 */
import type { FUniver, IDisposable } from '@univerjs/presets'
import type { Frame, Painter } from '../audit/overlay'
import { SheetOverlay } from '../audit/overlay'
import type { CollabController } from './session'

const escape = (text: string) => text.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`)
const color = (value: string) => (/^#[0-9a-f]{6}$/i.test(value) ? value : '#888888')

export class PresenceLayer implements Painter {
  private readonly overlay: SheetOverlay
  private readonly disposables: IDisposable[] = []

  constructor(api: FUniver, private readonly controller: CollabController) {
    this.overlay = new SheetOverlay(api)
    this.disposables.push(this.overlay.add(this))
    const repaint = () => this.overlay.schedule()
    controller.presenceListeners.add(repaint)
    this.disposables.push({ dispose: () => controller.presenceListeners.delete(repaint) })
  }

  paint(frame: Frame): string {
    const { doc, peers } = this.controller.state
    if (!doc || frame.unitId !== `shared-${doc.id}`) return ''
    let markup = ''
    for (const peer of peers) {
      if (peer.sheetId !== frame.sheetId) continue
      const stroke = color(peer.user.color)
      for (const range of peer.ranges ?? []) {
        const box = frame.projection.box(range)
        if (box.right - box.left < 2 || box.bottom - box.top < 2) continue
        markup += `<rect class="cb-sel" x="${box.left + 0.5}" y="${box.top + 0.5}" width="${box.right - box.left - 1}" height="${box.bottom - box.top - 1}" stroke="${stroke}" fill="${stroke}"/>`
      }
      if (peer.cell) {
        const box = frame.projection.box({ startRow: peer.cell.row, endRow: peer.cell.row, startColumn: peer.cell.column, endColumn: peer.cell.column })
        if (box.right - box.left < 2) continue
        markup += `<rect class="cb-cell" x="${box.left + 1}" y="${box.top + 1}" width="${Math.max(0, box.right - box.left - 2)}" height="${Math.max(0, box.bottom - box.top - 2)}" stroke="${stroke}"/>`
        const label = escape(peer.user.name)
        const width = Math.min(160, 8 + label.length * 6.5)
        const top = Math.max(0, box.top - 15)
        markup += `<rect class="cb-tag" x="${box.left}" y="${top}" width="${width}" height="15" rx="2" fill="${stroke}"/><text class="cb-tag-text" x="${box.left + 4}" y="${top + 11}">${label}</text>`
      }
    }
    return markup
  }

  /** What is drawn, for tests and the console. */
  markup(): string {
    const frame = this.overlay.frame()
    return frame ? this.paint(frame) : ''
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.overlay.dispose()
  }
}
