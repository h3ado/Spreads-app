/**
 * Paints sparklines inside their cells as an extension of Univer's spreadsheet
 * renderer. The renderer calls `draw` for every viewport (the scrolling pane
 * and each frozen pane) with the context already scrolled and zoomed, and only
 * for the ranges that need painting, so this code works in sheet pixels and
 * touches only the cells in view.
 */
import type { IRange, IScale } from '@univerjs/presets'
import {
  type IDrawInfo, SHEET_EXTENSION_TYPE, SheetExtension, SpreadsheetExtensionRegistry, type SpreadsheetSkeleton,
  type UniverRenderingContext,
} from '@univerjs/preset-sheets-core'
import { layoutSparkline } from './layout'
import type { SparklineService } from './service'

export const SPARKLINE_EXTENSION_KEY = 'sheet-sparkline-extension'

/** The renderer builds extensions itself, with no arguments, so they find the service here. */
let service: SparklineService | null = null

export function setSparklineService(next: SparklineService | null): void {
  service = next
}

export function getSparklineService(): SparklineService | null {
  return service
}

/** Painting statistics for the performance probe. */
export const paintStats = { calls: 0, painted: 0, ms: 0 }

export class SparklineExtension extends SheetExtension {
  override uKey = SPARKLINE_EXTENSION_KEY
  override type = SHEET_EXTENSION_TYPE.GRID
  // Above cell backgrounds and borders' fill, under the cell text (Excel draws text over a sparkline).
  protected override Z_INDEX = 44
  override viewportCacheReusable = true

  override draw(ctx: UniverRenderingContext, _scale: IScale, skeleton: SpreadsheetSkeleton, diffRanges?: IRange[], more?: IDrawInfo): void {
    const current = service
    const worksheet = skeleton.worksheet
    if (!current || !worksheet) return
    const unitId = worksheet.getUnitId()
    const sheetId = worksheet.getSheetId()
    const index = current.index(unitId, sheetId)
    if (!index.count) return
    const started = performance.now()
    paintStats.calls += 1
    const ranges = more?.viewRanges?.length ? more.viewRanges : diffRanges?.length ? diffRanges : [skeleton.rowColumnSegment]
    const done = new Set<string>()
    ctx.save()
    for (const range of ranges) {
      for (let row = Math.max(0, range.startRow); row <= range.endRow; row++) {
        const items = index.byRow.get(row)
        if (!items) continue
        if (!worksheet.getRowVisible(row)) continue
        for (const item of items) {
          const { column } = item.sparkline
          if (column < range.startColumn || column > range.endColumn || !worksheet.getColVisible(column)) continue
          const key = `${row}:${column}`
          if (done.has(key)) continue
          done.add(key)
          const cell = skeleton.getCellWithCoordByIndex(row, column, false)
          // In a merged cell only the top-left cell has the sparkline; it spans the merge.
          const box = cell.isMergedMainCell && cell.mergeInfo ? cell.mergeInfo : cell
          if (cell.isMerged && !cell.isMergedMainCell) continue
          const width = box.endX - box.startX
          const height = box.endY - box.startY
          if (width < 4 || height < 4) continue
          const values = current.valuesOf(unitId, item.group, item.index)
          const bounds = current.boundsOf(unitId, item.group, item.index)
          const shapes = layoutSparkline(values, item.group, { x: box.startX, y: box.startY, width, height }, bounds, current.datesOf(unitId, item.group))
          ctx.save()
          ctx.beginPath()
          ctx.rect(box.startX, box.startY, width, height)
          ctx.clip()
          if (shapes.axisY !== null) {
            ctx.strokeStyle = shapes.axisColor
            ctx.lineWidth = 0.75
            ctx.beginPath()
            ctx.moveTo(box.startX + 1, shapes.axisY)
            ctx.lineTo(box.endX - 1, shapes.axisY)
            ctx.stroke()
          }
          for (const bar of shapes.bars) {
            ctx.fillStyle = bar.color
            ctx.fillRect(bar.x, bar.y, bar.width, bar.height)
          }
          if (shapes.lines.length) {
            ctx.strokeStyle = shapes.lineColor
            ctx.fillStyle = shapes.lineColor
            ctx.lineWidth = shapes.lineWidth
            ctx.lineJoin = 'round'
            ctx.lineCap = 'round'
            for (const line of shapes.lines) {
              if (line.length === 1) {
                // A point with empty cells on both sides is still a value: show it as a dot.
                ctx.beginPath()
                ctx.arc(line[0][0], line[0][1], Math.max(1, shapes.lineWidth), 0, Math.PI * 2)
                ctx.fill()
                continue
              }
              ctx.beginPath()
              ctx.moveTo(line[0][0], line[0][1])
              for (let i = 1; i < line.length; i++) ctx.lineTo(line[i][0], line[i][1])
              ctx.stroke()
            }
          }
          for (const marker of shapes.markers) {
            ctx.fillStyle = marker.color
            ctx.beginPath()
            ctx.arc(marker.x, marker.y, shapes.markerRadius, 0, Math.PI * 2)
            ctx.fill()
          }
          ctx.restore()
          paintStats.painted += 1
        }
      }
    }
    ctx.restore()
    paintStats.ms += performance.now() - started
  }
}

let registered = false

/** Adds the painter to every spreadsheet renderer created from now on. Call before the first workbook renders. */
export function registerSparklineExtension(): void {
  if (registered) return
  registered = true
  SpreadsheetExtensionRegistry.add(SparklineExtension)
}
