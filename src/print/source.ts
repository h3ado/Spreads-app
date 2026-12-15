/**
 * The live sheet as the page layout reads it: cells (see cells.ts), merged
 * cells, sparklines, pictures and charts (charts drawn to a PNG with ECharts
 * off screen). Browser only.
 */
import type { Injector, Workbook, Worksheet } from '@univerjs/presets'
import { CHART_COMPONENT_KEY } from '../charts/catalog'
import { getController } from '../charts/current'
import { migrateSpec } from '../charts/model'
import { buildOption, emptyOption } from '../charts/options'
import { echarts } from '../charts/render/echarts'
import { layoutSparkline } from '../charts/sparklines/layout'
import { getSparklineService } from '../charts/sparklines/render'
import { readCell } from './cells'
import { isObjectDrawing, objectPicture } from '../objects/print'
import type { PrintDrawing, SheetSource, SparkShapesPt } from './layout'
import { liveMetrics } from './metrics'
import { POINTS_PER_PIXEL } from './model'

/** A chart drawn off screen with ECharts, as a PNG data URL. */
export function chartImage(unitId: string, drawing: Record<string, unknown>, widthPx: number, heightPx: number, pixelRatio = 2): string | null {
  const controller = getController()
  const spec = migrateSpec((drawing.data as { spec?: unknown } | undefined)?.spec)
  if (!spec || typeof document === 'undefined') return null
  const chartSpec = { ...spec, id: String(drawing.drawingId ?? spec.id) }
  const width = Math.max(10, Math.round(widthPx))
  const height = Math.max(10, Math.round(heightPx))
  const data = controller?.getData(unitId, chartSpec)
  const map = chartSpec.type === 'map' ? controller?.mapStateOf(chartSpec.subtype) : null
  const option = !data
    ? emptyOption('Charts are still loading.')
    : data.error
      ? emptyOption(data.error)
      : buildOption(chartSpec, data.table, { width, height, refs: data.refs, linkedTitle: data.linkedTitle, regions: map?.regions, mapError: map?.error })
  const host = document.createElement('div')
  host.style.cssText = `position:fixed;left:-10000px;top:0;width:${width}px;height:${height}px`
  document.body.appendChild(host)
  const instance = echarts.init(host, null, { renderer: 'canvas', width, height, devicePixelRatio: pixelRatio })
  try {
    instance.setOption({ ...(option as object), animation: false }, { notMerge: true })
    return instance.getDataURL({ type: 'png', pixelRatio, backgroundColor: '#ffffff' })
  } catch {
    return null
  } finally {
    instance.dispose()
    host.remove()
  }
}

function sparklineShapes(unitId: string, sheetId: string): SheetSource['sparkline'] {
  const service = getSparklineService()
  if (!service) return undefined
  const index = service.index(unitId, sheetId)
  if (!index.count) return undefined
  return (row, column, widthPt, heightPt): SparkShapesPt | null => {
    const item = index.byRow.get(row)?.find((entry) => entry.sparkline.column === column)
    if (!item) return null
    const px = (pt: number) => pt / POINTS_PER_PIXEL
    const values = service.valuesOf(unitId, item.group, item.index)
    const bounds = service.boundsOf(unitId, item.group, item.index)
    const shapes = layoutSparkline(values, item.group, { x: 0, y: 0, width: px(widthPt), height: px(heightPt) }, bounds, service.datesOf(unitId, item.group))
    const pt = (value: number) => value * POINTS_PER_PIXEL
    return {
      lines: shapes.lines.map((line) => line.map(([x, y]) => [pt(x), pt(y)] as [number, number])),
      lineColor: shapes.lineColor,
      lineWidth: pt(shapes.lineWidth),
      bars: shapes.bars.map((bar) => ({ x: pt(bar.x), y: pt(bar.y), width: pt(bar.width), height: pt(bar.height), color: bar.color })),
      markers: shapes.markers.map((marker) => ({ x: pt(marker.x), y: pt(marker.y), color: marker.color })),
      markerRadius: pt(shapes.markerRadius),
      axisY: shapes.axisY === null ? null : pt(shapes.axisY),
      axisColor: shapes.axisColor,
    }
  }
}

export interface SourceOptions {
  /** Draw charts and pictures (needs a DOM). */
  drawings?: boolean
}

/** The sheet as printing reads it. Cells are read on demand. */
export function sheetSource(injector: Injector | null, workbook: Workbook, worksheet: Worksheet, options: SourceOptions = {}): SheetSource {
  const metrics = liveMetrics(injector, worksheet)
  const unitId = workbook.getUnitId()
  const sheetId = worksheet.getSheetId()
  const drawings: PrintDrawing[] = []
  if (options.drawings !== false) {
    for (const placement of metrics.drawings) {
      const d = placement.drawing as { componentKey?: string; drawingType?: number; source?: string; imageSourceType?: string }
      let src: string | null = null
      let kind: PrintDrawing['kind'] = 'image'
      if (d.componentKey === CHART_COMPONENT_KEY) {
        kind = 'chart'
        src = chartImage(unitId, placement.drawing, placement.width / POINTS_PER_PIXEL, placement.height / POINTS_PER_PIXEL)
      } else if (d.drawingType === 0 && typeof d.source === 'string' && d.source && d.imageSourceType !== 'UUID') {
        src = d.imageSourceType === 'BASE64' && !d.source.startsWith('data:') ? `data:image/png;base64,${d.source}` : d.source
      } else if (isObjectDrawing(d)) {
        // Shapes, form controls and linked pictures (src/objects), drawn as SVG with room for outlines.
        const picture = objectPicture(injector, workbook, sheetId, placement.drawing, placement.width / POINTS_PER_PIXEL, placement.height / POINTS_PER_PIXEL)
        if (picture) {
          const bleed = picture.bleed * POINTS_PER_PIXEL
          drawings.push({ id: placement.id, kind, x: placement.x - bleed, y: placement.y - bleed, width: placement.width + bleed * 2, height: placement.height + bleed * 2, src: picture.src })
        }
        continue
      }
      if (src) drawings.push({ id: placement.id, kind, x: placement.x, y: placement.y, width: placement.width, height: placement.height, src })
    }
  }
  return {
    ...metrics,
    name: worksheet.getName(),
    cell: (row, column) => readCell(worksheet, row, column),
    merges: worksheet.getMergeData().map((m) => ({ startRow: m.startRow, endRow: m.endRow, startColumn: m.startColumn, endColumn: m.endColumn })),
    drawings,
    sparkline: sparklineShapes(unitId, sheetId),
  }
}
