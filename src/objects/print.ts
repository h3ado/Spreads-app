/**
 * Objects in print and PDF: each one becomes an SVG picture placed like any
 * other drawing (src/print/source.ts). Shapes print with their text, controls
 * in their current state, linked pictures as their source range now.
 */
import type { Injector, Workbook } from '@univerjs/presets'
import { ISheetDrawingService } from '@univerjs/sheets-drawing'
import { OBJECT_COMPONENT_KEY, readObject } from './model'
import { layoutSvg } from './picture'
import { controlState, pictureLayout, placedObjects } from './state'
import { controlSvg, defaultMeasure, shapeSvg, svgDataUrl } from './svg'

export interface ObjectPicture {
  src: string
  /** Extra room drawn around the box (outlines, arrow heads, shadows), pixels on each side. */
  bleed: number
}

export function isObjectDrawing(drawing: { componentKey?: unknown }): boolean {
  return drawing.componentKey === OBJECT_COMPONENT_KEY
}

/** The picture of one object drawing, `w` x `h` pixels, or null when it cannot be drawn. */
export function objectPicture(injector: Injector | null, workbook: Workbook, sheetId: string, drawing: Record<string, unknown>, w: number, h: number): ObjectPicture | null {
  const spec = readObject((drawing.data as { object?: unknown } | undefined)?.object)
  if (!spec || w <= 0 || h <= 0) return null
  const scale = 2
  if (spec.type === 'shape') {
    const rotation = Number((drawing.transform as { angle?: number } | undefined)?.angle) || 0
    const { svg, bleed } = shapeSvg(spec, w, h, { measure: defaultMeasure(), scale, rotation })
    return { src: svgDataUrl(svg), bleed }
  }
  if (spec.type === 'control') {
    let siblings: ReturnType<typeof placedObjects> = []
    if (spec.kind === 'option' && injector?.has(ISheetDrawingService)) {
      const service = injector.get(ISheetDrawingService)
      siblings = placedObjects(service.getDrawingData(workbook.getUnitId(), sheetId) as Record<string, unknown>, service.getDrawingOrder(workbook.getUnitId(), sheetId))
    }
    const state = controlState(workbook, sheetId, String(drawing.drawingId ?? ''), spec, siblings)
    return { src: svgDataUrl(controlSvg(spec, state, w, h, scale)), bleed: 0 }
  }
  const layout = pictureLayout(injector, workbook, sheetId, spec)
  if (!layout) return null
  return { src: svgDataUrl(layoutSvg(layout, w, h, { measure: defaultMeasure(), scale, border: spec.border })), bleed: 0 }
}
