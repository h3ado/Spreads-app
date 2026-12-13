/**
 * How linked cells look: a small icon at the left of the cell (a building for
 * Stocks, a map pin for Geography, a "?" for text that could not be converted),
 * drawn by an extension of Univer's spreadsheet renderer like sparklines
 * (src/charts/sparklines/render.ts), and room for it made by a display-only
 * `CELL_CONTENT` interceptor that adds left padding to those cells. Neither
 * changes the cell: values, styles, copying and export see the plain text.
 */
import type { ICellData, IRange, IScale, Nullable } from '@univerjs/presets'
import { InterceptorEffectEnum } from '@univerjs/presets'
import {
  type IDrawInfo, INTERCEPTOR_POINT, SHEET_EXTENSION_TYPE, SheetExtension, SheetInterceptorService, SpreadsheetExtensionRegistry,
  type SpreadsheetSkeleton, type UniverRenderingContext,
} from '@univerjs/preset-sheets-core'
import type { IDisposable, Injector } from '@univerjs/presets'
import type { LinkedType } from './model'

export const LINKED_EXTENSION_KEY = 'sheet-linked-data-extension'
/** Width given to the icon (sheet pixels at 100%), padding included. */
export const ICON_ZONE = 18

export type CellMark = LinkedType | 'unknown'

/** What the painter and the interceptor ask: the mark a cell gets, if any. */
export interface MarkSource {
  /** Whether a sheet has any marks at all (the common answer is no, and it must be cheap). */
  hasMarks(unitId: string, sheetId: string): boolean
  markAt(unitId: string, sheetId: string, row: number, column: number, value: unknown): CellMark | null
  /** The cells of a sheet that may carry a mark (each still checked with `markAt`). */
  cellsOf(unitId: string, sheetId: string): Array<{ row: number; column: number }>
}

let source: MarkSource | null = null

export function setMarkSource(next: MarkSource | null): void {
  source = next
}

/** Icon colours from the app theme's --sa-* variables (the grid follows the five themes), with light-theme fallbacks. */
function themeColours(): { stock: string; pin: string; hole: string; unknown: string; unknownText: string } {
  const style = typeof document !== 'undefined' ? getComputedStyle(document.documentElement) : null
  const read = (name: string, fallback: string) => style?.getPropertyValue(name).trim() || fallback
  return { stock: read('--sa-muted', '#646a73'), pin: read('--sa-accent', '#3370ff'), hole: read('--sa-bg', '#ffffff'), unknown: read('--sa-warn', '#9a6700'), unknownText: read('--sa-bg', '#ffffff') }
}

/** Painting statistics for tests. */
export const linkedPaintStats = { painted: 0 }

function drawBuilding(ctx: UniverRenderingContext, x: number, y: number, size: number, color: string): void {
  const w = size * 0.7
  const left = x + (size - w) / 2
  ctx.strokeStyle = color
  ctx.fillStyle = color
  ctx.lineWidth = 1
  ctx.strokeRect(left + 0.5, y + size * 0.12 + 0.5, w - 1, size * 0.85)
  const cell = w / 5
  for (let row = 0; row < 3; row++) {
    for (let col = 0; col < 2; col++) ctx.fillRect(left + cell * (1 + col * 2), y + size * (0.25 + row * 0.2), cell, size * 0.1)
  }
}

function drawPin(ctx: UniverRenderingContext, x: number, y: number, size: number, color: string, hole: string): void {
  const cx = x + size / 2
  const r = size * 0.3
  const cy = y + size * 0.36
  ctx.fillStyle = color
  ctx.beginPath()
  ctx.arc(cx, cy, r, Math.PI * 0.85, Math.PI * 0.15)
  ctx.lineTo(cx, y + size * 0.95)
  ctx.closePath()
  ctx.fill()
  ctx.fillStyle = hole
  ctx.beginPath()
  ctx.arc(cx, cy, r * 0.4, 0, Math.PI * 2)
  ctx.fill()
}

function drawUnknown(ctx: UniverRenderingContext, x: number, y: number, size: number, color: string, text: string): void {
  ctx.fillStyle = color
  ctx.beginPath()
  ctx.arc(x + size / 2, y + size / 2, size * 0.45, 0, Math.PI * 2)
  ctx.fill()
  ctx.fillStyle = text
  ctx.font = `bold ${Math.round(size * 0.7)}px sans-serif`
  ctx.textAlign = 'center'
  ctx.textBaseline = 'middle'
  ctx.fillText('?', x + size / 2, y + size / 2 + 0.5)
}

export class LinkedDataExtension extends SheetExtension {
  override uKey = LINKED_EXTENSION_KEY
  override type = SHEET_EXTENSION_TYPE.GRID
  // Over the cell text: the icon sits in the padding the interceptor made, but text that overflows from the left may run under it.
  protected override Z_INDEX = 46
  override viewportCacheReusable = true

  override draw(ctx: UniverRenderingContext, _scale: IScale, skeleton: SpreadsheetSkeleton, diffRanges?: IRange[], more?: IDrawInfo): void {
    const marks = source
    const worksheet = skeleton.worksheet
    if (!marks || !worksheet) return
    const unitId = worksheet.getUnitId()
    const sheetId = worksheet.getSheetId()
    if (!marks.hasMarks(unitId, sheetId)) return
    const ranges = more?.viewRanges?.length ? more.viewRanges : diffRanges?.length ? diffRanges : [skeleton.rowColumnSegment]
    const candidates = marks.cellsOf(unitId, sheetId)
    const colours = themeColours()
    ctx.save()
    for (const { row, column } of candidates) {
      if (!ranges.some((range) => row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn)) continue
      if (!worksheet.getRowVisible(row) || !worksheet.getColVisible(column)) continue
      const mark = marks.markAt(unitId, sheetId, row, column, worksheet.getCellRaw(row, column)?.v)
      if (!mark) continue
      const cell = skeleton.getCellWithCoordByIndex(row, column, false)
      if (cell.isMerged && !cell.isMergedMainCell) continue
      const box = cell.isMergedMainCell && cell.mergeInfo ? cell.mergeInfo : cell
      const height = box.endY - box.startY
      const width = box.endX - box.startX
      if (width < ICON_ZONE || height < 8) continue
      const size = Math.min(12, height - 4)
      const x = box.startX + 3
      const y = box.startY + (height - size) / 2
      ctx.save()
      ctx.beginPath()
      ctx.rect(box.startX, box.startY, width, height)
      ctx.clip()
      if (mark === 'stock') drawBuilding(ctx, x, y, size, colours.stock)
      else if (mark === 'geography') drawPin(ctx, x, y, size, colours.pin, colours.hole)
      else drawUnknown(ctx, x, y, size, colours.unknown, colours.unknownText)
      ctx.restore()
      linkedPaintStats.painted++
    }
    ctx.restore()
  }
}

let registered = false

/** Adds the painter to every spreadsheet renderer created from now on. Call before the first workbook renders. */
export function registerLinkedExtension(): void {
  if (registered) return
  registered = true
  SpreadsheetExtensionRegistry.add(LinkedDataExtension)
}

interface InterceptLocation {
  unitId: string
  subUnitId: string
  row: number
  col: number
  rawData: Nullable<ICellData>
  workbook: { getStyles(): { getStyleByCell(cell: Nullable<ICellData>): Nullable<{ pd?: { t?: number; b?: number; l?: number; r?: number } }> } }
}

/** Left padding for marked cells, display only. Needs the sheets plugin (the first workbook); returns null before that. */
export function interceptLinkedPadding(injector: Injector): IDisposable | null {
  if (!injector.has(SheetInterceptorService)) return null
  return injector.get(SheetInterceptorService).intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
    displayOnly: true,
    effect: InterceptorEffectEnum.Style,
    priority: 50,
    handler: (cell: Nullable<ICellData>, location: InterceptLocation, next: (cell: Nullable<ICellData>) => Nullable<ICellData>) => {
      const shown = next(cell)
      const marks = source
      if (!marks || !marks.hasMarks(location.unitId, location.subUnitId)) return shown
      if (!marks.markAt(location.unitId, location.subUnitId, location.row, location.col, location.rawData?.v)) return shown
      const style = location.workbook.getStyles().getStyleByCell(shown ?? location.rawData) ?? {}
      const pd = style.pd ?? {}
      const before = (shown as { interceptorStyle?: Record<string, unknown> } | null | undefined)?.interceptorStyle ?? {}
      return { ...shown, interceptorStyle: { ...before, pd: { ...pd, l: Math.max(pd.l ?? 0, ICON_ZONE) } } } as ICellData
    },
  } as never)
}

