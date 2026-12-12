/**
 * Flash Fill's preview: the values it would write, drawn in grey italics inside the
 * empty cells of the column, before anything is written. A Univer sheet extension
 * (like the sparkline painter) registered with the grid at start-up; the preview
 * itself is set by `preview.tsx` in the lazily loaded tools chunk.
 */
import type { IRange, IScale, Univer } from '@univerjs/presets'
import {
  type IDrawInfo, IRenderManagerService, SHEET_EXTENSION_TYPE, SheetExtension, SpreadsheetExtensionRegistry, type SpreadsheetSkeleton,
  type UniverRenderingContext,
} from '@univerjs/preset-sheets-core'

export interface Ghost {
  unitId: string
  sheetId: string
  column: number
  /** Text per sheet row. */
  cells: Map<number, string>
}

let ghost: Ghost | null = null

export function currentGhost(): Ghost | null {
  return ghost
}

/** Shows (or with `null` clears) the preview and repaints the grid. */
export function setGhost(univer: Univer, next: Ghost | null): void {
  const previous = ghost
  ghost = next
  const renders = univer.__getInjector().get(IRenderManagerService)
  for (const unitId of new Set([previous?.unitId, next?.unitId])) {
    if (!unitId) continue
    const component = renders.getRenderUnitById(unitId)?.mainComponent as { makeForceDirty?(state?: boolean): void } | null | undefined
    component?.makeForceDirty?.(true)
  }
}

/** Grey, italic, a little smaller than cell text: clearly not a value yet. */
const GHOST_COLOR = '#8b9099'
const GHOST_FONT = 'italic 12px Arial, sans-serif'

export class FlashFillGhostExtension extends SheetExtension {
  override uKey = 'sheet-flash-fill-ghost'
  override type = SHEET_EXTENSION_TYPE.GRID
  // Above the cell text layer: the cells are empty, so nothing is covered.
  protected override Z_INDEX = 46
  override viewportCacheReusable = true

  override draw(ctx: UniverRenderingContext, _scale: IScale, skeleton: SpreadsheetSkeleton, diffRanges?: IRange[], more?: IDrawInfo): void {
    const current = ghost
    const worksheet = skeleton.worksheet
    if (!current || !worksheet || worksheet.getUnitId() !== current.unitId || worksheet.getSheetId() !== current.sheetId) return
    if (!worksheet.getColVisible(current.column)) return
    const ranges = more?.viewRanges?.length ? more.viewRanges : diffRanges?.length ? diffRanges : [skeleton.rowColumnSegment]
    ctx.save()
    ctx.font = GHOST_FONT
    ctx.fillStyle = GHOST_COLOR
    ctx.textBaseline = 'middle'
    const done = new Set<number>()
    for (const range of ranges) {
      if (current.column < range.startColumn || current.column > range.endColumn) continue
      for (let row = Math.max(0, range.startRow); row <= range.endRow; row++) {
        const text = current.cells.get(row)
        if (text === undefined || done.has(row) || !worksheet.getRowVisible(row)) continue
        done.add(row)
        const cell = skeleton.getCellWithCoordByIndex(row, current.column, false)
        const width = cell.endX - cell.startX
        const height = cell.endY - cell.startY
        if (width < 6 || height < 6) continue
        ctx.save()
        ctx.beginPath()
        ctx.rect(cell.startX, cell.startY, width, height)
        ctx.clip()
        ctx.fillText(text, cell.startX + 3, cell.startY + height / 2 + 0.5)
        ctx.restore()
      }
    }
    ctx.restore()
  }
}

let registered = false

/** Adds the painter to every spreadsheet renderer created from now on. Call before the first workbook renders. */
export function registerGhostExtension(): void {
  if (registered) return
  registered = true
  SpreadsheetExtensionRegistry.add(FlashFillGhostExtension)
}
