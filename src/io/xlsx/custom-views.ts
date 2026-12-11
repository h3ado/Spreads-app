import { columnName, parseCell } from '../a1'
import type { ExportContext, ImportContext } from './context'
import { parseSqref, sqrefOut } from './ranges'
import { attr, child, children, escapeXml, fragment, insertOrdered, numAttr, WORKBOOK_ORDER, WORKSHEET_ORDER } from './xml'

/**
 * Custom views (View > Custom Views): <customWorkbookViews> in workbook.xml
 * and one <customSheetView> per sheet and view, in both directions.
 *
 * Written: the view's name and GUID, the active sheet, and per sheet the zoom,
 * top-left cell, frozen panes and selection. Hidden rows/columns and filter
 * criteria stay in the app's SHEET_CUSTOM_VIEWS_PLUGIN resource only (Excel
 * keeps those in its own per-view row records, which this exporter does not
 * write); they survive Save as .sheet but not a round trip through Excel.
 */

export const VIEWS_RESOURCE = 'SHEET_CUSTOM_VIEWS_PLUGIN'

interface Box { startRow: number; endRow: number; startColumn: number; endColumn: number }
interface SheetView {
  selection?: Box[]
  activeCell?: { row: number; column: number }
  topLeft?: { row: number; column: number }
  zoom?: number
  hiddenRows?: number[]
  hiddenColumns?: number[]
  frozen?: { rows: number; columns: number; startRow: number; startColumn: number } | null
  filter?: unknown
}
interface View { guid: string; name: string; activeSheetId: string; sheets: Record<string, SheetView> }

const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/i
const cellRef = (cell: { row: number; column: number }) => `${columnName(cell.column)}${cell.row + 1}`

function sheetViewXml(guid: string, view: SheetView | undefined): string {
  const scale = Math.round((view?.zoom ?? 1) * 100)
  const attrs = [`guid="${guid}"`]
  if (scale !== 100) attrs.push(`scale="${Math.min(400, Math.max(10, scale))}"`)
  const frozenView = !!view?.frozen && !!(view.frozen.rows || view.frozen.columns)
  // With frozen panes Excel keeps the scroll position on the pane (its first visible cell), not on the view.
  if (!frozenView && view?.topLeft && (view.topLeft.row || view.topLeft.column)) attrs.push(`topLeftCell="${cellRef(view.topLeft)}"`)
  if (view?.hiddenRows?.length) attrs.push('hiddenRows="1"')
  if (view?.hiddenColumns?.length) attrs.push('hiddenColumns="1"')
  let pane = ''
  const frozen = view?.frozen
  const paneName = frozen ? (frozen.rows && frozen.columns ? 'bottomRight' : frozen.rows ? 'bottomLeft' : 'topRight') : null
  if (frozen && (frozen.rows || frozen.columns)) {
    const scroll = view?.topLeft
    const topLeft = cellRef({ row: Math.max(frozen.rows, scroll?.row ?? 0), column: Math.max(frozen.columns, scroll?.column ?? 0) })
    pane = `<pane${frozen.columns ? ` xSplit="${frozen.columns}"` : ''}${frozen.rows ? ` ySplit="${frozen.rows}"` : ''} topLeftCell="${topLeft}" activePane="${paneName}" state="frozen"/>`
  }
  let selection = ''
  if (view?.selection?.length) {
    const active = view.activeCell ?? { row: view.selection[0].startRow, column: view.selection[0].startColumn }
    selection = `<selection${paneName ? ` pane="${paneName}"` : ''} activeCell="${cellRef(active)}" sqref="${sqrefOut(view.selection)}"/>`
  }
  return `<customSheetView ${attrs.join(' ')}>${pane}${selection}</customSheetView>`
}

export function exportCustomViews(ctx: ExportContext): void {
  const views = ((ctx.resources[VIEWS_RESOURCE] as { views?: View[] } | undefined)?.views ?? []).filter((view) => GUID.test(view.guid) && view.name)
  if (!views.length) return
  // Excel's sheetId numbers (the <sheet sheetId> attribute), by position.
  const sheetEls = children(child(ctx.workbookDoc.documentElement, 'sheets'), 'sheet')
  const items = views.map((view) => {
    const index = Math.max(0, ctx.sheets.findIndex((sheet) => sheet.id === view.activeSheetId))
    const activeSheetId = attr(sheetEls[ctx.sheets[index]?.index ?? 0], 'sheetId') ?? '1'
    return `<customWorkbookView name="${escapeXml(view.name)}" guid="${view.guid.toUpperCase()}" windowWidth="1600" windowHeight="900" activeSheetId="${activeSheetId}"/>`
  })
  const [book] = fragment(ctx.workbookDoc, `<customWorkbookViews>${items.join('')}</customWorkbookViews>`)
  insertOrdered(ctx.workbookDoc.documentElement, book, WORKBOOK_ORDER)
  for (const sheet of ctx.sheets) {
    const markup = views.map((view) => sheetViewXml(view.guid.toUpperCase(), view.sheets[sheet.id])).join('')
    const [el] = fragment(sheet.doc, `<customSheetViews>${markup}</customSheetViews>`)
    insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
  }
  if (views.some((view) => Object.values(view.sheets).some((s) => s.hiddenRows?.length || s.hiddenColumns?.length || s.filter))) {
    ctx.report.approximated('Custom views', 'Hidden rows/columns and filters of custom views are kept in the app’s file only; Excel gets each view’s zoom, scroll position, frozen panes and selection')
  }
}

export function importCustomViews(ctx: ImportContext): void {
  const root = ctx.workbookDoc?.documentElement
  const bookViews = children(child(root, 'customWorkbookViews'), 'customWorkbookView')
  if (!bookViews.length) return
  const sheetEls = children(child(root, 'sheets'), 'sheet')
  const views: View[] = []
  for (const el of bookViews) {
    const guid = attr(el, 'guid')
    const name = attr(el, 'name')
    if (!guid || !name) continue
    const activeNumber = attr(el, 'activeSheetId')
    const activeIndex = sheetEls.findIndex((s) => attr(s, 'sheetId') === activeNumber)
    const view: View = { guid: guid.toUpperCase(), name, activeSheetId: ctx.sheets.find((s) => s.index === activeIndex)?.id ?? ctx.sheets[0]?.id ?? '', sheets: {} }
    for (const sheet of ctx.sheets) {
      const own = children(child(sheet.doc?.documentElement, 'customSheetViews'), 'customSheetView').find((v) => attr(v, 'guid')?.toUpperCase() === view.guid)
      if (!own) continue
      const sv: SheetView = {}
      const scale = numAttr(own, 'scale')
      if (scale) sv.zoom = scale / 100
      const topLeft = attr(own, 'topLeftCell')
      const tl = topLeft ? parseCell(topLeft) : null
      if (tl) sv.topLeft = tl
      const pane = child(own, 'pane')
      if (pane && attr(pane, 'state')?.startsWith('frozen')) {
        const rows = numAttr(pane, 'ySplit') ?? 0
        const columns = numAttr(pane, 'xSplit') ?? 0
        // The pane's top-left cell is where the scrolling part starts showing (the scroll position).
        const scroll = parseCell(attr(pane, 'topLeftCell') ?? '')
        if (scroll && (scroll.row > rows || scroll.column > columns)) sv.topLeft = scroll
        sv.frozen = { rows, columns, startRow: rows, startColumn: columns }
      } else sv.frozen = null
      const selection = child(own, 'selection')
      if (selection) {
        const ranges = parseSqref(attr(selection, 'sqref'))
        if (ranges.length) sv.selection = ranges.map(({ startRow, endRow, startColumn, endColumn }) => ({ startRow, endRow, startColumn, endColumn }))
        const active = parseCell(attr(selection, 'activeCell') ?? '')
        if (active) sv.activeCell = active
      }
      view.sheets[sheet.id] = sv
    }
    views.push(view)
  }
  if (views.length) ctx.resources[VIEWS_RESOURCE] = { version: 1, views }
}
