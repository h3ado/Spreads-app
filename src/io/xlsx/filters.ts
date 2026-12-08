import type { ExportContext, ImportContext } from './context'
import { quoteSheetName } from './context'
import { addDxf, importDxfs } from './dxf'
import { exportExtras, sheetExtras } from './extras'
import { addExportName } from './names'
import { absoluteArea, areaOut, parseArea } from './ranges'
import { attr, boolAttr, child, children, fragment, insertOrdered, numAttr, serializeNode, WORKSHEET_ORDER, xml } from './xml'

/**
 * AutoFilter and its sort state on plain ranges (table filters are in tables.ts).
 *
 * Univer's SHEET_FILTER_PLUGIN resource: `{ [sheetId]: { ref, filterColumns: [{ colId,
 * filters: { blank?, filters: [values] }, customFilters: { and?: 1, customFilters:
 * [{ operator, val }] }, colorFilters: { cellFillColors | cellTextColors } }],
 * cachedFilteredOut: [rows] } }`. `colId` is the sheet column; Excel's is relative
 * to the filter range. Criteria Univer cannot apply (top 10, dynamic, icon and date
 * group filters) and the sort state are kept in the extras resource and written back.
 * Rows the filter hides arrive hidden in the file and stay hidden.
 */

export const FILTER_RESOURCE = 'SHEET_FILTER_PLUGIN'
const PART = 'Filters'

interface UniverFilterColumn {
  colId: number
  filters?: { blank?: true; filters?: string[] }
  customFilters?: { and?: 1; customFilters: Array<{ val: string | number; operator?: string }> }
  colorFilters?: { cellFillColors?: Array<string | null>; cellTextColors?: string[] }
}

interface UniverFilter {
  ref: { startRow: number; endRow: number; startColumn: number; endColumn: number; rangeType?: number }
  filterColumns?: UniverFilterColumn[]
  cachedFilteredOut?: number[]
}

const markup = serializeNode

export async function importFilters(ctx: ImportContext): Promise<void> {
  const dxfs = await importDxfs(ctx)
  const out: Record<string, UniverFilter> = {}
  for (const sheet of ctx.sheets) {
    const el = child(sheet.doc?.documentElement, 'autoFilter')
    const area = parseArea(attr(el, 'ref') ?? '')
    if (!el || !area) continue
    const columns: UniverFilterColumn[] = []
    const kept: Record<number, string> = {}
    for (const column of children(el, 'filterColumn')) {
      const colId = area.startColumn + (numAttr(column, 'colId') ?? 0)
      const filters = child(column, 'filters')
      const custom = child(column, 'customFilters')
      const color = child(column, 'colorFilter')
      if (filters && !children(filters, 'dateGroupItem').length) {
        const values = children(filters, 'filter').map((f) => attr(f, 'val') ?? '')
        columns.push({ colId, filters: { ...(boolAttr(filters, 'blank') ? { blank: true as const } : {}), filters: values } })
      } else if (custom) {
        const list = children(custom, 'customFilter').map((f) => {
          const raw = attr(f, 'val') ?? ''
          const operator = attr(f, 'operator') ?? undefined
          return { val: raw !== '' && Number.isFinite(Number(raw)) ? Number(raw) : raw, ...(operator && operator !== 'equal' ? { operator } : {}) }
        })
        if (list.length) columns.push({ colId, customFilters: { ...(boolAttr(custom, 'and') ? { and: 1 as const } : {}), customFilters: list.slice(0, 2) as never } })
      } else if (color) {
        const style = dxfs[numAttr(color, 'dxfId') ?? -1]
        const byFont = attr(color, 'cellColor') === '0'
        const value = byFont ? style?.cl?.rgb : style?.bg?.rgb
        if (value) columns.push({ colId, colorFilters: byFont ? { cellTextColors: [value] } : { cellFillColors: [value] } })
        else kept[colId] = markup(column)
      } else {
        // top10, dynamicFilter, iconFilter, date groups.
        kept[colId] = markup(column)
        ctx.report.approximated(PART, 'Top 10, date, dynamic and icon filters are not applied in this app; the rows Excel hid stay hidden and the filter is kept for export')
      }
    }
    // Rows Excel hid with this filter, so Univer shows the same rows and can clear them.
    const hidden: number[] = []
    for (let r = area.startRow + 1; r <= area.endRow; r++) if (sheet.data.rowData?.[r]?.hd) hidden.push(r)
    out[sheet.id] = { ref: { startRow: area.startRow, endRow: area.endRow, startColumn: area.startColumn, endColumn: area.endColumn, rangeType: 0 }, filterColumns: columns, cachedFilteredOut: hidden }
    if (Object.keys(kept).length) sheetExtras(ctx, sheet.id).filter = { ref: areaOut(area), columns: kept }
    const sort = child(el, 'sortState') ?? child(sheet.doc?.documentElement, 'sortState')
    if (sort) {
      sheetExtras(ctx, sheet.id).sortState = markup(sort)
      ctx.report.info(PART, 'The AutoFilter sort order is kept for export; the rows are already in sorted order')
    }
  }
  if (Object.keys(out).length) ctx.resources[FILTER_RESOURCE] = out
}

export async function exportFilters(ctx: ExportContext): Promise<void> {
  const stored = ctx.resources[FILTER_RESOURCE] as Record<string, UniverFilter> | undefined
  const extras = exportExtras(ctx)
  for (const sheet of ctx.sheets) {
    const filter = stored?.[sheet.id]
    if (!filter?.ref) continue
    const ref = areaOut(filter.ref)
    const kept = extras.sheets[sheet.id]?.filter
    const columns = new Map<number, string>()
    for (const column of filter.filterColumns ?? []) {
      const colId = column.colId - filter.ref.startColumn
      if (colId < 0 || column.colId > filter.ref.endColumn) continue
      let inner = ''
      if (column.filters) {
        inner = xml('filters', { blank: column.filters.blank ? 1 : undefined }, ...(column.filters.filters ?? []).map((val) => xml('filter', { val })))
      } else if (column.customFilters?.customFilters?.length) {
        inner = xml('customFilters', { and: column.customFilters.and ? 1 : undefined },
          ...column.customFilters.customFilters.map((f) => xml('customFilter', { operator: f.operator && f.operator !== 'equal' ? f.operator : undefined, val: String(f.val) })))
      } else if (column.colorFilters) {
        const fill = column.colorFilters.cellFillColors?.find((c): c is string => !!c)
        const font = column.colorFilters.cellTextColors?.[0]
        if (fill) inner = xml('colorFilter', { dxfId: await addDxf(ctx, { bg: { rgb: fill } }) })
        else if (font) inner = xml('colorFilter', { dxfId: await addDxf(ctx, { cl: { rgb: font } }), cellColor: 0 })
      }
      if (inner) columns.set(colId, xml('filterColumn', { colId }, inner))
    }
    // Criteria kept from the imported file, where the app set none of its own on that column.
    if (kept && kept.ref === ref) {
      for (const [col, xmlText] of Object.entries(kept.columns)) {
        const colId = Number(col) - filter.ref.startColumn
        if (!columns.has(colId)) columns.set(colId, xmlText.replace(/colId="\d+"/, `colId="${colId}"`))
      }
    }
    const sort = extras.sheets[sheet.id]?.sortState ?? ''
    const markupText = xml('autoFilter', { ref }, ...[...columns.entries()].sort((a, b) => a[0] - b[0]).map(([, text]) => text), sort)
    const [el] = fragment(sheet.doc, markupText)
    insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
    addExportName(ctx, { name: '_xlnm._FilterDatabase', localSheetId: sheet.index, hidden: true, formula: `${quoteSheetName(sheet.name)}!${absoluteArea(filter.ref)}` })
    if ((filter.filterColumns ?? []).some((column) => column.colorFilters?.cellFillColors?.includes(null))) {
      ctx.report.approximated(PART, '"No fill" colour filters were exported as filters on the remaining colours only')
    }
  }
}
