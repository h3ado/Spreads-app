import type { ICellData, IStyleData } from '@univerjs/presets'
import { isDatePattern, formatValue } from '../../charts/format'
import { cellKey, type ColumnCell, keyId } from '../../dashboard/keys'
import { migrateSlicer, SLICER_COMPONENT_KEY, type SlicerSpec, type SlicerStyle } from '../../data/pivot/slicers'
import { rangeName } from '../a1'
import type { ExportContext, ExportSheet, ImportContext } from './context'
import { type AnchorOut, DRAWING_TYPE_DOM, drawingPosition, EMU_PER_PX, type FrameImport, placementForExport, type SheetGeometry, type UniverDrawing } from './drawings'
import { addExportName } from './names'
import { REL } from './package'
import { TABLE_RESOURCE, type UniverTable } from './tables'
import { worksheetExt } from './conditional-formatting'
import { attr, attrNS, child, children, descendants, escapeXml, fragment, insertOrdered, NS, numAttr, path, WORKSHEET_ORDER, xml } from './xml'

/**
 * Slicers on Excel tables (x14/x15 table slicers), both ways.
 *
 * A table slicer in a file is four things: a slicer cache part (`slicerCacheDefinition`
 * with an x15 `tableSlicerCache` naming the table id and column), listed in the
 * workbook's x15 `slicerCaches` ext; a slicers part per sheet (`slicer` name, caption,
 * cache, look), listed in the sheet's x15 `slicerList` ext; a drawing anchor whose
 * graphic frame holds `sle:slicer name=...` (with a text-box fallback for old Excel);
 * and a defined name `Slicer_<column>` = #N/A. The selection itself is the table's
 * AutoFilter criteria (and the rows it hides), not part of the slicer.
 *
 * In the app a slicer is a floating drawing whose `data.slicer` is a SlicerSpec
 * (src/data/pivot/slicers.ts) with `source: { kind: 'table', tableId }`. Slicers bound
 * to pivots (pivots export as values), timelines, and slicers over ranges or data
 * tables stay in the app only and are listed in the export report.
 */

const PART = 'Slicers'
export const SLICER_CACHE_REL = 'http://schemas.microsoft.com/office/2007/relationships/slicerCache'
const SLICER_CONTENT_TYPE = 'application/vnd.ms-excel.slicer+xml'
const SLICER_CACHE_CONTENT_TYPE = 'application/vnd.ms-excel.slicerCache+xml'
/** Workbook ext holding table slicer caches (Excel 2013+). */
export const WORKBOOK_SLICER_CACHES_URI = '{46BE6895-7355-4a93-B00E-2C351335B9C9}'
/** Workbook ext holding pivot slicer caches (Excel 2010). */
export const WORKBOOK_PIVOT_SLICER_CACHES_URI = '{BBE1A952-AA13-448e-AADC-164F8A28A991}'
/** Sheet ext listing table slicers. */
export const SHEET_TABLE_SLICERS_URI = '{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}'
/** Sheet ext listing pivot slicers. */
export const SHEET_PIVOT_SLICERS_URI = '{A8765BA9-456A-4dab-B4F3-ACF838C121DE}'
const TABLE_SLICER_CACHE_URI = '{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}'
const NS_X15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main'
const NS_SLE = 'http://schemas.microsoft.com/office/drawing/2010/slicer'
const NS_SLE15 = 'http://schemas.microsoft.com/office/drawing/2012/slicer'
const DEFAULT_ROW_HEIGHT_EMU = 241300

/** Excel's built-in slicer styles follow the theme accents: Light1 is accent 1 (blue), Light2 accent 2 (orange)... */
const STYLE_OUT: Record<SlicerStyle, string> = { blue: 'SlicerStyleLight1', orange: 'SlicerStyleLight2', gray: 'SlicerStyleLight3', green: 'SlicerStyleLight6', purple: 'SlicerStyleOther1' }
const STYLE_IN: Record<string, SlicerStyle> = {
  SlicerStyleLight1: 'blue', SlicerStyleLight2: 'orange', SlicerStyleLight3: 'gray', SlicerStyleLight4: 'orange', SlicerStyleLight5: 'blue', SlicerStyleLight6: 'green',
  SlicerStyleDark1: 'blue', SlicerStyleDark2: 'orange', SlicerStyleDark3: 'gray', SlicerStyleDark4: 'orange', SlicerStyleDark5: 'blue', SlicerStyleDark6: 'green',
  SlicerStyleOther1: 'purple', SlicerStyleOther2: 'gray',
}

// ------------------------------------------------------------------ cell values

type Styles = Record<string, IStyleData | null | undefined>

/** A snapshot cell as a slicer column cell (src/dashboard/keys.ts). */
export function snapshotCell(cell: ICellData | null | undefined, styles: Styles): ColumnCell {
  const style = typeof cell?.s === 'string' ? styles[cell.s] : (cell?.s as IStyleData | undefined)
  const pattern = style?.n?.pattern ?? null
  const rich = cell?.p?.body?.dataStream?.replace(/\r?\n$/, '')
  let value: ColumnCell['value'] = null
  if (rich) value = rich
  else if (cell && cell.v !== undefined && cell.v !== null && cell.v !== '') {
    if (cell.t === 3) value = cell.v === true || cell.v === 1 || String(cell.v).toUpperCase() === 'TRUE'
    else if (typeof cell.v === 'number') value = cell.v
    else if (typeof cell.v === 'boolean') value = cell.v
    else if (cell.t === 2 && Number.isFinite(Number(cell.v))) value = Number(cell.v)
    else value = String(cell.v)
  }
  const date = typeof value === 'number' && isDatePattern(pattern)
  const label = typeof value === 'number' ? (pattern ? formatValue(value, pattern) : String(Number(value.toPrecision(12)))) : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : value ?? ''
  return { value, date, text: typeof value === 'number' ? String(value) : label, label }
}

// ------------------------------------------------------------------ export

interface PendingSlicer {
  name: string
  cacheName: string
  caption: string
  sheet: ExportSheet
  table: NonNullable<ExportContext['tableParts']> extends Map<string, infer T> ? T : never
  column: number
  spec: SlicerSpec
}

const pending = new WeakMap<ExportContext, PendingSlicer[]>()

function uniqueName(base: string, taken: Set<string>): string {
  let name = base
  for (let n = 1; taken.has(name.toLowerCase()); n++) name = `${base} ${n}`
  taken.add(name.toLowerCase())
  return name
}

/** A defined-name-safe cache name: Slicer_Region, Slicer_Order_Date1... */
function cacheNameFor(column: string, taken: Set<string>): string {
  const base = `Slicer_${column.replace(/[^A-Za-z0-9_.]/g, '_')}`
  let name = base
  for (let n = 1; taken.has(name.toLowerCase()); n++) name = `${base}${n}`
  taken.add(name.toLowerCase())
  return name
}

/** Drawing exporter hook (drawings.ts): an anchor for a table slicer, or null with a report line. */
export function slicerAnchor(ctx: ExportContext, sheet: ExportSheet, drawing: UniverDrawing, geometry: SheetGeometry): AnchorOut | null {
  if (drawing.componentKey !== SLICER_COMPONENT_KEY) return null
  const spec = migrateSlicer((drawing.data as { slicer?: unknown } | undefined)?.slicer)
  const label = spec ? `"${spec.title || spec.column}"` : ''
  if (!spec) return null
  if (spec.kind === 'timeline') {
    ctx.report.dropped(PART, `Timeline ${label} on ${sheet.name} stays in this app only (Excel timelines need a pivot table)`)
    return null
  }
  if (!spec.source) {
    ctx.report.dropped(PART, `Slicer ${label} on ${sheet.name} filters a pivot table; pivots are exported as values, so the slicer stays in this app only`)
    return null
  }
  if (spec.source.kind !== 'table') {
    ctx.report.dropped(PART, `Slicer ${label} on ${sheet.name} reads ${spec.source.kind === 'range' ? 'a range' : 'a data table'}; Excel slicers need a table or pivot table, so it stays in this app only`)
    return null
  }
  const table = ctx.tableParts?.get(spec.source.tableId)
  const column = table ? table.columns.findIndex((name) => name.trim().toLowerCase() === spec.column.trim().toLowerCase()) : -1
  if (!table || column < 0) {
    ctx.report.dropped(PART, `Slicer ${label} on ${sheet.name} reads a table or column that was not exported, and was left out`)
    return null
  }
  const list = pending.get(ctx) ?? []
  pending.set(ctx, list)
  const names = new Set(list.map((item) => item.name.toLowerCase()))
  const caches = new Set(list.map((item) => item.cacheName.toLowerCase()))
  const caption = spec.title || table.columns[column]
  const entry: PendingSlicer = { name: uniqueName(caption, names), cacheName: cacheNameFor(table.columns[column], caches), caption, sheet, table, column, spec }
  list.push(entry)
  const sourceTable = spec.source.tableId
  const extraTargets = (spec.targets ?? []).filter((t) => !(t.kind === 'table' && t.tableId === sourceTable))
  if (extraTargets.length || spec.pivotIds.length) {
    ctx.report.approximated(PART, `Slicer ${label} also filters charts, ranges or other tables here; in Excel it filters only table ${table.name}`)
  }
  const placement = placementForExport(drawing, geometry)
  const cx = Math.round(placement.width * EMU_PER_PX)
  const cy = Math.round(placement.height * EMU_PER_PX)
  return {
    placement,
    build: async (_drawingPath, shapeId) => xml('mc:AlternateContent', { 'xmlns:mc': NS.mc },
      xml('mc:Choice', { 'xmlns:sle15': NS_SLE15, Requires: 'sle15' },
        xml('xdr:graphicFrame', { macro: '' },
          xml('xdr:nvGraphicFramePr', {}, xml('xdr:cNvPr', { id: shapeId, name: entry.name }), xml('xdr:cNvGraphicFramePr')),
          xml('xdr:xfrm', {}, xml('a:off', { x: 0, y: 0 }), xml('a:ext', { cx: 0, cy: 0 })),
          xml('a:graphic', {}, xml('a:graphicData', { uri: NS_SLE }, xml('sle:slicer', { 'xmlns:sle': NS_SLE, name: entry.name }))))),
      xml('mc:Fallback', {},
        xml('xdr:sp', { macro: '', textlink: '' },
          xml('xdr:nvSpPr', {}, xml('xdr:cNvPr', { id: shapeId + 1, name: '' }), xml('xdr:cNvSpPr', {}, xml('a:spLocks', { noTextEdit: 1 }))),
          xml('xdr:spPr', {}, xml('a:xfrm', {}, xml('a:off', { x: 0, y: 0 }), xml('a:ext', { cx, cy })), xml('a:prstGeom', { prst: 'rect' }, xml('a:avLst')),
            xml('a:solidFill', {}, xml('a:prstClr', { val: 'white' })), xml('a:ln', { w: 1 }, xml('a:solidFill', {}, xml('a:prstClr', { val: 'green' })))),
          xml('xdr:txBody', {}, xml('a:bodyPr', { vertOverflow: 'clip', horzOverflow: 'clip' }), xml('a:lstStyle'),
            xml('a:p', {}, xml('a:r', {}, xml('a:rPr', { lang: 'en-US', sz: 1100 }), `<a:t>${escapeXml('This shape represents a table slicer. Table slicers are supported in Excel 2013 or later.')}</a:t>`)))))),
  }
}

/** Sets `hidden="1"` on the given rows of a worksheet part (creating empty rows where needed). */
function hideRows(sheet: ExportSheet, rows: Iterable<number>): void {
  const doc = sheet.doc
  const data = child(doc.documentElement, 'sheetData')
  if (!data) return
  const existing = new Map(children(data, 'row').map((el) => [Number(attr(el, 'r')), el]))
  for (const row of [...new Set(rows)].sort((a, b) => a - b)) {
    const r = row + 1
    let el = existing.get(r)
    if (!el) {
      ;[el] = fragment(doc, xml('row', { r }))
      const next = children(data, 'row').find((other) => Number(attr(other, 'r')) > r)
      if (next) data.insertBefore(el, next)
      else data.appendChild(el)
      existing.set(r, el)
    }
    el.setAttribute('hidden', '1')
  }
}

/** Writes the slicer parts for the anchors drawings.ts placed (run after exportDrawings, before names are written). */
export async function exportSlicers(ctx: ExportContext): Promise<void> {
  const list = pending.get(ctx)
  if (!list?.length) return
  const styles = (ctx.data.styles ?? {}) as Styles

  // Selections: the table's AutoFilter, and the rows it hides.
  const filtersByTable = new Map<string, Map<number, string>>()
  for (const item of list) {
    const { table, column, spec } = item
    if (spec.selected === null) continue
    const keep = new Set(spec.selected.map(keyId))
    // The table's own sheet, which need not be the slicer's.
    const tableSheet = ctx.sheets.find((s) => s.id === table.sheetId)
    if (!tableSheet) continue
    const cellData = (tableSheet.data.cellData ?? {}) as Record<number, Record<number, ICellData>>
    const vals = new Set<string>()
    let blank = false
    const hidden: number[] = []
    for (let r = table.range.startRow + 1; r <= table.range.endRow; r++) {
      const cell = snapshotCell(cellData[r]?.[table.range.startColumn + column], styles)
      if (keep.has(keyId(cellKey(cell, spec.group)))) {
        if (cell.value === null) blank = true
        else vals.add(cell.label)
      } else hidden.push(r)
    }
    const markup = xml('filterColumn', { colId: column }, xml('filters', { blank: blank ? 1 : undefined }, ...[...vals].map((val) => xml('filter', { val }))))
    const byColumn = filtersByTable.get(table.path) ?? new Map<number, string>()
    byColumn.set(column, markup)
    filtersByTable.set(table.path, byColumn)
    hideRows(tableSheet, hidden)
  }
  for (const [tablePath, byColumn] of filtersByTable) {
    const doc = await ctx.pkg.xml(tablePath)
    const root = doc?.documentElement
    const table = list.find((item) => item.table.path === tablePath)!.table
    if (!doc || !root) continue
    for (const el of children(root, 'autoFilter')) root.removeChild(el)
    const [autoFilter] = fragment(doc, xml('autoFilter', { ref: rangeName(table.range) }, ...[...byColumn.entries()].sort((a, b) => a[0] - b[0]).map(([, markup]) => markup)))
    // autoFilter comes first in CT_Table (the package writes the changed part back).
    root.insertBefore(autoFilter, children(root)[0] ?? null)
  }

  // Slicer caches, one per slicer, listed in the workbook.
  const cacheIds: string[] = []
  for (const item of list) {
    const cachePath = ctx.pkg.freePath((n) => `xl/slicerCaches/slicerCache${n}.xml`)
    ctx.pkg.setText(cachePath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml('slicerCacheDefinition', {
      xmlns: NS.x14, 'xmlns:mc': NS.mc, 'mc:Ignorable': 'x', 'xmlns:x': NS.main, name: item.cacheName, sourceName: item.table.columns[item.column],
    }, xml('extLst', {}, xml('x:ext', { uri: TABLE_SLICER_CACHE_URI, 'xmlns:x15': NS_X15 },
      xml('x15:tableSlicerCache', { tableId: item.table.id, column: item.column + 1, sortOrder: item.spec.look?.sort === 'desc' ? 'descending' : undefined, crossFilter: item.spec.look?.hideEmpty ? 'showItemsWithDataAtTop' : undefined }))))}`)
    await ctx.pkg.addOverride(cachePath, SLICER_CACHE_CONTENT_TYPE)
    cacheIds.push(await ctx.pkg.addRel(ctx.workbookPath, SLICER_CACHE_REL, cachePath))
    addExportName(ctx, { name: item.cacheName, formula: '#N/A' })
  }
  const workbook = ctx.workbookDoc.documentElement
  let extLst = child(workbook, 'extLst')
  if (!extLst) {
    ;[extLst] = fragment(ctx.workbookDoc, xml('extLst'))
    workbook.appendChild(extLst)
  }
  const [ext] = fragment(ctx.workbookDoc, xml('ext', { uri: WORKBOOK_SLICER_CACHES_URI, 'xmlns:x15': NS_X15 },
    xml('x15:slicerCaches', { 'xmlns:x14': NS.x14 }, ...cacheIds.map((id) => xml('x14:slicerCache', { 'r:id': id })))), { r: NS.r })
  extLst.appendChild(ext)
  if (!workbook.getAttribute('xmlns:r')) workbook.setAttribute('xmlns:r', NS.r)

  // One slicers part per sheet, listed in the sheet's ext.
  const bySheet = new Map<ExportSheet, PendingSlicer[]>()
  for (const item of list) bySheet.set(item.sheet, [...(bySheet.get(item.sheet) ?? []), item])
  for (const [sheet, items] of bySheet) {
    const partPath = ctx.pkg.freePath((n) => `xl/slicers/slicer${n}.xml`)
    ctx.pkg.setText(partPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml('slicers', { xmlns: NS.x14, 'xmlns:mc': NS.mc, 'mc:Ignorable': 'x', 'xmlns:x': NS.main },
      ...items.map((item) => xml('slicer', {
        name: item.name,
        cache: item.cacheName,
        caption: item.caption,
        columnCount: item.spec.look?.columns && item.spec.look.columns > 1 ? item.spec.look.columns : undefined,
        showCaption: item.spec.look?.showHeader === false ? 0 : undefined,
        style: item.spec.look?.style ? STYLE_OUT[item.spec.look.style] : undefined,
        rowHeight: Math.round((item.spec.look?.itemHeight ?? 26) * EMU_PER_PX) || DEFAULT_ROW_HEIGHT_EMU,
      })))}`)
    await ctx.pkg.addOverride(partPath, SLICER_CONTENT_TYPE)
    const rid = await ctx.pkg.addRel(sheet.path, REL.slicer, partPath)
    const sheetExt = worksheetExt(sheet, SHEET_TABLE_SLICERS_URI, { x15: NS_X15 })
    const [slicerList] = fragment(sheet.doc, xml('x14:slicerList', { 'xmlns:x14': NS.x14 }, xml('x14:slicer', { 'r:id': rid })), { r: NS.r })
    sheetExt.appendChild(slicerList)
    // The ext list goes last in the worksheet; worksheetExt has placed it.
    insertOrdered(sheet.doc.documentElement, child(sheet.doc.documentElement, 'extLst')!, WORKSHEET_ORDER)
  }
  ctx.report.info(PART, `${list.length} table slicer(s) were exported as Excel slicers`)
}

// ------------------------------------------------------------------ import

interface ImportedCache {
  tableId: string
  /** 0-based column in the table. */
  column: number
  sourceName: string
  sort?: 'asc' | 'desc'
  hideEmpty?: boolean
}

interface ImportedSlicer {
  cache: ImportedCache
  caption: string
  columns?: number
  itemHeight?: number
  style?: SlicerStyle
  showHeader?: boolean
}

const imported = new WeakMap<ImportContext, Map<string, ImportedSlicer>>()

/** Reads table slicer caches and the sheets' slicer parts (run before drawings are imported). */
export async function importSlicers(ctx: ImportContext): Promise<void> {
  const caches = new Map<string, ImportedCache>()
  const workbookExt = children(path(ctx.workbookDoc?.documentElement, 'extLst'), 'ext')
  let pivotCaches = 0
  for (const ext of workbookExt) {
    const uri = attr(ext, 'uri')
    if (uri !== WORKBOOK_SLICER_CACHES_URI && uri !== WORKBOOK_PIVOT_SLICER_CACHES_URI) continue
    for (const ref of descendants(ext, 'slicerCache')) {
      const rel = await ctx.pkg.rel(ctx.workbookPath, attrNS(ref, NS.r, 'id'))
      const doc = rel ? await ctx.pkg.xml(rel.target) : null
      const root = doc?.documentElement
      const name = attr(root, 'name')
      const tableCache = descendants(root, 'tableSlicerCache')[0]
      if (!root || !name) continue
      if (!tableCache) {
        pivotCaches++
        continue
      }
      const sort = attr(tableCache, 'sortOrder')
      caches.set(name, {
        tableId: `table-x${attr(tableCache, 'tableId') ?? ''}`,
        column: (numAttr(tableCache, 'column') ?? 1) - 1,
        sourceName: attr(root, 'sourceName') ?? '',
        ...(sort === 'descending' ? { sort: 'desc' as const } : {}),
        ...(attr(tableCache, 'crossFilter') === 'showItemsWithDataAtTop' ? {} : {}),
      })
    }
  }
  if (pivotCaches) ctx.report.dropped(PART, `${pivotCaches} slicer(s) on pivot tables were left out (pivot tables are imported as their values)`)

  const slicers = new Map<string, ImportedSlicer>()
  for (const sheet of ctx.sheets) {
    for (const rel of await ctx.pkg.relsOfType(sheet.path, REL.slicer)) {
      const doc = await ctx.pkg.xml(rel.target)
      for (const el of children(doc?.documentElement, 'slicer')) {
        const name = attr(el, 'name')
        const cache = caches.get(attr(el, 'cache') ?? '')
        if (!name || !cache) continue
        const rowHeight = numAttr(el, 'rowHeight')
        const style = STYLE_IN[attr(el, 'style') ?? '']
        slicers.set(`${sheet.id}:${name}`, {
          cache,
          caption: attr(el, 'caption') ?? name,
          ...(numAttr(el, 'columnCount') && numAttr(el, 'columnCount')! > 1 ? { columns: Math.min(6, numAttr(el, 'columnCount')!) } : {}),
          ...(rowHeight ? { itemHeight: Math.max(16, Math.min(64, Math.round(rowHeight / EMU_PER_PX))) } : {}),
          ...(style ? { style } : {}),
          ...(attr(el, 'showCaption') === '0' ? { showHeader: false } : {}),
        })
      }
    }
  }
  imported.set(ctx, slicers)
}

/** The selection a table's AutoFilter gives one of its columns, as slicer keys (null: everything). */
function selectionFromTable(ctx: ImportContext, table: UniverTable, column: number, sheetData: Record<number, Record<number, ICellData>>): { selected: SlicerSpec['selected']; texts: string[] | null; hidden: number[] } {
  const xmlText = table.meta?.autoFilterXml
  if (!xmlText) return { selected: null, texts: null, hidden: [] }
  const match = new RegExp(`<filterColumn[^>]*colId="${column}"[^>]*>([\\s\\S]*?)</filterColumn>`).exec(xmlText)
  if (!match) return { selected: null, texts: null, hidden: [] }
  const vals = new Set([...match[1].matchAll(/<filter [^>]*val="([^"]*)"/g)].map((m) => m[1].replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&apos;/g, "'").replace(/&amp;/g, '&')))
  const blank = /<filters[^>]*blank="(1|true)"/.test(match[1])
  const styles = ctx.styles.styles as Styles
  const selected: SlicerSpec['selected'] = []
  const seen = new Set<string>()
  const texts = new Set<string>()
  const hidden: number[] = []
  for (let r = table.range.startRow + 1; r <= table.range.endRow; r++) {
    const cell = snapshotCell(sheetData[r]?.[table.range.startColumn + column], styles)
    const kept = cell.value === null ? blank : vals.has(cell.label) || vals.has(cell.text)
    if (!kept) {
      hidden.push(r)
      continue
    }
    texts.add(cell.value === null ? '__UNIVER_TABLE_FILTER_EMPTY__' : cell.text)
    const key = cellKey(cell)
    if (!seen.has(keyId(key))) {
      seen.add(keyId(key))
      selected.push(key)
    }
  }
  return { selected, texts: [...texts], hidden }
}

/** Drawing importer hook (drawings.ts): a slicer drawing for a `sle:slicer` frame on a table slicer. */
export async function importSlicerFrame(input: FrameImport): Promise<UniverDrawing | null> {
  const { ctx, sheet, frame, placement } = input
  const name = attr(descendants(frame, 'slicer')[0], 'name') ?? input.name
  // Timelines are reported once per sheet (whatif.ts), pivot slicers once per file (importSlicers).
  if (/timeslicer/.test(attr(descendants(frame, 'graphicData')[0], 'uri') ?? '')) return null
  const found = imported.get(ctx)?.get(`${sheet.id}:${name}`)
  if (!found) return null
  const resource = ctx.resources[TABLE_RESOURCE] as Record<string, { tables: UniverTable[]; tableFilteredOutRows: number[] }> | undefined
  let table: UniverTable | undefined
  let tableSheetId = ''
  for (const [sheetId, entry] of Object.entries(resource ?? {})) {
    const hit = entry.tables.find((t) => t.id === found.cache.tableId)
    if (hit) {
      table = hit
      tableSheetId = sheetId
    }
  }
  const columnName = table?.columns[found.cache.column]?.displayName ?? found.cache.sourceName
  if (!table || !columnName) {
    ctx.report.dropped(PART, `Slicer "${name}" on ${sheet.name} reads a table that was not imported, and was left out`)
    return null
  }
  const tableSheet = ctx.sheets.find((s) => s.id === tableSheetId)
  const sheetData = (tableSheet?.data.cellData ?? {}) as Record<number, Record<number, ICellData>>
  const selection = selectionFromTable(ctx, table, found.cache.column, sheetData)
  if (selection.texts && resource) {
    // Apply the slicer's selection as the table's own filter, instead of rows hidden by hand.
    const list = table.filters.tableColumnFilterList ?? []
    list[found.cache.column] = { filterType: 'manual', values: selection.texts }
    table.filters = { ...table.filters, tableColumnFilterList: list }
    const entry = resource[tableSheetId]
    entry.tableFilteredOutRows = [...new Set([...(entry.tableFilteredOutRows ?? []), ...selection.hidden])]
    for (const row of selection.hidden) {
      const data = tableSheet?.data.rowData?.[row]
      if (data?.hd) data.hd = 0
    }
  }
  const spec: SlicerSpec = {
    id: '',
    pivotIds: [],
    column: columnName,
    kind: 'list',
    selected: selection.selected,
    source: { kind: 'table', tableId: table.id },
    ...(found.caption !== columnName ? { title: found.caption } : {}),
  }
  const look = { ...(found.style ? { style: found.style } : {}), ...(found.columns ? { columns: found.columns } : {}), ...(found.itemHeight ? { itemHeight: found.itemHeight } : {}), ...(found.cache.sort ? { sort: found.cache.sort } : {}), ...(found.showHeader === false ? { showHeader: false } : {}) }
  if (Object.keys(look).length) spec.look = look
  const drawingId = `slicer-x${sheet.index + 1}-${Math.random().toString(36).slice(2, 10)}`
  spec.id = drawingId
  ctx.report.info(PART, 'Excel table slicers were imported as slicers that filter their table')
  return {
    subUnitId: sheet.id,
    drawingId,
    drawingType: DRAWING_TYPE_DOM,
    componentKey: SLICER_COMPONENT_KEY,
    data: { slicer: spec },
    allowTransform: true,
    ...drawingPosition(placement),
  }
}
