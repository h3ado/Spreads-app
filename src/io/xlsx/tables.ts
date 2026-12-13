import type { ICellData, IWorkbookData } from '@univerjs/presets'
import { rangeName } from '../a1'
import type { ExportContext, ImportContext } from './context'
import { addFormulaPrefixes, stripFormulaPrefixes } from './formulas'
import { CONTENT_TYPE, REL } from './package'
import { parseArea } from './ranges'
import type { FileReport } from './report'
import { layoutFromStored, type StoredTables } from '../../tables/layout'
import { type StructuredRefContext, toDisplayForm, toFileForm } from '../../tables/structured-refs'
import { attr, boolAttr, child, children, fragment, insertOrdered, NS, numAttr, serializeXml, text, WORKSHEET_ORDER, xml, xmlText } from './xml'

/**
 * Tables (Excel ListObjects).
 *
 * Univer keeps them in the SHEET_TABLE_PLUGIN resource as
 * `{ [sheetId]: { tables: [{ id, name, range, options: { showHeader, showFooter,
 * showAutoFilter, tableStyleId }, filters, columns: [{ id, displayName, dataType,
 * formula, totalsRowFunction, totalsRowLabel, ... }], meta }], tableFilteredOutRows } }`.
 * Univer's range covers the header and data rows; it has no totals row, so an
 * Excel totals row stays as ordinary cells below the table (its SUBTOTAL formulas
 * keep working) and `meta.totalsRowCount` remembers it for export. The Excel style
 * name, stripe flags, calculated-column formulas (structured references as text)
 * and in-table filter criteria are kept in `meta` too.
 *
 * Structured references: files hold them as `Table1[[#This Row],[Qty]]` with the
 * table always named; cells show them as Excel does (`[@Qty]` inside the table,
 * `Table1[@Qty]` elsewhere). Import converts to the shown form, export back
 * (src/tables/structured-refs.ts). A calculated column's formula is kept in the
 * column's `meta.calculatedColumnFormula`, in the shown form.
 */

export const TABLE_RESOURCE = 'SHEET_TABLE_PLUGIN'
const PART = 'Tables'

export interface UniverTableColumn {
  id: string
  displayName: string
  dataType: string
  formula: string
  totalsRowFunction?: string
  totalsRowLabel?: string
  totalsRowFormula?: string
  showFilterButton?: boolean
  meta: Record<string, unknown>
  style: Record<string, unknown>
}

export interface UniverTable {
  id: string
  name: string
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  options: { showHeader?: boolean; showFooter?: boolean; showAutoFilter?: boolean; tableStyleId?: string }
  filters: { tableColumnFilterList?: unknown[] }
  columns: UniverTableColumn[]
  meta: {
    totalsRowCount?: number
    excelStyle?: string
    showRowStripes?: boolean
    showColumnStripes?: boolean
    showFirstColumn?: boolean
    showLastColumn?: boolean
    /** The table's <autoFilter> as XML, when it held criteria. */
    autoFilterXml?: string
    [key: string]: unknown
  }
}

type TableResource = Record<string, { tables: UniverTable[]; tableFilteredOutRows: number[] }>

/** Univer's built-in table themes, roughly matched to Excel's colour families. */
function themeFor(style: string | null): string {
  const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(style ?? '')
  if (!m) return 'table-default-0'
  // Excel's styles cycle through 7 colours (none, accent 1-6); Univer has 6 defaults.
  const colour = (Number(m[2]) - 1) % 7
  return `table-default-${Math.max(0, colour - 1) % 6}`
}

export async function importTables(ctx: ImportContext): Promise<void> {
  const out: TableResource = {}
  for (const sheet of ctx.sheets) {
    for (const rel of await ctx.pkg.relsOfType(sheet.path, REL.table)) {
      const doc = await ctx.pkg.xml(rel.target)
      const root = doc?.documentElement
      const area = parseArea(attr(root, 'ref') ?? '')
      if (!root || !area) continue
      const name = attr(root, 'displayName') ?? attr(root, 'name') ?? 'Table'
      const headerRows = numAttr(root, 'headerRowCount') ?? 1
      const totalsRows = numAttr(root, 'totalsRowCount') ?? 0
      if (headerRows === 0) ctx.report.approximated(PART, `Table ${name} has no header row in Excel; this app shows its first row as headers`)
      const style = child(root, 'tableStyleInfo')
      const styleName = attr(style, 'name')
      const columns: UniverTableColumn[] = children(child(root, 'tableColumns'), 'tableColumn').map((el, i) => {
        const calculated = text(child(el, 'calculatedColumnFormula')).trim()
        const totals = text(child(el, 'totalsRowFormula')).trim()
        // The header cell is what Excel shows (and requires the name to match); trust it first.
        const header = headerText((sheet.data.cellData as Record<number, Record<number, ICellData>> | undefined)?.[area.startRow]?.[area.startColumn + i])
        const column: UniverTableColumn = {
          id: `${name}-col-${i + 1}`,
          displayName: (headerRows ? header : null) ?? attr(el, 'name') ?? `Column${i + 1}`,
          dataType: 'none',
          formula: '',
          showFilterButton: true,
          meta: calculated ? { calculatedColumnFormula: `=${stripFormulaPrefixes(calculated)}` } : {},
          style: {},
        }
        const fn = attr(el, 'totalsRowFunction')
        if (fn) column.totalsRowFunction = fn
        if (totals) column.totalsRowFormula = `=${stripFormulaPrefixes(totals)}`
        const label = attr(el, 'totalsRowLabel')
        if (label) column.totalsRowLabel = label
        return column
      })
      const autoFilter = child(root, 'autoFilter')
      const hasCriteria = children(autoFilter, 'filterColumn').length > 0 || child(root, 'sortState') !== null
      if (hasCriteria) ctx.report.approximated(PART, `Filter and sort settings inside table ${name} are kept for export but not applied`)
      const table: UniverTable = {
        id: `table-x${attr(root, 'id') ?? Math.random().toString(36).slice(2)}`,
        name,
        range: { startRow: area.startRow, endRow: area.endRow - totalsRows, startColumn: area.startColumn, endColumn: area.endColumn },
        options: { showHeader: true, showFooter: false, showAutoFilter: autoFilter !== null, tableStyleId: themeFor(styleName) },
        filters: { tableColumnFilterList: [] },
        columns,
        meta: {
          ...(totalsRows ? { totalsRowCount: totalsRows } : {}),
          ...(styleName ? { excelStyle: styleName } : {}),
          showRowStripes: boolAttr(style, 'showRowStripes', true),
          showColumnStripes: boolAttr(style, 'showColumnStripes'),
          showFirstColumn: boolAttr(style, 'showFirstColumn'),
          showLastColumn: boolAttr(style, 'showLastColumn'),
          ...(hasCriteria && doc ? { autoFilterXml: serializeXml(doc).replace(/^<\?xml[^>]*>\s*/, '') } : {}),
        },
      }
      if (styleName && styleName !== 'TableStyleMedium2') ctx.report.approximated(PART, `Table style ${styleName} is shown with the closest built-in table style; the Excel style name is kept for export`)
      if (totalsRows) ctx.report.info(PART, 'Table totals rows are kept as ordinary cells below the table')
      const entry = (out[sheet.id] ??= { tables: [], tableFilteredOutRows: [] })
      entry.tables.push(table)
    }
  }
  if (Object.keys(out).length) {
    ctx.resources[TABLE_RESOURCE] = out
    showStructuredReferences(ctx, out)
  }
}

/** Cells inside a table drop their own table's name from `[@Col]` references, as Excel shows them. */
function showStructuredReferences(ctx: ImportContext, stored: TableResource): void {
  const names = Object.fromEntries(ctx.sheets.map((sheet) => [sheet.id, sheet.name]))
  const tables = layoutFromStored('import', stored as StoredTables, names)
  for (const sheet of ctx.sheets) {
    const cells = sheet.data.cellData as Record<number, Record<number, ICellData>> | undefined
    for (const table of tables.filter((item) => item.sheetId === sheet.id)) {
      for (let r = table.range.startRow; r <= table.range.endRow + table.totalsRowCount; r++) {
        for (let c = table.range.startColumn; c <= table.range.endColumn; c++) {
          const cell = cells?.[r]?.[c]
          if (typeof cell?.f === 'string' && cell.f.includes('[')) cell.f = toDisplayForm(cell.f, { tables, current: { sheetName: sheet.name, row: r, column: c } })
        }
      }
    }
  }
  for (const [sheetId, entry] of Object.entries(stored)) {
    for (const table of entry.tables) {
      table.columns.forEach((column, i) => {
        const formula = column.meta?.calculatedColumnFormula
        if (typeof formula !== 'string') return
        const current = { sheetName: names[sheetId] ?? '', row: table.range.startRow + 1, column: table.range.startColumn + i }
        column.meta.calculatedColumnFormula = toDisplayForm(formula, { tables, current })
      })
    }
  }
}

/** The rewrite's table list for a workbook about to be written, with the cell a formula is in. */
function referenceContext(data: IWorkbookData, stored: TableResource): (sheetId: string, row: number, column: number) => StructuredRefContext {
  const names = Object.fromEntries(Object.entries(data.sheets ?? {}).map(([id, sheet]) => [id, sheet?.name ?? id]))
  const tables = layoutFromStored(data.id ?? 'export', stored as StoredTables, names)
  return (sheetId, row, column) => ({ tables, current: { sheetName: names[sheetId] ?? sheetId, row, column } })
}

/** Header cell text: what Excel requires each table column's name to equal. */
function headerText(cell: ICellData | undefined): string | null {
  if (!cell) return null
  if (cell.p?.body?.dataStream) return cell.p.body.dataStream.replace(/\r\n$/, '')
  if (cell.v === null || cell.v === undefined || cell.v === '') return null
  return String(cell.v)
}

/**
 * Before the cells are written: Excel repairs a file whose table header cells do not
 * hold the column names, so empty or formula headers get their column's name.
 */
export function prepareTables(data: IWorkbookData, report: FileReport): IWorkbookData {
  const resource = data.resources?.find((item) => item.name === TABLE_RESOURCE)
  if (!resource?.data) return data
  let stored: TableResource
  try {
    stored = JSON.parse(resource.data) as TableResource
  } catch {
    return data
  }
  const sheets = { ...data.sheets }
  // Structured references in every cell, as files hold them.
  const context = referenceContext(data, stored)
  for (const [sheetId, sheet] of Object.entries(sheets)) {
    if (!sheet?.cellData) continue
    let cellData: Record<number, Record<number, ICellData>> | null = null
    for (const [r, row] of Object.entries(sheet.cellData as Record<number, Record<number, ICellData>>)) {
      for (const [c, cell] of Object.entries(row ?? {})) {
        if (typeof cell?.f !== 'string' || !cell.f.includes('[')) continue
        const f = toFileForm(cell.f, context(sheetId, Number(r), Number(c)))
        if (f === cell.f) continue
        cellData ??= { ...(sheet.cellData as Record<number, Record<number, ICellData>>) }
        cellData[Number(r)] = { ...cellData[Number(r)], [c]: { ...cell, f } }
      }
    }
    if (cellData) sheets[sheetId] = { ...sheet, cellData }
  }
  for (const [sheetId, entry] of Object.entries(stored)) {
    const sheet = sheets[sheetId]
    if (!sheet) continue
    const cellData = { ...(sheet.cellData ?? {}) } as Record<number, Record<number, ICellData>>
    for (const table of entry?.tables ?? []) {
      const row = table.range.startRow
      table.columns.forEach((column, i) => {
        const c = table.range.startColumn + i
        const cell = cellData[row]?.[c]
        if (cell?.f || headerText(cell) === null) {
          cellData[row] = { ...(cellData[row] ?? {}), [c]: { ...(cell ?? {}), v: column.displayName, t: 1, f: undefined, si: undefined } }
          if (cell?.f) report.approximated(PART, 'A formula in a table header was replaced by its column name (Excel headers hold text)')
        }
      })
    }
    sheets[sheetId] = { ...sheet, cellData }
  }
  return { ...data, sheets }
}

/** A calculated column's formula as the file stores it (its first data row is where it is placed). */
function calculatedForFile(formula: string, context: (sheetId: string, row: number, column: number) => StructuredRefContext, sheetId: string, table: UniverTable, i: number): string {
  return toFileForm(formula, context(sheetId, table.range.startRow + 1, table.range.startColumn + i))
}

function tableName(name: string, taken: Set<string>): string {
  let base = name.replace(/[^A-Za-z0-9_.\\À-￿]/g, '_')
  if (!/^[A-Za-z_\\À-￿]/.test(base)) base = `_${base}`
  let candidate = base
  for (let n = 2; taken.has(candidate.toLowerCase()); n++) candidate = `${base}${n}`
  taken.add(candidate.toLowerCase())
  return candidate
}

export async function exportTables(ctx: ExportContext): Promise<void> {
  const stored = ctx.resources[TABLE_RESOURCE] as TableResource | undefined
  if (!stored) return
  const taken = new Set<string>()
  let tableId = 0
  const names = Object.fromEntries(ctx.sheets.map((sheet) => [sheet.id, sheet.name]))
  const tables = layoutFromStored('export', stored as StoredTables, names)
  const context = (sheetId: string, row: number, column: number): StructuredRefContext => ({ tables, current: { sheetName: names[sheetId] ?? sheetId, row, column } })
  for (const sheet of ctx.sheets) {
    const tables = stored[sheet.id]?.tables ?? []
    const parts: string[] = []
    for (const table of tables) {
      if (!table?.range || !table.columns?.length) continue
      const totals = table.meta?.totalsRowCount ?? 0
      const ref = rangeName({ ...table.range, endRow: table.range.endRow + totals })
      const names = new Set<string>()
      const columnNames: string[] = []
      const columns = table.columns.map((column, i) => {
        // The header cell's text wins: Excel insists the two match.
        let name = headerText((sheet.data.cellData as Record<number, Record<number, ICellData>> | undefined)?.[table.range.startRow]?.[table.range.startColumn + i]) ?? column.displayName
        name = name.replace(/\r?\n/g, ' ')
        let unique = name
        for (let n = 2; names.has(unique.toLowerCase()); n++) unique = `${name}${n}`
        names.add(unique.toLowerCase())
        columnNames.push(unique)
        const stated = column.meta?.calculatedColumnFormula as string | undefined
        const calculated = stated ? calculatedForFile(stated, context, sheet.id, table, i) : undefined
        return xml('tableColumn', {
          id: i + 1,
          name: unique,
          totalsRowFunction: totals ? column.totalsRowFunction : undefined,
          totalsRowLabel: totals ? column.totalsRowLabel : undefined,
        },
        calculated ? xmlText('calculatedColumnFormula', addFormulaPrefixes(calculated.replace(/^=/, ''))) : '',
        totals && column.totalsRowFormula ? xmlText('totalsRowFormula', addFormulaPrefixes(column.totalsRowFormula.replace(/^=/, ''))) : '')
      })
      const id = ++tableId
      const name = tableName(table.name || `Table${id}`, taken)
      // Criteria kept from an import go back in; otherwise a plain AutoFilter over header and data.
      let autoFilter = table.options?.showAutoFilter === false ? '' : xml('autoFilter', { ref: rangeName(table.range) })
      const keptFilter = table.meta?.autoFilterXml && /<autoFilter[\s\S]*?<\/autoFilter>/.exec(table.meta.autoFilterXml)
      if (keptFilter && autoFilter) autoFilter = keptFilter[0].replace(/ xmlns="[^"]*"/, '')
      const style = table.meta?.excelStyle ?? 'TableStyleMedium2'
      const markup = xml('table', {
        xmlns: NS.main,
        id,
        name,
        displayName: name,
        ref,
        totalsRowCount: totals || undefined,
        totalsRowShown: totals ? undefined : 0,
      }, autoFilter, xml('tableColumns', { count: columns.length }, ...columns), xml('tableStyleInfo', {
        name: style,
        showFirstColumn: table.meta?.showFirstColumn ? 1 : 0,
        showLastColumn: table.meta?.showLastColumn ? 1 : 0,
        showRowStripes: table.meta?.showRowStripes === false ? 0 : 1,
        showColumnStripes: table.meta?.showColumnStripes ? 1 : 0,
      }))
      const path = ctx.pkg.freePath((n) => `xl/tables/table${n}.xml`)
      ctx.pkg.setText(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${markup}`)
      ;(ctx.tableParts ??= new Map()).set(table.id, { id, name, path, sheetId: sheet.id, range: { ...table.range }, columns: columnNames })
      await ctx.pkg.addOverride(path, CONTENT_TYPE.table)
      parts.push(`<tablePart r:id="${await ctx.pkg.addRel(sheet.path, REL.table, path)}"/>`)
      if (!table.meta?.excelStyle && table.options?.tableStyleId && table.options.tableStyleId !== 'table-default-0') {
        ctx.report.approximated(PART, `Table ${name} uses this app's style "${table.options.tableStyleId}"; exported with Excel's default table style`)
      }
    }
    if (!parts.length) continue
    const [el] = fragment(sheet.doc, xml('tableParts', { count: parts.length }, ...parts), { r: NS.r })
    insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
  }
}
