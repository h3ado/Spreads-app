/**
 * PivotTables: the app's pivots over sheet ranges as Excel pivot tables, and Excel pivot
 * tables over worksheet ranges as live app pivots.
 *
 * Export writes, per pivot, a cache definition (`xl/pivotCache/pivotCacheDefinitionN.xml`:
 * worksheet source, one cacheField per source column with its items, calculated fields as
 * `<cacheField formula="…" databaseField="0">`, calculated items as `<calculatedItems>`),
 * an empty records part, and the table definition on the output sheet (fields on rows and
 * columns, data fields with their summary function, hidden items for list filters). The
 * cache is marked refreshOnLoad, so Excel rebuilds its records and layout from the source
 * cells when the file opens; the cells keep the app's last values until then.
 *
 * Import reads the same parts back into `SHEET_DATA_PLUGIN` pivots (anchor and footprint
 * from the location, so the next refresh replaces Excel's cells). Pivots over external,
 * OLAP or data-model sources stay values, with a report line.
 *
 * Not carried either way: date/number grouping (exported ungrouped), Top N, sorting by a
 * value, number formats of data fields, filters other than item lists, "rank" shown-as.
 */
import { DATA_RESOURCE, decodeState, emptyState } from '../../data/db/persist'
import { headerNames } from '../../data/db/range-table'
import type { CellScalar, Filter } from '../../data/model'
import { parseCalc } from '../../data/pivot/calc'
import {
  type Aggregate, type AxisField, type CalculatedField, type CalculatedItem, DEFAULT_OPTIONS, migratePivot, type PivotDef, type ShowAs, type ValueField,
  valueLabel,
} from '../../data/pivot/model'
import { columnName, parseRange } from '../a1'
import type { ExportContext, ExportSheet, ImportContext } from './context'
import { REL } from './package'
import { attr, child, children, fragment, insertOrdered, NS, path, WORKBOOK_ORDER, xml } from './xml'

const PART = 'Pivot tables'

export const PIVOT_REL = {
  cacheDefinition: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition',
  cacheRecords: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords',
  table: REL.pivotTable,
} as const

export const PIVOT_CONTENT_TYPE = {
  cacheDefinition: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
  cacheRecords: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml',
  table: 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml',
} as const

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

/** Excel's summary function names (`dataField/@subtotal`), by app aggregate. */
const SUBTOTAL: Partial<Record<Aggregate, string>> = {
  sum: 'sum', count: 'count', average: 'average', min: 'min', max: 'max', product: 'product', stdDev: 'stdDev', variance: 'var',
}
const AGGREGATE_OF: Record<string, Aggregate> = {
  sum: 'sum', count: 'count', countNums: 'count', average: 'average', min: 'min', max: 'max', product: 'product', stdDev: 'stdDev', stdDevp: 'stdDev', var: 'variance', varp: 'variance',
}
/** `dataField/@showDataAs`, by app "show values as". */
const SHOW_DATA_AS: Partial<Record<ShowAs, string>> = {
  pctGrand: 'percentOfTotal', pctRow: 'percentOfRow', pctColumn: 'percentOfCol', running: 'runTotal', difference: 'difference',
}
const SHOW_AS_OF: Record<string, ShowAs> = {
  percentOfTotal: 'pctGrand', percentOfRow: 'pctRow', percentOfCol: 'pctColumn', runTotal: 'running', difference: 'difference',
}
/** `baseItem` meaning "(previous)" in a difference-from calculation. */
const PREVIOUS_ITEM = 1048828

type Item = string | number | boolean | null

const keyOf = (value: Item) => (value === null ? 'm:' : typeof value === 'number' ? `n:${value}` : `s:${String(value).toLowerCase()}`)

/** The values of a range in a sheet snapshot, header row first. */
function readCells(sheet: ExportSheet['data'], range: { startRow: number; endRow: number; startColumn: number; endColumn: number }): Item[][] {
  const rows: Item[][] = []
  for (let r = range.startRow; r <= range.endRow; r++) {
    const line: Item[] = []
    for (let c = range.startColumn; c <= range.endColumn; c++) {
      const cell = sheet.cellData?.[r]?.[c]
      const v = cell?.v
      line.push(v === undefined || v === null || v === '' ? null : cell?.t === 3 ? Boolean(v) : typeof v === 'number' ? v : String(v))
    }
    rows.push(line)
  }
  return rows
}

/** `<sharedItems>` for a field: every distinct value (axis fields), or just the type flags. */
function sharedItemsXml(values: readonly Item[], withItems: boolean): { markup: string; index: Map<string, number> } {
  const index = new Map<string, number>()
  const items: Item[] = []
  for (const value of values) {
    const normal = typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : value
    const key = keyOf(normal)
    if (index.has(key)) continue
    index.set(key, items.length)
    items.push(normal)
  }
  const numbers = items.filter((item): item is number => typeof item === 'number')
  const strings = items.filter((item) => typeof item === 'string') as string[]
  const blank = items.includes(null)
  const flags: Record<string, string | number | undefined> = {}
  if (numbers.length) {
    if (!strings.length) {
      if (!blank) flags.containsSemiMixedTypes = 0
      flags.containsString = 0
    } else flags.containsMixedTypes = 1
    flags.containsNumber = 1
    if (numbers.every(Number.isInteger)) flags.containsInteger = 1
    flags.minValue = Math.min(...numbers)
    flags.maxValue = Math.max(...numbers)
  } else if (!strings.length && blank) {
    flags.containsNonDate = 0
    flags.containsString = 0
  }
  if (blank) flags.containsBlank = 1
  if (strings.some((s) => s.length > 255)) flags.longText = 1
  if (!withItems) return { markup: xml('sharedItems', flags), index }
  const children = items.map((item) => (item === null ? '<m/>' : typeof item === 'number' ? xml('n', { v: item }) : xml('s', { v: item })))
  return { markup: xml('sharedItems', { ...flags, count: children.length }, ...children), index }
}

/** A formula as Excel stores it in the file: no leading `=`. */
const fileFormula = (formula: string) => formula.trim().replace(/^=\s*/, '')

export async function exportPivots(ctx: ExportContext): Promise<void> {
  const raw = ctx.resources[DATA_RESOURCE]
  if (!raw) return
  const state = decodeState(JSON.stringify(raw))
  if (!state.pivots.length) return
  const cacheEntries: string[] = []
  let cacheId = 0
  for (const def of state.pivots) {
    const outSheet = ctx.sheets.find((sheet) => sheet.id === def.anchor.sheetId)
    if (!outSheet) continue
    if (def.source.kind !== 'range' || def.source.deleted) {
      ctx.report.approximated(PART, `${def.name} reads a data table, which Excel cannot reach; it was exported as its values`)
      continue
    }
    const sourceSheetId = def.source.sheetId
    const sourceSheet = ctx.sheets.find((sheet) => sheet.id === sourceSheetId) as ExportSheet | undefined
    if (!sourceSheet) {
      ctx.report.approximated(PART, `${def.name} reads a sheet that is not in the file; it was exported as its values`)
      continue
    }
    if (def.values.some((value) => value.measure)) {
      ctx.report.approximated(PART, `${def.name} uses data-model measures, which Excel pivot tables over cells cannot hold; it was exported as its values`)
      continue
    }
    const { range } = def.source
    const cells = readCells(sourceSheet.data, range)
    const names = headerNames(cells[0] ?? [])
    const body = cells.slice(1)
    const fieldIndex = new Map(names.map((name, i) => [name, i]))
    const calculatedFields = def.calculatedFields ?? []
    const calcIndex = new Map(calculatedFields.map((field, i) => [field.name, names.length + i]))
    const notes = new Set<string>()

    const axisRole = new Map<string, 'axisRow' | 'axisCol' | 'axisPage'>()
    def.rows.forEach((field) => fieldIndex.has(field.column) && axisRole.set(field.column, 'axisRow'))
    def.columns.forEach((field) => fieldIndex.has(field.column) && axisRole.set(field.column, 'axisCol'))
    const pageFilters: Filter[] = []
    for (const filter of def.filters) {
      if (!fieldIndex.has(filter.column)) continue
      if (filter.op !== 'in' && filter.op !== 'notIn') {
        notes.add(`a "${filter.op}" filter on ${filter.column}`)
        continue
      }
      if (filter.op === 'notIn' && filter.values.length === 0) continue
      if (!axisRole.has(filter.column)) {
        if (def.anchor.row < 2) {
          notes.add(`the filter on ${filter.column} (no room above the pivot for a report filter)`)
          continue
        }
        axisRole.set(filter.column, 'axisPage')
        pageFilters.push(filter)
      }
    }
    for (const field of [...def.rows, ...def.columns]) {
      if (field.group) notes.add(`the grouping of ${field.column}`)
      if (field.top) notes.add(`the Top ${field.top.count} filter on ${field.column}`)
      if (field.sortBy) notes.add(`sorting ${field.column} by a value`)
    }

    // ---- cache definition
    const calcItems = (def.calculatedItems ?? []).filter((item) => axisRole.get(item.field) === 'axisRow' || axisRole.get(item.field) === 'axisCol')
    const sharedIndex: Array<Map<string, number>> = []
    const cacheFields = names.map((name, c) => {
      const values: Item[] = body.map((row) => row[c] ?? null)
      for (const item of calcItems) if (item.field === name) values.push(item.name)
      const shared = sharedItemsXml(values, axisRole.has(name))
      sharedIndex[c] = shared.index
      return xml('cacheField', { name, numFmtId: 0 }, shared.markup)
    })
    for (const field of calculatedFields) cacheFields.push(xml('cacheField', { name: field.name, numFmtId: 0, formula: fileFormula(field.formula), databaseField: 0 }))
    const calcItemsXml = calcItems.length
      ? xml('calculatedItems', { count: calcItems.length }, ...calcItems.map((item) => {
        const field = fieldIndex.get(item.field)!
        const x = sharedIndex[field].get(keyOf(item.name))!
        return xml('calculatedItem', { formula: fileFormula(item.formula) },
          xml('pivotArea', { cacheIndex: 1, outline: 0, fieldPosition: 0 },
            xml('references', { count: 1 }, xml('reference', { field, count: 1 }, xml('x', { v: x })))))
      }))
      : ''
    const sheetRef = `${columnName(range.startColumn)}${range.startRow + 1}:${columnName(range.endColumn)}${range.endRow + 1}`
    const id = ++cacheId
    const definitionPath = ctx.pkg.freePath((n) => `xl/pivotCache/pivotCacheDefinition${n}.xml`)
    const recordsPath = definitionPath.replace('pivotCacheDefinition', 'pivotCacheRecords')
    ctx.pkg.setText(recordsPath, `${HEAD}${xml('pivotCacheRecords', { xmlns: NS.main, 'xmlns:r': NS.r, count: 0 })}`)
    await ctx.pkg.addOverride(recordsPath, PIVOT_CONTENT_TYPE.cacheRecords)
    const recordsRel = await ctx.pkg.addRel(definitionPath, PIVOT_REL.cacheRecords, recordsPath)
    ctx.pkg.setText(definitionPath, `${HEAD}${xml('pivotCacheDefinition', {
      xmlns: NS.main,
      'xmlns:r': NS.r,
      'r:id': recordsRel,
      refreshOnLoad: 1,
      createdVersion: 6,
      refreshedVersion: 6,
      minRefreshableVersion: 3,
      recordCount: 0,
    },
    xml('cacheSource', { type: 'worksheet' }, xml('worksheetSource', { ref: sheetRef, sheet: sourceSheet.name })),
    xml('cacheFields', { count: cacheFields.length }, ...cacheFields),
    calcItemsXml)}`)
    await ctx.pkg.addOverride(definitionPath, PIVOT_CONTENT_TYPE.cacheDefinition)
    const workbookRel = await ctx.pkg.addRel(ctx.workbookPath, PIVOT_REL.cacheDefinition, definitionPath)
    cacheEntries.push(xml('pivotCache', { cacheId: id, 'r:id': workbookRel }))

    // ---- table definition
    const tabular = def.options.layout === 'tabular'
    const hidden = (name: string): Set<number> => {
      const out = new Set<number>()
      const index = sharedIndex[fieldIndex.get(name)!]
      for (const filter of def.filters) {
        if (filter.column !== name || (filter.op !== 'in' && filter.op !== 'notIn')) continue
        const listed = new Set(filter.values.map((value) => keyOf(typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : (value as Item))))
        for (const [key, x] of index) if (filter.op === 'in' ? !listed.has(key) : listed.has(key)) out.add(x)
      }
      return out
    }
    const axisFields = new Map<string, AxisField>([...def.rows, ...def.columns].map((field) => [field.column, field]))
    const dataFieldNames = new Set(def.values.filter((value) => !value.calculated).map((value) => value.column))
    const pivotFields = [...names.map((name) => {
      const role = axisRole.get(name)
      const isData = dataFieldNames.has(name)
      if (!role) return xml('pivotField', { dataField: isData ? 1 : undefined, showAll: 0, compact: tabular ? 0 : undefined, outline: tabular ? 0 : undefined })
      const axis = axisFields.get(name)
      const subtotal = role === 'axisPage' || axis?.subtotal !== false
      const hide = hidden(name)
      const calcNames = new Set(calcItems.filter((item) => item.field === name).map((item) => keyOf(item.name)))
      const items = [...sharedIndex[fieldIndex.get(name)!]].map(([key, x]) => xml('item', { h: hide.has(x) ? 1 : undefined, f: calcNames.has(key) ? 1 : undefined, x }))
      if (subtotal) items.push(xml('item', { t: 'default' }))
      return xml('pivotField', {
        axis: role,
        dataField: isData ? 1 : undefined,
        compact: tabular ? 0 : undefined,
        outline: tabular ? 0 : undefined,
        showAll: 0,
        sortType: axis?.descending ? 'descending' : undefined,
        defaultSubtotal: subtotal ? undefined : 0,
      }, xml('items', { count: items.length }, ...items))
    }), ...calculatedFields.map(() => xml('pivotField', { dataField: 1, dragToRow: 0, dragToCol: 0, dragToPage: 0, showAll: 0, defaultSubtotal: 0 }))]

    const values = def.values.filter((value) => (value.calculated ? calcIndex.has(value.column) : fieldIndex.has(value.column)))
    const dataFields = values.map((value) => {
      const fld = value.calculated ? calcIndex.get(value.column)! : fieldIndex.get(value.column)!
      let subtotal = value.calculated ? 'sum' : SUBTOTAL[value.aggregate]
      if (!subtotal) {
        notes.add(`"${valueLabel(value)}" (${value.aggregate === 'countDistinct' ? 'Count distinct' : 'Median'} is not an Excel summary function; written as ${value.aggregate === 'countDistinct' ? 'Count' : 'Average'})`)
        subtotal = value.aggregate === 'countDistinct' ? 'count' : 'average'
      }
      const showAs = value.showAs && value.showAs !== 'none' ? SHOW_DATA_AS[value.showAs] : undefined
      if (value.showAs === 'rank') notes.add(`"${valueLabel(value)}" shown as a rank`)
      if (value.format) notes.add(`the number format of "${valueLabel(value)}"`)
      const base = def.rows[0] ? fieldIndex.get(def.rows[0].column) ?? 0 : def.columns[0] ? fieldIndex.get(def.columns[0].column) ?? 0 : 0
      return xml('dataField', {
        name: valueLabel(value),
        fld,
        subtotal: subtotal === 'sum' ? undefined : subtotal,
        showDataAs: showAs,
        baseField: base,
        baseItem: showAs === 'difference' ? PREVIOUS_ITEM : 0,
      })
    })
    const rowFields = def.rows.filter((field) => fieldIndex.has(field.column)).map((field) => xml('field', { x: fieldIndex.get(field.column)! }))
    const colFields = def.columns.filter((field) => fieldIndex.has(field.column)).map((field) => xml('field', { x: fieldIndex.get(field.column)! }))
    if (dataFields.length > 1) colFields.push(xml('field', { x: -2 }))
    const pageFields = pageFilters.map((filter) => xml('pageField', { fld: fieldIndex.get(filter.column)!, hier: -1 }))

    const top = def.anchor.row
    const left = def.anchor.column
    const height = Math.max(1, def.footprint?.rows ?? 1)
    const width = Math.max(1, def.footprint?.columns ?? 1)
    const location = `${columnName(left)}${top + 1}:${columnName(left + width - 1)}${top + height}`
    const tableXml = xml('pivotTableDefinition', {
      xmlns: NS.main,
      name: def.name,
      cacheId: id,
      applyNumberFormats: 0,
      applyBorderFormats: 0,
      applyFontFormats: 0,
      applyPatternFormats: 0,
      applyAlignmentFormats: 0,
      applyWidthHeightFormats: 1,
      dataCaption: 'Values',
      updatedVersion: 6,
      minRefreshableVersion: 3,
      useAutoFormatting: 1,
      rowGrandTotals: def.options.totalRow ? undefined : 0,
      colGrandTotals: def.options.totalColumn ? undefined : 0,
      itemPrintTitles: 1,
      createdVersion: 6,
      indent: 0,
      compact: tabular ? 0 : undefined,
      compactData: tabular ? 0 : undefined,
      outline: 1,
      outlineData: 1,
      multipleFieldFilters: 0,
    },
    xml('location', { ref: location, firstHeaderRow: 1, firstDataRow: colFields.length ? 2 : 1, firstDataCol: tabular ? Math.max(1, rowFields.length) : 1, rowPageCount: pageFields.length ? pageFields.length : undefined, colPageCount: pageFields.length ? 1 : undefined }),
    xml('pivotFields', { count: pivotFields.length }, ...pivotFields),
    rowFields.length ? xml('rowFields', { count: rowFields.length }, ...rowFields) : '',
    colFields.length ? xml('colFields', { count: colFields.length }, ...colFields) : '',
    pageFields.length ? xml('pageFields', { count: pageFields.length }, ...pageFields) : '',
    dataFields.length ? xml('dataFields', { count: dataFields.length }, ...dataFields) : '',
    xml('pivotTableStyleInfo', { name: 'PivotStyleLight16', showRowHeaders: 1, showColHeaders: 1, showRowStripes: 0, showColStripes: 0, showLastColumn: 1 }))
    const tablePath = ctx.pkg.freePath((n) => `xl/pivotTables/pivotTable${n}.xml`)
    ctx.pkg.setText(tablePath, `${HEAD}${tableXml}`)
    await ctx.pkg.addOverride(tablePath, PIVOT_CONTENT_TYPE.table)
    await ctx.pkg.addRel(tablePath, PIVOT_REL.cacheDefinition, definitionPath)
    await ctx.pkg.addRel(outSheet.path, PIVOT_REL.table, tablePath)
    const extras = [
      calculatedFields.length ? `${calculatedFields.length} calculated field(s)` : '',
      calcItems.length ? `${calcItems.length} calculated item(s)` : '',
    ].filter(Boolean).join(' and ')
    ctx.report.info(PART, `${def.name} was exported as an Excel PivotTable over ${sourceSheet.name}!${sheetRef}${extras ? ` with ${extras}` : ''}; Excel refreshes it when the file opens`)
    if (notes.size) ctx.report.approximated(PART, `${def.name}: Excel does not receive ${[...notes].join(', ')}`)
  }
  if (!cacheEntries.length) return
  const [el] = fragment(ctx.workbookDoc, xml('pivotCaches', {}, ...cacheEntries), { r: NS.r })
  insertOrdered(ctx.workbookDoc.documentElement, el, WORKBOOK_ORDER)
}

// ------------------------------------------------------------------ import

/** A shared item's value from the cache: text, number, boolean, or null for "missing". */
function itemValue(el: Element): Item {
  const v = attr(el, 'v')
  switch (el.localName) {
    case 'n':
      return v === null ? null : Number(v)
    case 'b':
      return v === '1' || v === 'true'
    case 'm':
      return null
    case 'd':
    case 's':
    case 'e':
    default:
      return v
  }
}

interface CacheField {
  name: string
  formula: string | null
  items: Item[]
}

const DEFAULT_SUBTOTAL_PREFIX: Record<string, string> = { sum: 'Sum', count: 'Count', average: 'Average', min: 'Min', max: 'Max', product: 'Product', stdDev: 'Std dev', variance: 'Variance' }

export async function importPivots(ctx: ImportContext): Promise<void> {
  const pivots: PivotDef[] = []
  let n = 0
  for (const sheet of ctx.sheets) {
    for (const rel of await ctx.pkg.relsOfType(sheet.path, PIVOT_REL.table)) {
      const doc = await ctx.pkg.xml(rel.target)
      const root = doc?.documentElement
      if (!root) continue
      const name = attr(root, 'name') ?? `PivotTable${n + 1}`
      const fail = (why: string) => ctx.report.approximated(PART, `${name} on ${sheet.name} was imported as its values (${why})`)
      const cacheRel = (await ctx.pkg.relsOfType(rel.target, PIVOT_REL.cacheDefinition))[0]
      const cache = cacheRel ? (await ctx.pkg.xml(cacheRel.target))?.documentElement : null
      const source = path(cache, 'cacheSource', 'worksheetSource')
      if (!cache || attr(path(cache, 'cacheSource'), 'type') !== 'worksheet' || !source) {
        fail('its data comes from outside the workbook or from the data model')
        continue
      }
      const sourceSheet = ctx.sheets.find((candidate) => candidate.name === (attr(source, 'sheet') ?? sheet.name))
      const range = parseRange((attr(source, 'ref') ?? '').replace(/\$/g, ''))
      if (!sourceSheet || !range || attr(source, 'name')) {
        fail('its source is a named range or table, or a sheet that is not in the file')
        continue
      }
      const location = parseRange((attr(child(root, 'location'), 'ref') ?? '').replace(/\$/g, ''))
      if (!location) {
        fail('it has no location')
        continue
      }
      const fields: CacheField[] = children(child(cache, 'cacheFields'), 'cacheField').map((el) => ({
        name: attr(el, 'name') ?? '',
        formula: attr(el, 'databaseField') === '0' || attr(el, 'formula') ? attr(el, 'formula') : null,
        items: children(child(el, 'sharedItems')).map(itemValue),
      }))
      const pivotFields = children(child(root, 'pivotFields'), 'pivotField')
      const fieldName = (x: number) => fields[x]?.name
      const dropped: string[] = []

      // Calculated fields (checked against this app's formula language).
      const sourceNames = fields.filter((field) => !field.formula).map((field) => field.name)
      const calculatedFields: CalculatedField[] = []
      for (const field of fields) {
        if (!field.formula) continue
        try {
          parseCalc(field.formula, (ref) => ref)
          calculatedFields.push({ name: field.name, formula: `=${field.formula}` })
        } catch (error) {
          dropped.push(`calculated field ${field.name} (${error instanceof Error ? error.message : String(error)})`)
        }
      }
      const isCalculated = (name: string) => calculatedFields.some((field) => field.name === name)

      const axis = (list: string): AxisField[] => children(child(root, list), 'field')
        .map((el) => Number(attr(el, 'x')))
        .filter((x) => x >= 0 && fieldName(x) !== undefined && !fields[x].formula)
        .map((x) => {
          const pf = pivotFields[x]
          const out: AxisField = { column: fieldName(x)! }
          if (attr(pf, 'defaultSubtotal') !== '0') out.subtotal = true
          if (attr(pf, 'sortType') === 'descending') out.descending = true
          return out
        })
      const rows = axis('rowFields')
      const columns = axis('colFields')

      // Hidden items are list filters; a report filter with one item chosen keeps that item.
      const filters: Filter[] = []
      pivotFields.forEach((pf, x) => {
        const field = fields[x]
        if (!field || field.formula) return
        const hiddenItems = children(child(pf, 'items'), 'item')
          .filter((item) => attr(item, 'h') === '1' && attr(item, 'x') !== null)
          .map((item) => field.items[Number(attr(item, 'x'))])
          .filter((value) => value !== undefined)
        if (hiddenItems.length) filters.push({ column: field.name, op: 'notIn', values: hiddenItems as CellScalar[] })
      })
      for (const page of children(child(root, 'pageFields'), 'pageField')) {
        const field = fields[Number(attr(page, 'fld'))]
        const item = attr(page, 'item')
        if (!field || field.formula) continue
        if (item !== null && field.items[Number(item)] !== undefined) filters.push({ column: field.name, op: 'in', values: [field.items[Number(item)] as CellScalar] })
        else if (!filters.some((filter) => filter.column === field.name)) filters.push({ column: field.name, op: 'notIn', values: [] })
      }

      const values: ValueField[] = children(child(root, 'dataFields'), 'dataField').flatMap((el) => {
        const x = Number(attr(el, 'fld'))
        const column = fieldName(x)
        if (column === undefined) return []
        if (fields[x].formula && !isCalculated(column)) return []
        const aggregate = AGGREGATE_OF[attr(el, 'subtotal') ?? 'sum'] ?? 'sum'
        const out: ValueField = { column, aggregate, showAs: SHOW_AS_OF[attr(el, 'showDataAs') ?? ''] ?? 'none' }
        if (fields[x].formula) {
          out.aggregate = 'sum'
          out.calculated = true
        }
        const label = attr(el, 'name')
        const standard = `${DEFAULT_SUBTOTAL_PREFIX[out.aggregate] ?? 'Sum'} of ${column}`
        if (label && label !== standard && label !== valueLabel(out)) out.label = label
        if (attr(el, 'showDataAs') && !SHOW_AS_OF[attr(el, 'showDataAs')!]) dropped.push(`"${label ?? column}" shown as ${attr(el, 'showDataAs')}`)
        return [out]
      })

      // Calculated items: the item a <calculatedItem> defines is named by its pivotArea reference.
      const calculatedItems: CalculatedItem[] = []
      for (const el of children(child(cache, 'calculatedItems'), 'calculatedItem')) {
        const reference = path(el, 'pivotArea', 'references', 'reference')
        const field = fields[Number(attr(reference, 'field'))]
        const x = Number(attr(child(reference, 'x'), 'v'))
        const itemName = field?.items[x]
        const formula = attr(el, 'formula')
        if (!field || itemName === undefined || itemName === null || !formula) continue
        try {
          parseCalc(formula, (ref) => ref)
          calculatedItems.push({ field: field.name, name: String(itemName), formula: `=${formula}` })
        } catch (error) {
          dropped.push(`calculated item ${String(itemName)} (${error instanceof Error ? error.message : String(error)})`)
        }
      }
      // Excel lists calculated items among the field's items; the app computes them, so they are not filters.
      for (const filter of filters) {
        if (filter.op !== 'notIn') continue
        filter.values = filter.values.filter((value) => !calculatedItems.some((item) => item.field === filter.column && String(value).toLowerCase() === item.name.toLowerCase()))
      }

      const tabular = pivotFields.some((pf) => attr(pf, 'axis') && (attr(pf, 'outline') === '0' || attr(pf, 'compact') === '0'))
      const def = migratePivot({
        id: `pivot-x${++n}`,
        name,
        source: { kind: 'range', sheetId: sourceSheet.id, range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn } },
        rows,
        columns,
        values,
        filters: filters.filter((filter) => sourceNames.includes(filter.column)),
        options: {
          ...DEFAULT_OPTIONS,
          layout: tabular ? 'tabular' : 'compact',
          totalRow: attr(root, 'rowGrandTotals') !== '0',
          totalColumn: attr(root, 'colGrandTotals') !== '0',
        },
        anchor: { sheetId: sheet.id, row: location.startRow, column: location.startColumn },
        footprint: { rows: location.endRow - location.startRow + 1, columns: location.endColumn - location.startColumn + 1 },
        calculatedFields,
        calculatedItems,
      })
      if (!def) {
        fail('its definition could not be read')
        continue
      }
      pivots.push(def)
      const extras = [calculatedFields.length ? `${calculatedFields.length} calculated field(s)` : '', calculatedItems.length ? `${calculatedItems.length} calculated item(s)` : ''].filter(Boolean).join(' and ')
      ctx.report.info(PART, `${name} on ${sheet.name} was imported as a live pivot table${extras ? ` with ${extras}` : ''}; the cells keep Excel's values until it is refreshed`)
      if (dropped.length) ctx.report.dropped(PART, `${name}: left out ${dropped.join(', ')}`)
    }
  }
  if (!pivots.length) return
  const existing = ctx.resources[DATA_RESOURCE] ? decodeState(JSON.stringify(ctx.resources[DATA_RESOURCE])) : emptyState()
  ctx.resources[DATA_RESOURCE] = { ...existing, pivots: [...existing.pivots, ...pivots] }
}
