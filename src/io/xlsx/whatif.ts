import { columnName, parseCell, rangeName } from '../a1'
import { FINANCE_CALL } from '../../functions/finance/names'
import type { ExportContext, ImportContext } from './context'
import { REL } from './package'
import { parseArea } from './ranges'
import { attr, boolAttr, child, children, descendants, fragment, insertOrdered, numAttr, path, WORKSHEET_ORDER, xml } from './xml'

/**
 * What Excel and this app hold differently, handled one by one:
 *
 * - Data tables (SHEET_WHATIF_PLUGIN `tables`) <-> Excel's data-table formula
 *   (<f t="dataTable" ref r1 r2 dt2D dtr> on the first result cell, shown in Excel
 *   as {=TABLE(row_input,column_input)}), with the computed values cached.
 * - Scenarios (SHEET_WHATIF_PLUGIN `scenarios`) <-> the worksheet's <scenarios>.
 * - Watch Window (SHEET_AUDIT_PLUGIN `watches`) <-> the worksheet's <cellWatches>,
 *   which Excel itself uses for its Watch Window.
 * - Timelines, VBA (pivot tables: pivots.ts; sparklines: sparklines.ts; external links: links.ts; table slicers: slicers.ts):
 *   imported as their values or left out, each with a report line.
 * - =SQL(), =STOCKQUOTE(), =FXRATE(), =FXCONVERT() and =FUNDAMENTAL() formulas (this app only) export as their current values.
 */

const WHATIF_RESOURCE = 'SHEET_WHATIF_PLUGIN'
const AUDIT_RESOURCE = 'SHEET_AUDIT_PLUGIN'
const DATA_RESOURCE = 'SHEET_DATA_PLUGIN'

interface CellRef { sheetId: string; row: number; column: number }
interface WhatIfTable { id: string; range: { startRow: number; endRow: number; startColumn: number; endColumn: number }; rowInput?: CellRef; columnInput?: CellRef }
interface Scenario { id: string; name: string; cells: Array<{ row: number; column: number; value: number | string | boolean | null }>; comment: string; createdAt: number; modifiedAt: number }
interface WhatIfState { version: 1; tables: Record<string, WhatIfTable[]>; scenarios: Record<string, Scenario[]> }

function scenarioValue(raw: string | null): number | string | boolean | null {
  if (raw === null) return null
  if (raw !== '' && Number.isFinite(Number(raw))) return Number(raw)
  if (raw === 'TRUE' || raw === 'FALSE') return raw === 'TRUE'
  return raw
}

export async function importWhatIf(ctx: ImportContext): Promise<void> {
  const state: WhatIfState = { version: 1, tables: {}, scenarios: {} }
  const watches: CellRef[] = []
  let n = 0
  for (const sheet of ctx.sheets) {
    const root = sheet.doc?.documentElement
    if (!root) continue
    // Data tables.
    for (const f of descendants(child(root, 'sheetData'), 'f')) {
      if (attr(f, 't') !== 'dataTable') continue
      const interior = parseArea(attr(f, 'ref') ?? '')
      if (!interior || interior.startRow === 0 || interior.startColumn === 0) continue
      const cell = (name: string): CellRef | undefined => {
        const at = parseCell(attr(f, name) ?? '')
        return at ? { sheetId: sheet.id, row: at.row, column: at.column } : undefined
      }
      const table: WhatIfTable = {
        id: `dt-x${++n}`,
        range: { startRow: interior.startRow - 1, endRow: interior.endRow, startColumn: interior.startColumn - 1, endColumn: interior.endColumn },
      }
      if (boolAttr(f, 'dt2D')) {
        table.rowInput = cell('r1')
        table.columnInput = cell('r2')
      } else if (boolAttr(f, 'dtr')) table.rowInput = cell('r1')
      else table.columnInput = cell('r1')
      if (!table.rowInput && !table.columnInput) continue
      ;(state.tables[sheet.id] ??= []).push(table)
      ctx.report.info('What-if', 'Excel data tables were imported as live data tables')
    }
    // Scenarios.
    for (const el of children(child(root, 'scenarios'), 'scenario')) {
      const cells = children(el, 'inputCells').map((input) => {
        const at = parseCell(attr(input, 'r') ?? '')
        return at ? { row: at.row, column: at.column, value: scenarioValue(attr(input, 'val')) } : null
      }).filter((item) => item !== null)
      const now = Date.now()
      ;(state.scenarios[sheet.id] ??= []).push({ id: `sc-x${++n}`, name: attr(el, 'name') ?? `Scenario ${n}`, cells, comment: attr(el, 'comment') ?? '', createdAt: now, modifiedAt: now })
    }
    // Watch Window.
    for (const el of children(child(root, 'cellWatches'), 'cellWatch')) {
      const at = parseCell(attr(el, 'r') ?? '')
      if (at) watches.push({ sheetId: sheet.id, row: at.row, column: at.column })
    }
    // Pivot tables: pivots.ts (live pivots over worksheet ranges, values otherwise).
    // Table slicers are imported (slicers.ts), which also reports slicers on pivot tables.
    if (descendants(path(root, 'extLst'), 'timelineRefs').length) {
      ctx.report.dropped('Slicers', `Timelines on ${sheet.name} were left out (they filter pivot tables, which are imported as values)`)
    }
  }
  if (Object.keys(state.tables).length || Object.keys(state.scenarios).length) ctx.resources[WHATIF_RESOURCE] = state
  if (Object.keys(state.scenarios).length) ctx.report.info('What-if', 'Excel scenarios were imported into Scenario Manager')
  if (watches.length) {
    ctx.resources[AUDIT_RESOURCE] = { ...(ctx.resources[AUDIT_RESOURCE] as object ?? {}), watches }
    ctx.report.info('Watch Window', 'Watched cells were imported into the Watch Window')
  }
  // External links: links.ts.
  if (ctx.pkg.paths().some((p) => p.startsWith('xl/model/') || p.includes('connections.xml'))) {
    ctx.report.dropped('Data model', 'Power Pivot data model and query connections were left out; the cells keep their last values')
  }
}

function ensureCell(doc: Document, row: number, column: number): Element {
  const sheetData = child(doc.documentElement, 'sheetData')!
  const address = `${columnName(column)}${row + 1}`
  let rowEl = children(sheetData, 'row').find((el) => numAttr(el, 'r') === row + 1)
  if (!rowEl) {
    ;[rowEl] = fragment(doc, `<row r="${row + 1}"/>`)
    const next = children(sheetData, 'row').find((el) => (numAttr(el, 'r') ?? 0) > row + 1)
    if (next) sheetData.insertBefore(rowEl, next)
    else sheetData.appendChild(rowEl)
  }
  const existing = children(rowEl, 'c').find((el) => attr(el, 'r') === address)
  if (existing) return existing
  const [cell] = fragment(doc, `<c r="${address}"/>`)
  const next = children(rowEl, 'c').find((el) => {
    const at = parseCell(attr(el, 'r') ?? '')
    return at !== null && at.column > column
  })
  if (next) rowEl.insertBefore(cell, next)
  else rowEl.appendChild(cell)
  return cell
}

export function exportWhatIf(ctx: ExportContext): void {
  const state = ctx.resources[WHATIF_RESOURCE] as Partial<WhatIfState> | undefined
  const audit = ctx.resources[AUDIT_RESOURCE] as { watches?: CellRef[]; rules?: Record<string, boolean> } | undefined
  const sheetIndex = new Map(ctx.sheets.map((sheet) => [sheet.id, sheet]))
  for (const sheet of ctx.sheets) {
    // Data tables: Excel's TABLE() array over the interior, values cached.
    for (const table of state?.tables?.[sheet.id] ?? []) {
      const inputs = [table.rowInput, table.columnInput].filter((input): input is CellRef => !!input)
      if (inputs.some((input) => input.sheetId !== sheet.id)) {
        ctx.report.approximated('What-if', `A data table on ${sheet.name} whose input cell is on another sheet was exported as values (Excel needs the input on the same sheet)`)
        continue
      }
      const interior = { startRow: table.range.startRow + 1, endRow: table.range.endRow, startColumn: table.range.startColumn + 1, endColumn: table.range.endColumn }
      const cell = ensureCell(sheet.doc, interior.startRow, interior.startColumn)
      for (const old of children(cell, 'f')) cell.removeChild(old)
      const ref = (input: CellRef) => `${columnName(input.column)}${input.row + 1}`
      const two = table.rowInput && table.columnInput
      const attrs = two
        ? { t: 'dataTable', ref: rangeName(interior), dt2D: 1, dtr: 1, r1: ref(table.rowInput!), r2: ref(table.columnInput!) }
        : { t: 'dataTable', ref: rangeName(interior), dt2D: 0, dtr: table.rowInput ? 1 : 0, r1: ref((table.rowInput ?? table.columnInput)!) }
      const [f] = fragment(sheet.doc, xml('f', attrs))
      cell.insertBefore(f, cell.firstChild)
      ctx.report.info('What-if', 'Data tables were exported as Excel data tables ({=TABLE()})')
    }
    // Scenarios.
    const scenarios = state?.scenarios?.[sheet.id] ?? []
    if (scenarios.length) {
      const allCells = new Set<string>()
      const markup = scenarios.map((scenario) => {
        const cells = scenario.cells.slice(0, 32)
        if (scenario.cells.length > 32) ctx.report.approximated('What-if', `Scenario "${scenario.name}" changes more than Excel's 32 cells; only the first 32 were exported`)
        for (const cell of cells) allCells.add(`${columnName(cell.column)}${cell.row + 1}`)
        return xml('scenario', { name: scenario.name.slice(0, 255), count: cells.length, comment: scenario.comment || undefined },
          ...cells.map((cell) => xml('inputCells', { r: `${columnName(cell.column)}${cell.row + 1}`, val: cell.value === null ? '' : typeof cell.value === 'boolean' ? (cell.value ? 'TRUE' : 'FALSE') : String(cell.value) })))
      })
      const [el] = fragment(sheet.doc, xml('scenarios', { current: 0, show: 0, sqref: [...allCells].join(' ') }, ...markup))
      insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
    }
    // Watch Window.
    const watched = (audit?.watches ?? []).filter((watch) => watch.sheetId === sheet.id)
    if (watched.length) {
      const [el] = fragment(sheet.doc, xml('cellWatches', {}, ...watched.map((watch) => xml('cellWatch', { r: `${columnName(watch.column)}${watch.row + 1}` }))))
      insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
    }
  }
  if ((audit?.watches ?? []).some((watch) => !sheetIndex.has(watch.sheetId))) ctx.report.dropped('Watch Window', 'Watches on deleted sheets were left out')
  if (audit?.rules?.hardCoded) ctx.report.info('Formula auditing', 'The hard-coded-number model check is this app\'s own; Excel has no such rule, so it is not in the file')
  // Pivot tables: pivots.ts writes range pivots as Excel PivotTables and reports the rest.
  const data = ctx.resources[DATA_RESOURCE] as { tables?: unknown[] } | undefined
  if (data?.tables?.length) ctx.report.dropped('Data', 'Imported data tables (the DuckDB tables behind the Data panel) are not part of an Excel file; only values in cells are exported')
  const model = (data as { model?: { relationships?: unknown[]; measures?: unknown[]; calculatedColumns?: unknown[]; dateTables?: unknown[] } } | undefined)?.model
  if (model?.relationships?.length || model?.measures?.length || model?.calculatedColumns?.length) ctx.report.dropped('Data model', 'Relationships, measures and calculated columns are not written to Excel (no Power Pivot model); pivots that use them are exported as values')
  // Excel keeps its data model in a binary item.data part (Power Pivot / VertiPaq), which is out of reach.
  if (model?.measures?.length || model?.dateTables?.length) ctx.report.dropped('Data model measures', 'Data model measures are not saved in .xlsx (nor date-table marks); =MEASURE() and =CUBEVALUE() cells keep their last values')
}

/** True when a formula refers to another workbook: [1]Sheet!A1, '[Book.xlsx]Sheet'!A1, 'C:\path\[Book.xlsx]Sheet'!A1. */
export function hasExternalReference(formula: string): boolean {
  // Quoted text cannot hold a reference; structured references (Table[Column]) have no "!" after the bracket.
  const unquoted = formula.replace(/"(?:[^"]|"")*"/g, '""')
  return /(^|[^A-Za-z0-9_.\]])\[[^\]]+\][^!'"(),]*!/.test(unquoted) || /'[^']*\[[^\]]+\][^']*'!/.test(unquoted)
}

/**
 * Formulas Excel could not take as they are, written as their current values instead:
 * =SQL(), =STOCKQUOTE(), RISK.* distributions and the finance functions of src/functions/finance
 * (BS.PRICE, DAYCOUNT, XIRR.ROBUST…), all this app's own. References to other workbooks are
 * rewritten to Excel's numbered form by `links` (links.ts), which then writes the link parts;
 * without it they are written as values (a formula pointing at a missing link makes Excel
 * repair the file).
 */
export function formulaFilter(report: ExportContext['report'], links?: { formula(text: string): string }): (formula: string) => string | null {
  return (formula) => {
    if (/(^|[^A-Za-z0-9_.])SQL\s*\(/i.test(formula)) {
      report.approximated('Formulas', '=SQL() formulas were exported as their current values (Excel has no SQL function)')
      return null
    }
    if (/(^|[^A-Za-z0-9_.])FX(RATE|CONVERT)\s*\(/i.test(formula)) {
      report.approximated('Formulas', '=FXRATE() and =FXCONVERT() formulas were exported as their current values (Excel has no such functions; it uses the Currencies data type)')
      return null
    }
    if (/(^|[^A-Za-z0-9_.])FUNDAMENTAL\s*\(/i.test(formula)) {
      report.approximated('Formulas', '=FUNDAMENTAL() formulas were exported as their current values (Excel has no FUNDAMENTAL function)')
      return null
    }
    if (/(^|[^A-Za-z0-9_.])STOCKQUOTE\s*\(/i.test(formula)) {
      report.approximated('Formulas', '=STOCKQUOTE() formulas were exported as their current values (Excel has no STOCKQUOTE function; it uses the Stocks data type)')
      return null
    }
    if (/(^|[^A-Za-z0-9_.])RISK\.(NORMAL|LOGNORMAL|TRIANGULAR|UNIFORM|PERT|DISCRETE)\s*\(/i.test(formula)) {
      report.approximated('Formulas', 'Formulas with RISK.* distribution functions show their mean values in Excel (Excel has no such functions); the formulas are kept in the file for this app and come back when it is opened here')
      return null
    }
    if (FINANCE_CALL.test(formula.replace(/"(?:[^"]|"")*"/g, '""'))) {
      report.approximated('Formulas', 'Formulas with this app\'s finance functions (BS.PRICE, DAYCOUNT, CAGR, XIRR.ROBUST, SCENARIO.VALUE and others Excel lacks) were exported as their current values')
      return null
    }
    if (hasExternalReference(formula)) {
      if (links) return links.formula(formula)
      report.approximated('External links', 'Formulas that refer to other workbooks were exported as their last values (the links are not exported)')
      return null
    }
    return formula
  }
}

