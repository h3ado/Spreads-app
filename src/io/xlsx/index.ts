import type { IWorkbookData, IWorksheetData } from '@univerjs/presets'
import ExcelJS from 'exceljs'
import { exportSheetCells, importSheetCells, sheetViewOut, tabColorOut, type XlsxSheetSpills } from './cells'
import { type ChartExMode, type ExportContext, type ExportSheet, type ImportContext, type ImportSheet, readResources } from './context'
import { exportConditionalFormatting, importConditionalFormatting } from './conditional-formatting'
import { exportDataValidation, importDataValidation } from './validation'
import { exportComments, importComments } from './comments'
import { exportHyperlinks, importHyperlinks } from './hyperlinks'
import { exportTables, importTables, prepareTables } from './tables'
import { exportFilters, importFilters } from './filters'
import { chartAnchor } from './charts-export'
import { importChart } from './charts-import'
import { exportDrawings, importDrawings, setChartExporter, setChartImporter, setObjectExporter, setShapeImporter, setSlicerExporter, setSlicerImporter } from './drawings'
import { exportSlicers, importSlicerFrame, importSlicers, slicerAnchor } from './slicers'
import { importShape, objectAnchor } from './shapes'
import { exportControls, importControls } from './controls'
import { exportSheetFormat, importSheetFormat } from './layout'
import { exportOutline, importOutline } from './outline'
import { applyCellProtection, type CellProtection, exportProtection, importProtection } from './protection'
import { exportPrint, importPrint } from './print'
import { exportView, importView, readDefaultFont } from './view'
import { exportWhatIf, formulaFilter, importWhatIf } from './whatif'
import { exportSparklines, importSparklines } from './sparklines'
import { exportDynamicArrays } from './dynamic-arrays'
import { exportDefinedNames, importDefinedNames, writeDefinedNames } from './names'
import { exportSolver, importSolver } from './solver'
import { packageForExcelJS } from './exceljs-input'
import { REL, workbookPartOf, XlsxPackage } from './package'
import { FileReport } from './report'
import { StyleTable } from './styles'
import { exportTheme, readTheme } from './theme'
import { exportCellStyles, importCellStyles } from './cell-styles'
import { exportCustomViews, importCustomViews } from './custom-views'
import { exportScripts, importScripts } from './scripts'
import { exportConnections, importConnections } from './connections'
import { exportQueries, importQueries } from './queries'
import { exportRisk, importRisk, isRiskFormula } from './risk'
import { exportExternalLinks, importExternalLinks, LinkExport } from './links'
import { exportChecks, importChecks } from './checks'
import { exportNotebooks, importNotebooks } from './notebook'
import { exportPivots, importPivots } from './pivots'
import { exportAppData, importAppData } from './app-data'
import { exportLiveScenarios, importLiveScenarios } from './scenarios'
import { exportLinkedData, importLinkedData, linkedFormulaOut } from './linked'
import { attr, attrNS, children, descendants, ensureDom, NS, path } from './xml'

/**
 * Excel (.xlsx) import and export.
 *
 * ExcelJS reads and writes cells, styles and sheet layout. Everything else is read
 * from, and written into, the package's XML parts directly by one module per part
 * (see README.md next to this file), because ExcelJS either cannot express those
 * parts or loses detail in them.
 */

export { addFormulaPrefixes, needsArrayEvaluation, stripFormulaPrefixes } from './formulas'
export type { XlsxSheetSpills } from './cells'
export { FileReport, formatReportItem, type ReportItem, type ReportSeverity } from './report'

export interface XlsxImportOptions {
  /** Receives a line for everything the import dropped or approximated. */
  report?: FileReport
}

export interface XlsxExportOptions {
  /**
   * Returns the formula shown in a cell. Needed for cells that share a formula
   * with a neighbour and therefore store only a formula id.
   */
  resolveFormula?: (sheetId: string, row: number, column: number) => string | null | undefined
  /**
   * Where dynamic-array formulas spill, keyed by sheet id. A saved workbook does not
   * hold this (only the live formula engine does; see src/functions/spills.ts), and
   * without it Excel shows a spilling formula such as =FILTER(...) in one cell only.
   */
  spills?: Record<string, XlsxSheetSpills>
  /** Receives a line for everything Excel cannot receive. */
  report?: FileReport
  /** The sheet active in the app; Excel opens on it. */
  activeSheetId?: string
  /** How Office 2016 chart types are written (diagnostics and tests force one way). */
  chartEx?: ChartExMode
  /** Write a macro-enabled workbook (.xlsm), with the imported VBA project if there is one. */
  macroEnabled?: boolean
}

setChartImporter(importChart)
setChartExporter(chartAnchor)
setShapeImporter(importShape)
setObjectExporter(objectAnchor)
setSlicerExporter(slicerAnchor)
setSlicerImporter(importSlicerFrame)

/** One import step per part, run in this order after cells and styles. */
type ImportStep = (ctx: ImportContext) => Promise<void> | void
type ExportStep = (ctx: ExportContext) => Promise<void> | void

const importSteps: ImportStep[] = [
  importSheetFormat,
  importDefinedNames,
  importSolver,
  importConditionalFormatting,
  importDataValidation,
  importComments,
  importHyperlinks,
  importTables,
  importFilters,
  // After tables, before drawings: the slicer drawings need the caches and the tables.
  importSlicers,
  importDrawings,
  importControls,
  importOutline,
  importPrint,
  importWhatIf,
  importPivots,
  // After cells and names: rewrites their [1]Sheet!A1 references to file names.
  importExternalLinks,
  importSparklines,
  importCellStyles,
  importCustomViews,
  importScripts,
  importConnections,
  importQueries,
  // After cells: puts RISK.* formulas back into cells that still hold their exported values.
  importRisk,
  importChecks,
  importNotebooks,
  // After pivots (pivot schedules find their pivot by its cell): plugins, schedules, alerts, branches.
  importAppData,
  // After what-if (its Excel scenarios for the live set are dropped again): live scenario sets and tornados.
  importLiveScenarios,
  // After cells: Excel's _FV(A2,"Price") back to the dot syntax A2.Price.
  importLinkedData,
]
const exportSteps: ExportStep[] = [
  exportSheetFormat,
  exportDefinedNames,
  exportConditionalFormatting,
  exportDataValidation,
  exportComments,
  exportHyperlinks,
  exportTables,
  exportFilters,
  exportDrawings,
  // After comments and drawings: controls share the notes' VML part and add to the drawing part.
  exportControls,
  // After tables and drawings (which placed the slicer anchors); before names are written.
  exportSlicers,
  exportOutline,
  exportProtection,
  exportPrint,
  exportWhatIf,
  // After what-if: adds the live set's scenarios to the same <scenarios> element.
  exportLiveScenarios,
  exportSparklines,
  exportSolver,
  exportCustomViews,
  exportConnections,
  exportQueries,
  exportRisk,
  exportLinkedData,
  exportPivots,
  // Last: earlier steps add names (print areas, filter ranges).
  writeDefinedNames,
]

export async function xlsxToWorkbook(bytes: Uint8Array, name: string, options: XlsxImportOptions = {}): Promise<Partial<IWorkbookData>> {
  await ensureDom()
  const report = options.report ?? new FileReport()
  const pkg = await XlsxPackage.load(bytes)
  const workbookPath = await workbookPartOf(pkg)
  const source = new ExcelJS.Workbook()
  await source.xlsx.load((await packageForExcelJS(pkg, workbookPath)).buffer as ArrayBuffer)

  const workbookDoc = await pkg.xml(workbookPath)
  const theme = await readTheme(pkg, workbookPath)
  const date1904 = Boolean(source.properties?.date1904)
  const styles = new StyleTable()

  // Sheets in workbook order, matched to ExcelJS's worksheets by name (names are unique).
  const sheetEls = children(path(workbookDoc?.documentElement, 'sheets'), 'sheet')
  const sheets: ImportSheet[] = []
  const cellProtection: CellProtection = new Map()
  for (const [index, el] of sheetEls.entries()) {
    const sheetName = attr(el, 'name') ?? `Sheet${index + 1}`
    const rel = await pkg.rel(workbookPath, attrNS(el, NS.r, 'id'))
    const ws = source.getWorksheet(sheetName)
    if (!rel || !ws) continue // chart sheets and dialog sheets have no cells
    const id = `sheet-${index + 1}`
    const data: Partial<IWorksheetData> = {
      id,
      ...importSheetCells(ws, styles, {
        date1904,
        theme: theme.palette,
        onProtection: (row, column, locked, hidden) => {
          const entry = cellProtection.get(id) ?? { unlocked: [], hidden: [] }
          if (!locked) entry.unlocked.push([row, column])
          if (hidden) entry.hidden.push([row, column])
          cellProtection.set(id, entry)
        },
      }),
    }
    // ExcelJS reads "veryHidden" as hidden too; both map to hidden here.
    sheets.push({ id, name: sheetName, index, path: rel.target, doc: await pkg.xml(rel.target), data })
  }

  const ctx: ImportContext = {
    pkg,
    report,
    theme: theme.palette,
    date1904,
    styles,
    workbookPath,
    workbookDoc,
    sheets,
    resources: {},
    workbook: { name },
  }
  for (const step of importSteps) await step(ctx)
  importProtection(ctx, cellProtection)
  // Phonetic guides (furigana) over East Asian text: no equivalent in Univer.
  const sharedStrings = (await pkg.relsOfType(workbookPath, REL.sharedStrings))[0]
  const strings = sharedStrings ? await pkg.xml(sharedStrings.target) : null
  if (descendants(strings, 'rPh').length) report.dropped('Rich text', 'Phonetic guides (furigana) were ignored; the base text is kept')
  await importView(ctx, theme.xml, await readDefaultFont(ctx))

  const workbook: Partial<IWorkbookData> = {
    ...ctx.workbook,
    name,
    styles: styles.styles,
    sheets: Object.fromEntries(sheets.map((sheet) => [sheet.id, sheet.data])),
    sheetOrder: sheets.map((sheet) => sheet.id),
  }
  const resources = Object.entries(ctx.resources).map(([resourceName, value]) => ({ name: resourceName, data: JSON.stringify(value) }))
  if (resources.length) workbook.resources = resources
  return workbook
}

export async function workbookToXlsx(source: IWorkbookData, options: XlsxExportOptions = {}): Promise<Uint8Array> {
  await ensureDom()
  const report = options.report ?? new FileReport()
  // Changes to the cells themselves, made on a copy before they are written.
  const data = prepareTables(source, report)
  const target = new ExcelJS.Workbook()
  target.created = new Date()

  /** Cells to mark as dynamic-array formulas after ExcelJS has written the file, by sheet id. */
  const dynamicCells = new Map<string, Set<string>>()
  const written: Array<{ id: string; name: string; data: Partial<IWorksheetData> }> = []
  const resources = readResources(data)
  // References to other workbooks: numbered as formulas are written, parts added below.
  const links = new LinkExport(resources)
  const riskFormulas: NonNullable<ExportContext['riskFormulas']> = []
  const filter = formulaFilter(report, links)

  for (const sheetId of data.sheetOrder) {
    const sheet = data.sheets[sheetId]
    if (!sheet) continue
    const name = sheet.name ?? sheetId
    const ws = target.addWorksheet(name, {
      state: sheet.hidden ? 'hidden' : 'visible',
      properties: tabColorOut(sheet) as Partial<ExcelJS.WorksheetProperties> | undefined,
      views: [sheetViewOut(sheet)],
    })
    dynamicCells.set(sheetId, exportSheetCells(ws, sheet, {
      styles: data.styles,
      spills: options.spills?.[sheetId],
      resolveFormula: options.resolveFormula ? (row, column) => options.resolveFormula!(sheetId, row, column) : undefined,
      filterFormula: (formula, row, column) => {
        if (isRiskFormula(formula)) riskFormulas.push({ sheetId, row, column, formula, value: sheet.cellData?.[row]?.[column]?.v ?? null })
        // Dot syntax (=A2.Price) is stored the way Excel stores it: _FV(A2,"Price").
        return filter(linkedFormulaOut(formula))
      },
    }))
    const used: Array<[number, number]> = Object.entries(sheet.cellData ?? {}).flatMap(([r, row]) => Object.keys(row ?? {}).map((c) => [Number(r), Number(c)] as [number, number]))
    applyCellProtection(ws, sheetId, resources, used)
    written.push({ id: sheetId, name, data: sheet })
  }

  const buffer = (await target.xlsx.writeBuffer()) as ArrayBuffer
  const pkg = await XlsxPackage.load(buffer)
  const workbookPath = await workbookPartOf(pkg)
  const workbookDoc = await pkg.xml(workbookPath)
  if (!workbookDoc) throw new Error('The exported workbook has no workbook part.')
  const sheetEls = children(path(workbookDoc.documentElement, 'sheets'), 'sheet')
  const sheets: ExportSheet[] = []
  for (const [index, entry] of written.entries()) {
    const el = sheetEls.find((candidate) => attr(candidate, 'name') === entry.name) ?? sheetEls[index]
    const rel = await pkg.rel(workbookPath, attrNS(el, NS.r, 'id'))
    if (!rel || rel.type !== REL.worksheet) continue
    const doc = await pkg.xml(rel.target)
    if (!doc) continue
    sheets.push({ id: entry.id, name: entry.name, index, path: rel.target, doc, data: entry.data })
  }

  const ctx: ExportContext = { pkg, report, data, workbookPath, workbookDoc, sheets, resources, chartEx: options.chartEx ?? 'auto', riskFormulas }
  await exportDynamicArrays(ctx, dynamicCells)
  for (const step of exportSteps) await step(ctx)
  await exportView(ctx, options.activeSheetId)
  // After exportView (which writes an imported file's theme back): the app's theme, then the named styles that use it.
  await exportTheme(ctx)
  await exportCellStyles(ctx)
  await exportScripts(ctx, { macroEnabled: options.macroEnabled })
  await exportExternalLinks(ctx, links)
  await exportChecks(ctx)
  await exportNotebooks(ctx)
  await exportAppData(ctx)
  return pkg.generate()
}
