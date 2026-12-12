import type { IWorkbookData, IWorksheetData } from '@univerjs/presets'
import type { XlsxPackage } from './package'
import type { FileReport } from './report'
import type { StyleTable } from './styles'

/**
 * State shared by the part converters during one import or one export.
 * Each part module (names, conditional formatting, ...) has an `import...(ctx)`
 * and an `export...(ctx)` function working on these.
 */

export interface ImportSheet {
  /** Univer sheet id. */
  id: string
  name: string
  /** Position in the workbook, from 0. */
  index: number
  /** Worksheet part path, e.g. xl/worksheets/sheet1.xml. */
  path: string
  doc: Document | null
  data: Partial<IWorksheetData>
}

export interface ImportContext {
  pkg: XlsxPackage
  report: FileReport
  /** Theme colours in Excel's theme-index order (lt1, dk1, lt2, dk2, accents, links). */
  theme: string[]
  date1904: boolean
  styles: StyleTable
  workbookPath: string
  workbookDoc: Document | null
  sheets: ImportSheet[]
  /** Plugin resources to put in the snapshot, by resource name (JSON-serialisable values). */
  resources: Record<string, unknown>
  workbook: Partial<IWorkbookData>
}

/**
 * 'auto' (default) and 'force': chartEx parts packaged as Excel writes them; 'classic': the
 * closest classic chart instead; 'minimal': chartEx parts without the style/colour parts and
 * other packaging Excel needs (only for scripts/xlsx-chartex-variants.mjs, which rebuilds them).
 */
export type ChartExMode = 'auto' | 'force' | 'classic' | 'minimal'

export interface ExportSheet {
  id: string
  name: string
  index: number
  path: string
  doc: Document
  data: Partial<IWorksheetData>
}

export interface ExportContext {
  pkg: XlsxPackage
  report: FileReport
  data: IWorkbookData
  workbookPath: string
  workbookDoc: Document
  sheets: ExportSheet[]
  /** Parsed plugin resources of the snapshot, by name. */
  resources: Record<string, unknown>
  /**
   * How Office 2016 chart types (waterfall, funnel, ...) are written: 'chartEx' parts,
   * or the closest classic chart. See charts-export.ts.
   */
  chartEx: ChartExMode
  /** Tables as written by tables.ts, by Univer table id (slicers.ts points slicer caches at them). */
  tableParts?: Map<string, ExportedTable>
  /** RISK.* cells written as values, with their formulas (risk.ts keeps them in its part). */
  riskFormulas?: Array<{ sheetId: string; row: number; column: number; formula: string; value: unknown }>
}

/** One table part written to the file. */
export interface ExportedTable {
  /** Excel's table id (the `id` attribute). */
  id: number
  name: string
  /** The table part, e.g. xl/tables/table1.xml. */
  path: string
  sheetId: string
  /** Header and data rows (no totals row). */
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  columns: string[]
}

export function sheetById<T extends { id: string }>(sheets: T[], id: string | null | undefined): T | undefined {
  return id ? sheets.find((sheet) => sheet.id === id) : undefined
}

/** Reads a plugin resource from a snapshot. Missing, empty or damaged resources give undefined. */
export function readResources(data: Partial<IWorkbookData>): Record<string, unknown> {
  const out: Record<string, unknown> = {}
  for (const resource of data.resources ?? []) {
    if (!resource?.name || !resource.data) continue
    try {
      out[resource.name] = JSON.parse(resource.data)
    } catch {
      // A damaged resource only loses that feature in the export.
    }
  }
  return out
}

/** The quoted form of a sheet name for formulas: 'My Sheet'!A1. */
export function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^R\d*C\d*$/i.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`
}

/** Splits `Sheet1!A1:B2` / `'My Sheet'!$A$1` into sheet name and the rest. */
export function splitSheetRef(ref: string): { sheet: string | null; ref: string } {
  const quoted = /^'((?:[^']|'')+)'!(.*)$/.exec(ref)
  if (quoted) return { sheet: quoted[1].replace(/''/g, "'"), ref: quoted[2] }
  const plain = /^([^!'"]+)!(.*)$/.exec(ref)
  if (plain) return { sheet: plain[1], ref: plain[2] }
  return { sheet: null, ref }
}
