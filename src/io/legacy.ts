import type { IWorkbookData } from '@univerjs/presets'
import type { FileReport } from './xlsx/report'

/**
 * Excel 97-2003 (.xls, BIFF8), OpenDocument (.ods) and Excel binary (.xlsb)
 * workbooks, read with SheetJS Community Edition (Apache-2.0, loaded only when such
 * a file is opened). SheetJS turns the file into its workbook model, writes that
 * model out as .xlsx in memory, and the regular .xlsx importer reads it, so names,
 * merges, comments, hyperlinks and formulas follow the same path as any .xlsx file.
 *
 * The community edition reads values, formulas, number formats, merges, column
 * widths, row heights, hidden rows/columns/sheets, defined names, comments and
 * hyperlinks. It does not read cell formatting (fonts, fills, borders,
 * alignment), conditional formatting, data validation, charts, pictures, pivot
 * tables or macros; the report says so.
 */

const PART = 'File format'

const LABEL: Record<'xls' | 'ods' | 'xlsb', string> = {
  xls: 'Excel 97-2003 (.xls)',
  ods: 'OpenDocument (.ods)',
  xlsb: 'Excel binary (.xlsb)',
}

export async function legacyToWorkbook(bytes: Uint8Array, name: string, format: 'xls' | 'ods' | 'xlsb', report: FileReport): Promise<Partial<IWorkbookData>> {
  const XLSX = await import('xlsx')
  // Code pages for pre-Unicode text in old .xls files (BIFF5 and earlier strings).
  const cptable = await import('xlsx/dist/cpexcel.full.mjs')
  XLSX.set_cptable(cptable)
  let book: ReturnType<typeof XLSX.read>
  try {
    book = XLSX.read(bytes, { type: 'array', cellFormula: true, cellNF: true, cellDates: false, cellStyles: true, bookVBA: false })
  } catch (error) {
    throw new Error(`This ${LABEL[format]} file could not be read: ${error instanceof Error ? error.message : String(error)}`)
  }
  const xlsx = XLSX.write(book, { type: 'array', bookType: 'xlsx', compression: false }) as ArrayBuffer
  const { xlsxToWorkbook } = await import('./xlsx')
  const workbook = await xlsxToWorkbook(new Uint8Array(xlsx), name, { report })
  report.approximated(PART, `${LABEL[format]} file read with the open-source reader: values, formulas, number formats, merges, sizes, names, comments and links were imported; cell formatting (fonts, fills, borders, alignment), conditional formatting, data validation, charts, pictures and pivot tables were not`)
  if (format === 'xls' && book.vbaraw) report.dropped('Macros', 'The VBA project (macros) was not imported')
  report.info(PART, 'Save creates a .sheet file; Export writes .xlsx. The original file is never changed.')
  return workbook
}
