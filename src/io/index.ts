import type { IWorkbookData } from '@univerjs/presets'
import { csvToWorkbook, sheetToCsv } from './csv'
import type { XlsxExportOptions } from './xlsx'

// The Excel converter is large, so it is loaded only when an .xlsx file is actually read or written.
const loadXlsx = () => import('./xlsx')

export type FileFormat = 'sheet' | 'xlsx' | 'csv'

/** Native file extension. The file is JSON holding the complete workbook, including features xlsx cannot carry yet. */
export const NATIVE_EXTENSION = 'sheet'
const NATIVE_APP_ID = 'spreadsheet-app'
const NATIVE_FORMAT_VERSION = 1

interface NativeFile {
  app: typeof NATIVE_APP_ID
  formatVersion: number
  workbook: IWorkbookData
}

export function formatOf(fileName: string): FileFormat | null {
  const ext = fileName.toLowerCase().split('.').pop()
  if (ext === NATIVE_EXTENSION) return 'sheet'
  if (ext === 'xlsx' || ext === 'xlsm') return 'xlsx'
  if (ext === 'csv' || ext === 'tsv' || ext === 'txt') return 'csv'
  return null
}

export function baseName(fileName: string): string {
  return fileName.replace(/\.[^.]+$/, '')
}

/** Reads a file of any supported format into workbook data. */
export async function decodeFile(fileName: string, bytes: Uint8Array): Promise<Partial<IWorkbookData>> {
  const format = formatOf(fileName)
  if (format === 'xlsx') return (await loadXlsx()).xlsxToWorkbook(bytes, baseName(fileName))
  if (format === 'csv') return csvToWorkbook(bytes, baseName(fileName))
  if (format === 'sheet') {
    const parsed = JSON.parse(new TextDecoder().decode(bytes)) as Partial<NativeFile>
    if (parsed.app !== NATIVE_APP_ID || !parsed.workbook) throw new Error('This file is not a valid spreadsheet file.')
    if ((parsed.formatVersion ?? 0) > NATIVE_FORMAT_VERSION) {
      throw new Error('This file was saved by a newer version of the app.')
    }
    return parsed.workbook
  }
  throw new Error(`Unsupported file type: ${fileName}`)
}

export interface EncodeOptions extends XlsxExportOptions {
  /** Sheet to write when the format holds only one sheet (CSV). */
  activeSheetId?: string
}

/** Writes workbook data in the requested format. */
export async function encodeFile(format: FileFormat, workbook: IWorkbookData, options: EncodeOptions = {}): Promise<Uint8Array> {
  if (format === 'xlsx') return (await loadXlsx()).workbookToXlsx(workbook, options)
  if (format === 'csv') {
    const sheetId = options.activeSheetId ?? workbook.sheetOrder[0]
    return sheetToCsv(workbook.sheets[sheetId] ?? {})
  }
  const file: NativeFile = { app: NATIVE_APP_ID, formatVersion: NATIVE_FORMAT_VERSION, workbook }
  return new TextEncoder().encode(JSON.stringify(file))
}
